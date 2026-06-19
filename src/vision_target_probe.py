from __future__ import annotations

import argparse
import json
import time
import uuid
from pathlib import Path
from typing import Any, Literal

from langchain_core.messages import AIMessage, HumanMessage
from pydantic import BaseModel, Field
from PIL import Image, ImageDraw, ImageFont

from src.capture_poc import (
    AnnotationInfo,
    AnnotationResult,
    BoundingBox,
    _clamp_box,
    _draw_red_boxes_on_image,
    _encode_image_as_data_url,
    _prepare_llm_detection_image,
    _save_image_as_png,
    _save_ruler_image,
    create_evidence_workbook_from_items,
    create_capture_workbook_from_annotation_results,
    render_pdf_to_png_pages,
)
from src.llm_trace import LLMTraceCollector, reset_current_llm_trace, set_current_llm_trace
from src.task_router import TaskRouterResult, _invoke_structured_output, route_task
from src.utils import build_llm


class VisionTargetMatch(BaseModel):
    target_index: int = Field(..., description="0-based index in the TaskRouter target list.")
    target_label: str = ""
    target_role: str = ""
    evidence_role: Literal["direct_value", "source", "result", "context", "combined"] = "direct_value"
    box: BoundingBox
    reason: str = ""
    confidence: Literal["high", "medium", "low"] = "medium"


class VisionTargetProbeOutput(BaseModel):
    contains: bool = False
    interpreted_instruction: str = Field(
        default="",
        description="Concise explanation of how the user instruction was interpreted into visual evidence objectives.",
    )
    evidence_strategy: str = Field(
        default="",
        description="The visual search strategy used, such as table lookup, text lookup, form field lookup, chart lookup, or visual area lookup.",
    )
    identified_entities: list[str] = Field(
        default_factory=list,
        description="Visible or requested entities, labels, rows, objects, or regions that guided the search.",
    )
    identified_attributes: list[str] = Field(
        default_factory=list,
        description="Visible or requested metrics, columns, field names, properties, or visual attributes that guided the search.",
    )
    evidence_plan: list[str] = Field(
        default_factory=list,
        description="Short step-by-step plan used to connect the instruction to the returned boxes.",
    )
    matches: list[VisionTargetMatch] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)


DEFAULT_REFINEMENT_MODES = ("crop_zoom",)
REFINEMENT_MODE_LABELS = {
    "full_overlay": "Full overlay",
    "crop_zoom": "Crop zoom with draft boxes",
}
IMAGE_SOURCE_SUFFIXES = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"}
CSV_SOURCE_SUFFIXES = {".csv", ".tsv"}
CAPTURE_SOURCE_SUFFIXES = {".pdf", *IMAGE_SOURCE_SUFFIXES, *CSV_SOURCE_SUFFIXES}
EDGE_LABEL_MERGE_THRESHOLD_PX = 5
EDGE_RULER_LEGEND_PROMPT = f"""
Draft edge-ruler label legend:
- B1L:709 means draft box B1 left x-edge at original x=709.
- B1R:772 means draft box B1 right x-edge at original x=772.
- B1T:644 means draft box B1 top y-edge at original y=644.
- B1B:671 means draft box B1 bottom y-edge at original y=671.
- Multiple labels joined with " / " are near-duplicate edge coordinates within {EDGE_LABEL_MERGE_THRESHOLD_PX}px, for example B2T:643 / B1T:644.
- The right and bottom label bands are visual aids outside the original image. Return coordinates in the original image coordinate system only.
""".strip()


def _normalize_refinement_modes(modes: str | list[str] | tuple[str, ...] | None) -> list[str]:
    if modes is None:
        return list(DEFAULT_REFINEMENT_MODES)
    if isinstance(modes, str):
        raw_items = [item.strip() for item in modes.replace(";", ",").split(",")]
    else:
        raw_items = []
        for mode in modes:
            raw_items.extend(str(mode).replace(";", ",").split(","))
        raw_items = [item.strip() for item in raw_items]

    normalized: list[str] = []
    for item in raw_items:
        if not item:
            continue
        lowered = item.lower()
        if lowered in {"none", "off", "false", "0"}:
            continue
        if lowered not in REFINEMENT_MODE_LABELS:
            valid = ", ".join(REFINEMENT_MODE_LABELS)
            raise ValueError(f"Unknown refinement mode: {item}. Valid modes: {valid}")
        if lowered not in normalized:
            normalized.append(lowered)
    return normalized


def _json_dump(path: Path, payload: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    if isinstance(payload, BaseModel):
        payload = payload.model_dump(mode="json")
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def _parse_probe_output(raw: Any) -> VisionTargetProbeOutput:
    if isinstance(raw, BaseModel):
        parsed = VisionTargetProbeOutput.model_validate(raw.model_dump())
    elif isinstance(raw, dict):
        parsed = VisionTargetProbeOutput.model_validate(raw)
    else:
        parsed = VisionTargetProbeOutput.model_validate(json.loads(str(raw)))
    if parsed.matches:
        parsed.contains = True
    return parsed


def _annotation_result_from_probe_output(
    *,
    probe_output: VisionTargetProbeOutput,
    base_image: Path,
    boxed_image: str | Path | None = None,
    width: int,
    height: int,
) -> AnnotationResult:
    annotations: list[AnnotationInfo] = []
    for match in probe_output.matches:
        clamped = _clamp_box(match.box.model_dump(), width, height)
        if not clamped:
            continue
        phrase = f"target[{match.target_index}] {match.target_label or match.target_role}".strip()
        annotations.append(
            AnnotationInfo(
                phrase=phrase,
                reason=match.reason,
                box=BoundingBox(**clamped),
            )
        )
    boxed_path = Path(boxed_image) if boxed_image else base_image
    return AnnotationResult(
        image_path=boxed_path if boxed_path.is_file() else base_image,
        original_image_path=base_image,
        annotations=annotations,
        image_width=width,
        image_height=height,
    )


def _capture_entry(
    *,
    sheet_name: str,
    description: str,
    annotation_result: AnnotationResult,
    image_path: str | Path,
) -> dict[str, Any]:
    return {
        "sheet_name": sheet_name,
        "description": description,
        "image_path": str(image_path),
        "annotation_result": annotation_result,
    }


def capture_entries_from_vision_result(
    *,
    instruction: str,
    annotation: AnnotationResult,
    meta: dict[str, Any],
    use_refinement_comparison: bool,
    source_label: str = "",
) -> list[dict[str, Any]]:
    captures: list[dict[str, Any]] = []
    base_image = Path(str(meta.get("base_image") or annotation.original_image_path or annotation.image_path))
    prefix = f"{source_label} " if source_label else ""
    variants = meta.get("refinement_variants") or {}
    if use_refinement_comparison and isinstance(variants, dict):
        if meta.get("draft_review_applied"):
            captures.append(
                _capture_entry(
                    sheet_name=f"{prefix}Pass 1.5 Draft".strip(),
                    description=f"{prefix}Pass 1.5 draft boxes: {instruction}".strip(),
                    annotation_result=annotation,
                    image_path=base_image,
                )
            )
        for mode_key in variants.get("requested_modes", []):
            mode_data = variants.get(mode_key) or {}
            if not isinstance(mode_data, dict):
                continue
            result_path = Path(str(mode_data.get("result_path") or ""))
            if not result_path.is_file():
                continue
            with result_path.open("r", encoding="utf-8") as handle:
                mode_output = _parse_probe_output(json.load(handle))
            mode_annotation = _annotation_result_from_probe_output(
                probe_output=mode_output,
                base_image=base_image,
                boxed_image=mode_data.get("boxed_image") or None,
                width=int(annotation.image_width),
                height=int(annotation.image_height),
            )
            mode_label = str(mode_data.get("label") or REFINEMENT_MODE_LABELS.get(mode_key, mode_key))
            captures.append(
                _capture_entry(
                    sheet_name=f"{prefix}{mode_label}".strip(),
                    description=f"{prefix}{mode_label}: {instruction}".strip(),
                    annotation_result=mode_annotation,
                    image_path=base_image,
                )
            )
    if not captures:
        captures.append(
            _capture_entry(
                sheet_name=f"{prefix}Vision Result".strip(),
                description=f"{prefix}{instruction}".strip(),
                annotation_result=annotation,
                image_path=base_image,
            )
        )
    return captures


def _expand_capture_sources(
    sources: list[Path],
    *,
    output_dir: Path,
    dpi: int,
) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    expanded_sources: list[Path] = []
    for source in sources:
        source = Path(source)
        if source.is_dir():
            expanded_sources.extend(
                sorted(
                    [path for path in source.iterdir() if path.is_file() and path.suffix.lower() in CAPTURE_SOURCE_SUFFIXES],
                    key=lambda path: path.name,
                )
            )
        else:
            expanded_sources.append(source)

    for source_index, source in enumerate(expanded_sources, start=1):
        suffix = source.suffix.lower()
        if suffix == ".pdf":
            render_dir = output_dir / "rendered_sources" / f"{source_index:03d}_{re_safe(source.stem)}"
            rendered_pages = render_pdf_to_png_pages(source, output_dir=render_dir, dpi=dpi)
            for page_index, page_image in enumerate(rendered_pages, start=1):
                items.append(
                    {
                        "type": "image",
                        "path": page_image,
                        "original_source": source,
                        "source_name": source.name,
                        "source_index": source_index,
                        "page_number": page_index,
                        "label": f"{source.name} p{page_index:03d}",
                        "sheet_prefix": f"{re_safe(source.stem)}_p{page_index:03d}",
                    }
                )
        elif suffix in IMAGE_SOURCE_SUFFIXES:
            items.append(
                {
                    "type": "image",
                    "path": source,
                    "original_source": source,
                    "source_name": source.name,
                    "source_index": source_index,
                    "page_number": None,
                    "label": source.name,
                    "sheet_prefix": re_safe(source.stem),
                }
            )
        elif suffix in CSV_SOURCE_SUFFIXES:
            items.append(
                {
                    "type": "csv",
                    "path": source,
                    "original_source": source,
                    "source_name": source.name,
                    "source_index": source_index,
                    "page_number": None,
                    "label": source.name,
                    "sheet_prefix": f"CSV_{source_index:02d}_{re_safe(source.stem)}",
                }
            )
        else:
            items.append(
                {
                    "type": "unsupported",
                    "path": source,
                    "original_source": source,
                    "source_name": source.name,
                    "source_index": source_index,
                    "page_number": None,
                    "label": source.name,
                    "sheet_prefix": re_safe(source.stem),
                    "warning": f"Unsupported source type: {source.suffix}",
                }
            )
    return items


def _normalize_instruction_value(value: Any) -> list[str]:
    if value is None:
        return []
    if isinstance(value, str):
        text = value.strip()
        return [text] if text else []
    if isinstance(value, (list, tuple)):
        items: list[str] = []
        for item in value:
            items.extend(_normalize_instruction_value(item))
        return items
    text = str(value).strip()
    return [text] if text else []


def _instruction_candidates_for_item(item: dict[str, Any]) -> list[str]:
    path = Path(str(item.get("path") or ""))
    original_source = Path(str(item.get("original_source") or ""))
    source_name = str(item.get("source_name") or "")
    label = str(item.get("label") or "")
    sheet_prefix = str(item.get("sheet_prefix") or "")
    candidates = [
        str(item.get("path") or ""),
        path.as_posix(),
        path.name,
        str(item.get("original_source") or ""),
        original_source.as_posix(),
        original_source.name,
        source_name,
        label,
        sheet_prefix,
    ]
    page_number = item.get("page_number")
    try:
        page_int = int(page_number) if page_number is not None else None
    except (TypeError, ValueError):
        page_int = None
    if page_int:
        for base in [source_name, original_source.name, original_source.stem]:
            if not base:
                continue
            candidates.extend(
                [
                    f"{base}#page={page_int}",
                    f"{base}#p{page_int:03d}",
                    f"{base}:page={page_int}",
                    f"{base}:p{page_int:03d}",
                    f"{Path(base).stem}__p{page_int:03d}.png",
                ]
            )
    deduped: list[str] = []
    seen: set[str] = set()
    for candidate in candidates:
        candidate = str(candidate).strip()
        if not candidate or candidate in seen:
            continue
        seen.add(candidate)
        deduped.append(candidate)
    return deduped


def resolve_instructions_for_item(
    *,
    global_instruction: str,
    instruction_map: dict[str, Any] | None,
    item: dict[str, Any],
) -> list[str]:
    instruction_map = instruction_map or {}
    for key in _instruction_candidates_for_item(item):
        if key in instruction_map:
            resolved = _normalize_instruction_value(instruction_map[key])
            if resolved:
                return resolved
    for key in ("*", "default", "__default__"):
        if key in instruction_map:
            resolved = _normalize_instruction_value(instruction_map[key])
            if resolved:
                return resolved
    return _normalize_instruction_value(global_instruction)


def _join_item_instructions(instructions: list[str]) -> str:
    if not instructions:
        return ""
    if len(instructions) == 1:
        return instructions[0]
    joined = "\n".join(f"- {instruction}" for instruction in instructions)
    return "次の指示をすべて満たす根拠箇所を確認する:\n" + joined


def _load_instruction_map(value: str) -> dict[str, Any]:
    value = (value or "").strip()
    if not value:
        return {}
    if value.startswith("{"):
        payload = json.loads(value)
    else:
        path = Path(value)
        try:
            path_exists = path.exists()
        except OSError:
            path_exists = False
        if path_exists:
            payload = json.loads(path.read_text(encoding="utf-8"))
        else:
            payload = json.loads(value)
    if not isinstance(payload, dict):
        raise ValueError("Instruction map must be a JSON object.")
    return payload


def _source_to_image(source: Path, output_dir: Path, *, page: int, dpi: int) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    if source.suffix.lower() == ".pdf":
        pages = render_pdf_to_png_pages(source, output_dir=output_dir / "rendered_pages", dpi=dpi)
        if not pages:
            raise RuntimeError(f"No rendered page was produced from {source}")
        page_index = max(0, min(len(pages) - 1, page - 1))
        return pages[page_index]
    if source.suffix.lower() in {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"}:
        return source
    raise ValueError(f"Unsupported probe source: {source}")


def _target_records(route: TaskRouterResult) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    for idx, target in enumerate(route.plan.targets):
        item = target.model_dump(mode="json")
        item["target_index"] = idx
        records.append(item)
    return records


def _nearest_nice_interval(value: float) -> int:
    candidates = [10, 20, 25, 50, 100, 150, 200, 250, 400, 500, 800, 1000]
    return min(candidates, key=lambda candidate: (abs(candidate - value), candidate))


def _dynamic_ruler_config(width: int, height: int) -> dict[str, int]:
    longest = max(width, height)
    if longest <= 1600:
        target_major_count = 10
    elif longest <= 3000:
        target_major_count = 14
    else:
        target_major_count = 20

    major_step = _nearest_nice_interval(longest / target_major_count)
    if major_step <= 100:
        tick_step = 25
    elif major_step <= 250:
        tick_step = 50
    else:
        tick_step = 100

    font_size = 20 if major_step <= 100 else 22
    band_px = max(44, min(56, font_size + 28))
    return {
        "band_px": band_px,
        "tick_step_px": tick_step,
        "major_step_px": major_step,
        "grid_step_px": tick_step,
        "font_size": font_size,
    }


def _label_font(size: int) -> ImageFont.ImageFont:
    for candidate in ("meiryo.ttc", "arial.ttf", "YuGothM.ttc"):
        try:
            return ImageFont.truetype(candidate, size=size)
        except OSError:
            continue
    return ImageFont.load_default()


def _draw_readable_label(
    draw: ImageDraw.ImageDraw,
    *,
    xy: tuple[int, int],
    text: str,
    font: ImageFont.ImageFont,
    image_width: int,
    image_height: int,
    text_fill: tuple[int, int, int, int] = (180, 0, 0, 255),
) -> None:
    x, y = xy
    bbox = draw.textbbox((0, 0), text, font=font)
    text_w = bbox[2] - bbox[0]
    text_h = bbox[3] - bbox[1]
    x = max(0, min(int(x), max(0, image_width - text_w - 8)))
    y = max(0, min(int(y), max(0, image_height - text_h - 6)))
    rect = (x - 3, y - 2, x + text_w + 5, y + text_h + 4)
    draw.rectangle(rect, fill=(255, 255, 255, 235), outline=(220, 0, 0, 255))
    draw.text((x, y), text, fill=text_fill, font=font)


def _rects_overlap(a: tuple[int, int, int, int], b: tuple[int, int, int, int], *, gap: int = 0) -> bool:
    return not (
        a[2] + gap <= b[0]
        or b[2] + gap <= a[0]
        or a[3] + gap <= b[1]
        or b[3] + gap <= a[1]
    )


def _rect_inside(rect: tuple[int, int, int, int], *, width: int, height: int) -> bool:
    return rect[0] >= 0 and rect[1] >= 0 and rect[2] <= width and rect[3] <= height


def _choose_external_label_rect(
    *,
    corner_name: str,
    corner_xy: tuple[int, int],
    box_rect: tuple[int, int, int, int],
    text_size: tuple[int, int],
    image_width: int,
    image_height: int,
    blocked_rects: list[tuple[int, int, int, int]],
    occupied_label_rects: list[tuple[int, int, int, int]],
) -> tuple[int, int, int, int]:
    text_w, text_h = text_size
    rect_w = text_w + 8
    rect_h = text_h + 6
    x1, y1, x2, y2 = box_rect
    cx, cy = corner_xy
    gap = 10

    preferred: dict[str, list[tuple[int, int]]] = {
        "TL": [
            (x1 - gap - rect_w, y1 - gap - rect_h),
            (x1, y1 - gap - rect_h),
            (x1 - gap - rect_w, y1),
        ],
        "TR": [
            (x2 + gap, y1 - gap - rect_h),
            (x2 - rect_w, y1 - gap - rect_h),
            (x2 + gap, y1),
        ],
        "BR": [
            (x2 + gap, y2 + gap),
            (x2 - rect_w, y2 + gap),
            (x2 + gap, y2 - rect_h),
        ],
        "BL": [
            (x1 - gap - rect_w, y2 + gap),
            (x1, y2 + gap),
            (x1 - gap - rect_w, y2 - rect_h),
        ],
    }

    candidates: list[tuple[int, tuple[int, int, int, int]]] = []

    def add_candidate(rx: int, ry: int, priority: int) -> None:
        rect = (int(rx), int(ry), int(rx + rect_w), int(ry + rect_h))
        if not _rect_inside(rect, width=image_width, height=image_height):
            return
        distance = (rect[0] - cx) ** 2 + (rect[1] - cy) ** 2
        candidates.append((priority * 10_000_000 + distance, rect))

    for priority, (rx, ry) in enumerate(preferred.get(corner_name, [])):
        add_candidate(rx, ry, priority)

    # Exhaustive side search keeps labels outside the box while avoiding collisions.
    side_specs = [
        ("above", 10 if corner_name in {"TL", "TR"} else 30),
        ("below", 10 if corner_name in {"BL", "BR"} else 30),
        ("left", 20 if corner_name in {"TL", "BL"} else 40),
        ("right", 20 if corner_name in {"TR", "BR"} else 40),
    ]
    step = 14
    for side, priority in side_specs:
        if side == "above":
            max_y = y1 - gap - rect_h
            if max_y >= 0:
                for ry in range(max_y, -1, -step):
                    for rx in range(max(0, min(cx - rect_w // 2, image_width - rect_w)), -1, -step):
                        add_candidate(rx, ry, priority)
                    for rx in range(max(0, min(cx - rect_w // 2, image_width - rect_w)), image_width - rect_w + 1, step):
                        add_candidate(rx, ry, priority)
        elif side == "below":
            min_y = y2 + gap
            if min_y + rect_h <= image_height:
                for ry in range(min_y, image_height - rect_h + 1, step):
                    for rx in range(max(0, min(cx - rect_w // 2, image_width - rect_w)), -1, -step):
                        add_candidate(rx, ry, priority)
                    for rx in range(max(0, min(cx - rect_w // 2, image_width - rect_w)), image_width - rect_w + 1, step):
                        add_candidate(rx, ry, priority)
        elif side == "left":
            max_x = x1 - gap - rect_w
            if max_x >= 0:
                for rx in range(max_x, -1, -step):
                    for ry in range(max(0, min(cy - rect_h // 2, image_height - rect_h)), -1, -step):
                        add_candidate(rx, ry, priority)
                    for ry in range(max(0, min(cy - rect_h // 2, image_height - rect_h)), image_height - rect_h + 1, step):
                        add_candidate(rx, ry, priority)
        elif side == "right":
            min_x = x2 + gap
            if min_x + rect_w <= image_width:
                for rx in range(min_x, image_width - rect_w + 1, step):
                    for ry in range(max(0, min(cy - rect_h // 2, image_height - rect_h)), -1, -step):
                        add_candidate(rx, ry, priority)
                    for ry in range(max(0, min(cy - rect_h // 2, image_height - rect_h)), image_height - rect_h + 1, step):
                        add_candidate(rx, ry, priority)

    seen: set[tuple[int, int, int, int]] = set()
    unique_candidates: list[tuple[int, tuple[int, int, int, int]]] = []
    for score, rect in candidates:
        if rect in seen:
            continue
        seen.add(rect)
        unique_candidates.append((score, rect))
    unique_candidates.sort(key=lambda item: item[0])

    def outside_all_boxes(rect: tuple[int, int, int, int]) -> bool:
        return not any(_rects_overlap(rect, blocked, gap=2) for blocked in blocked_rects)

    for _, rect in unique_candidates:
        if outside_all_boxes(rect) and not any(
            _rects_overlap(rect, occupied, gap=3) for occupied in occupied_label_rects
        ):
            return rect

    for _, rect in unique_candidates:
        if outside_all_boxes(rect):
            return rect

    # Last resort for pathological full-page boxes. This keeps labels visible even if no outside area exists.
    fallback_x = max(0, min(cx + gap, max(0, image_width - rect_w)))
    fallback_y = max(0, min(cy + gap, max(0, image_height - rect_h)))
    return (fallback_x, fallback_y, fallback_x + rect_w, fallback_y + rect_h)


def _draw_box_corner_labels(
    draw: ImageDraw.ImageDraw,
    boxes: list[dict[str, int]],
    *,
    transform: Any,
    image_width: int,
    image_height: int,
    font: ImageFont.ImageFont,
) -> None:
    transformed_boxes: list[tuple[int, int, int, int]] = []
    for box in boxes:
        tx1, ty1 = transform(box["x1"], box["y1"])
        tx2, ty2 = transform(box["x2"], box["y2"])
        transformed_boxes.append(
            (
                min(int(tx1), int(tx2)),
                min(int(ty1), int(ty2)),
                max(int(tx1), int(tx2)),
                max(int(ty1), int(ty2)),
            )
        )

    occupied_label_rects: list[tuple[int, int, int, int]] = []
    for idx, box in enumerate(boxes, start=1):
        box_rect = transformed_boxes[idx - 1]
        corners = [
            ("TL", box["x1"], box["y1"]),
            ("TR", box["x2"], box["y1"]),
            ("BR", box["x2"], box["y2"]),
            ("BL", box["x1"], box["y2"]),
        ]
        for name, original_x, original_y in corners:
            sx, sy = transform(original_x, original_y)
            text = f"B{idx} {name} ({original_x},{original_y})"
            text_bbox = draw.textbbox((0, 0), text, font=font)
            label_rect = _choose_external_label_rect(
                corner_name=name,
                corner_xy=(int(sx), int(sy)),
                box_rect=box_rect,
                text_size=(text_bbox[2] - text_bbox[0], text_bbox[3] - text_bbox[1]),
                image_width=image_width,
                image_height=image_height,
                blocked_rects=transformed_boxes,
                occupied_label_rects=occupied_label_rects,
            )
            draw.line(
                (int(sx), int(sy), label_rect[0] + 4, label_rect[1] + 4),
                fill=(220, 0, 0, 180),
                width=1,
            )
            draw.ellipse((int(sx) - 2, int(sy) - 2, int(sx) + 2, int(sy) + 2), fill=(220, 0, 0, 255))
            draw.rectangle(label_rect, fill=(255, 255, 255, 238), outline=(220, 0, 0, 255))
            draw.text((label_rect[0] + 3, label_rect[1] + 2), text, fill=(180, 0, 0, 255), font=font)
            occupied_label_rects.append(label_rect)


def _draw_draft_boxes_on_image(
    image_path: Path,
    boxes: list[dict[str, int]],
    output_path: Path,
    *,
    corner_labels: bool = False,
) -> str:
    image = _draw_red_boxes_on_image(
        image_path,
        boxes,
        stroke_width=6,
        padding_px=6,
        annotations=None,
    )
    if corner_labels:
        draw = ImageDraw.Draw(image, "RGBA")
        font = _label_font(15)
        _draw_box_corner_labels(
            draw,
            boxes,
            transform=lambda x, y: (x, y),
            image_width=image.width,
            image_height=image.height,
            font=font,
        )
    _save_image_as_png(image, output_path)
    return str(output_path)


def _draft_color(index: int) -> tuple[int, int, int, int]:
    palette = [
        (235, 0, 0, 255),
        (0, 88, 230, 255),
        (0, 150, 60, 255),
        (178, 58, 238, 255),
        (230, 130, 0, 255),
    ]
    return palette[(index - 1) % len(palette)]


def _draft_soft_color(index: int) -> tuple[int, int, int, int]:
    r, g, b, _ = _draft_color(index)
    return (r, g, b, 118)


def _merge_edge_label_items(
    items: list[dict[str, Any]],
    *,
    threshold_px: int = EDGE_LABEL_MERGE_THRESHOLD_PX,
) -> list[dict[str, Any]]:
    groups: list[dict[str, Any]] = []
    for item in sorted(items, key=lambda value: (int(value["coord"]), str(value["tag"]))):
        if not groups or abs(int(item["coord"]) - int(groups[-1]["items"][-1]["coord"])) > threshold_px:
            groups.append({"items": [item]})
        else:
            groups[-1]["items"].append(item)

    for group in groups:
        group["coord"] = int(round(sum(int(item["coord"]) for item in group["items"]) / len(group["items"])))
        group["display_coord"] = int(
            round(sum(int(item["display_coord"]) for item in group["items"]) / len(group["items"]))
        )
    return groups


def _edge_label_text(group: dict[str, Any]) -> str:
    return " / ".join(f"{item['tag']}:{int(item['coord'])}" for item in group["items"])


def _edge_label_color(group: dict[str, Any]) -> tuple[int, int, int, int]:
    colors = {tuple(item["color"]) for item in group["items"]}
    if len(colors) == 1:
        return tuple(group["items"][0]["color"])  # type: ignore[return-value]
    return (35, 45, 60, 255)


def _text_box_size(draw: ImageDraw.ImageDraw, text: str, font: ImageFont.ImageFont) -> tuple[int, int]:
    bbox = draw.textbbox((0, 0), text, font=font)
    return bbox[2] - bbox[0] + 14, bbox[3] - bbox[1] + 8


def _draw_edge_ruler_label(
    draw: ImageDraw.ImageDraw,
    *,
    rect: tuple[int, int, int, int],
    text: str,
    color: tuple[int, int, int, int],
    axis: Literal["x", "y"],
    display_coord: int,
    font: ImageFont.ImageFont,
) -> None:
    draw.rounded_rectangle(
        (rect[0] - 2, rect[1] - 2, rect[2] + 2, rect[3] + 2),
        radius=4,
        fill=(255, 255, 255, 255),
    )
    if axis == "x":
        x = int(display_coord)
        draw.line([(x, rect[1] - 8), (x, rect[1] - 1)], fill=color, width=2)
        draw.line([(x, rect[3] + 1), (x, rect[3] + 8)], fill=color, width=2)
    else:
        y = int(display_coord)
        draw.line([(rect[0] - 8, y), (rect[0] - 1, y)], fill=color, width=2)
        draw.line([(rect[2] + 1, y), (rect[2] + 8, y)], fill=color, width=2)

    draw.rounded_rectangle(rect, radius=4, fill=(255, 255, 255, 248), outline=color, width=1)
    draw.text((rect[0] + 7, rect[1] + 3), text, fill=color, font=font)


def _draw_draft_edge_ruler_labels(
    image: Image.Image,
    boxes: list[dict[str, int]],
    *,
    transform: Any,
    bottom_band_px: int | None = None,
    right_band_px: int | None = None,
) -> tuple[Image.Image, dict[str, Any]]:
    base = image.convert("RGBA")
    dry = ImageDraw.Draw(base, "RGBA")
    x_font = _label_font(15)
    y_font = _label_font(13)
    box_font = _label_font(22)

    x_items: list[dict[str, Any]] = []
    y_items: list[dict[str, Any]] = []
    display_boxes: list[tuple[int, int, int, int, tuple[int, int, int, int], int]] = []
    for list_idx, box in enumerate(boxes, start=1):
        idx = int(box.get("label_index", list_idx))
        color = _draft_color(idx)
        sx1, sy1 = transform(int(box["x1"]), int(box["y1"]))
        sx2, sy2 = transform(int(box["x2"]), int(box["y2"]))
        left, right = sorted((int(sx1), int(sx2)))
        top, bottom = sorted((int(sy1), int(sy2)))
        display_boxes.append((left, top, right, bottom, color, idx))
        x_items.extend(
            [
                {"coord": int(box["x1"]), "display_coord": left, "tag": f"B{idx}L", "color": color},
                {"coord": int(box["x2"]), "display_coord": right, "tag": f"B{idx}R", "color": color},
            ]
        )
        y_items.extend(
            [
                {"coord": int(box["y1"]), "display_coord": top, "tag": f"B{idx}T", "color": color},
                {"coord": int(box["y2"]), "display_coord": bottom, "tag": f"B{idx}B", "color": color},
            ]
        )

    x_groups = _merge_edge_label_items(x_items)
    y_groups = _merge_edge_label_items(y_items)

    max_y_label_width = max(
        [_text_box_size(dry, _edge_label_text(group), y_font)[0] for group in y_groups] + [150]
    )
    x_label_height = max([_text_box_size(dry, _edge_label_text(group), x_font)[1] for group in x_groups] + [24])
    right_band = right_band_px or max(190, min(280, max_y_label_width + 28))
    bottom_rows = min(5, max(2, len(x_groups)))
    bottom_band = bottom_band_px or max(112, min(170, 30 + bottom_rows * (x_label_height + 6)))

    content_width, content_height = base.size
    canvas = Image.new("RGBA", (content_width + right_band, content_height + bottom_band), (247, 250, 253, 255))
    canvas.alpha_composite(base, (0, 0))
    draw = ImageDraw.Draw(canvas, "RGBA")
    width, height = canvas.size
    draw.rectangle((content_width, 0, width - 1, height - 1), fill=(246, 249, 253, 255), outline=(105, 116, 128, 255))
    draw.rectangle((0, content_height, width - 1, height - 1), fill=(246, 249, 253, 255), outline=(105, 116, 128, 255))

    for left, top, right, bottom, color, idx in display_boxes:
        guide_color = _draft_soft_color(idx)
        draw.line([(left, 0), (left, height - 1)], fill=guide_color, width=3)
        draw.line([(right, 0), (right, height - 1)], fill=guide_color, width=3)
        draw.line([(0, top), (width - 1, top)], fill=guide_color, width=3)
        draw.line([(0, bottom), (width - 1, bottom)], fill=guide_color, width=3)
        draw.rectangle((left, top, right, bottom), outline=color, width=7)

        label = f"B{idx}"
        label_bbox = draw.textbbox((0, 0), label, font=box_font)
        label_w = label_bbox[2] - label_bbox[0] + 16
        label_h = label_bbox[3] - label_bbox[1] + 10
        label_x = min(max(left, 0), max(0, content_width - label_w))
        label_y = top - label_h - 6 if top >= label_h + 8 else top + 8
        draw.rounded_rectangle(
            (label_x - 2, label_y - 2, label_x + label_w + 2, label_y + label_h + 2),
            radius=4,
            fill=(255, 255, 255, 255),
        )
        draw.rounded_rectangle(
            (label_x, label_y, label_x + label_w, label_y + label_h),
            radius=4,
            fill=(255, 255, 255, 248),
            outline=color,
            width=1,
        )
        draw.text((label_x + 8, label_y + 4), label, fill=color, font=box_font)

    x_rows: list[list[tuple[int, int, int, int]]] = []
    x_start_y = content_height + 30
    for group in x_groups:
        text = _edge_label_text(group)
        color = _edge_label_color(group)
        display_coord = int(group["display_coord"])
        label_w, label_h = _text_box_size(draw, text, x_font)
        placed = False
        for row in range(6):
            label_y = x_start_y + row * (label_h + 6)
            label_x = max(2, min(width - 4 - label_w, int(round(display_coord - label_w / 2))))
            rect = (label_x, label_y, label_x + label_w, label_y + label_h)
            if rect[3] > height - 6 or not (rect[0] <= display_coord <= rect[2]):
                continue
            while len(x_rows) <= row:
                x_rows.append([])
            if not any(_rects_overlap(rect, occupied, gap=5) for occupied in x_rows[row]):
                x_rows[row].append(rect)
                _draw_edge_ruler_label(
                    draw,
                    rect=rect,
                    text=text,
                    color=color,
                    axis="x",
                    display_coord=display_coord,
                    font=x_font,
                )
                placed = True
                break
        if not placed:
            row = len(x_rows)
            label_y = min(height - label_h - 6, x_start_y + row * (label_h + 6))
            label_x = max(2, min(width - 4 - label_w, int(round(display_coord - label_w / 2))))
            rect = (label_x, label_y, label_x + label_w, label_y + label_h)
            x_rows.append([rect])
            _draw_edge_ruler_label(
                draw,
                rect=rect,
                text=text,
                color=color,
                axis="x",
                display_coord=display_coord,
                font=x_font,
            )

    y_cols: list[list[tuple[int, int, int, int]]] = [[]]
    y_start_x = content_width + 12
    y_col_width = max_y_label_width + 16
    for group in y_groups:
        text = _edge_label_text(group)
        color = _edge_label_color(group)
        display_coord = int(group["display_coord"])
        label_w, label_h = _text_box_size(draw, text, y_font)
        placed = False
        for col in range(2):
            label_x = y_start_x + col * y_col_width
            label_y = max(28, min(height - 6 - label_h, int(round(display_coord - label_h / 2))))
            rect = (label_x, label_y, label_x + label_w, label_y + label_h)
            if rect[2] > width - 6 or not (rect[1] <= display_coord <= rect[3]):
                continue
            while len(y_cols) <= col:
                y_cols.append([])
            if not any(_rects_overlap(rect, occupied, gap=2) for occupied in y_cols[col]):
                y_cols[col].append(rect)
                _draw_edge_ruler_label(
                    draw,
                    rect=rect,
                    text=text,
                    color=color,
                    axis="y",
                    display_coord=display_coord,
                    font=y_font,
                )
                placed = True
                break
        if not placed:
            label_x = y_start_x
            label_y = max(28, min(height - 6 - label_h, int(round(display_coord - label_h / 2))))
            rect = (label_x, label_y, label_x + label_w, label_y + label_h)
            y_cols[0].append(rect)
            _draw_edge_ruler_label(
                draw,
                rect=rect,
                text=text,
                color=color,
                axis="y",
                display_coord=display_coord,
                font=y_font,
            )

    return canvas.convert("RGB"), {
        "edge_label_style": "compact_edge_ruler",
        "edge_label_merge_threshold_px": EDGE_LABEL_MERGE_THRESHOLD_PX,
        "x_label_groups": [_edge_label_text(group) for group in x_groups],
        "y_label_groups": [_edge_label_text(group) for group in y_groups],
        "right_band_px": right_band,
        "bottom_band_px": bottom_band,
    }


def _save_quiet_table_structure_guide(
    *,
    table_structure: dict[str, Any] | None,
    background_image_path: Path,
    output_path: Path,
) -> str:
    image = Image.open(background_image_path).convert("RGB")
    draw = ImageDraw.Draw(image, "RGBA")
    if table_structure:
        for vline in table_structure.get("guide_vertical_lines", []):
            x = int(vline["x"])
            draw.line([(x, 0), (x, image.height - 1)], fill=(0, 92, 230, 48), width=2)
        for hline in table_structure.get("guide_horizontal_lines", []):
            y = int(hline["y"])
            draw.line([(0, y), (image.width - 1, y)], fill=(242, 124, 0, 48), width=2)
        for vline in table_structure.get("guide_vertical_lines", []):
            draw.line(
                [(int(vline["x"]), int(vline["y1"])), (int(vline["x"]), int(vline["y2"]))],
                fill=(0, 92, 230, 132),
                width=3,
            )
        for hline in table_structure.get("guide_horizontal_lines", []):
            draw.line(
                [(int(hline["x1"]), int(hline["y"])), (int(hline["x2"]), int(hline["y"]))],
                fill=(242, 124, 0, 132),
                width=3,
            )
        for point in table_structure.get("detected_intersections", []):
            x = int(point["x"])
            y = int(point["y"])
            draw.ellipse((x - 3, y - 3, x + 3, y + 3), fill=(220, 20, 20, 125))
    _save_image_as_png(image, output_path)
    return str(output_path)


def _draw_draft_edge_ruler_guide_on_image(
    image_path: Path,
    boxes: list[dict[str, int]],
    output_path: Path,
) -> tuple[str, dict[str, Any]]:
    image = Image.open(image_path).convert("RGB")
    guided, meta = _draw_draft_edge_ruler_labels(image, boxes, transform=lambda x, y: (x, y))
    _save_image_as_png(guided, output_path)
    return str(output_path), meta


def _clamped_union_box(
    boxes: list[dict[str, int]],
    *,
    width: int,
    height: int,
    margin_px: int,
    min_width: int = 320,
    min_height: int = 220,
) -> dict[str, int] | None:
    if not boxes:
        return None
    x1 = max(0, min(box["x1"] for box in boxes) - margin_px)
    y1 = max(0, min(box["y1"] for box in boxes) - margin_px)
    x2 = min(width, max(box["x2"] for box in boxes) + margin_px)
    y2 = min(height, max(box["y2"] for box in boxes) + margin_px)
    if x2 <= x1 or y2 <= y1:
        return None

    def expand_axis(start: int, end: int, limit: int, minimum: int) -> tuple[int, int]:
        current = end - start
        if current >= minimum or current >= limit:
            return start, end
        extra = minimum - current
        left = extra // 2
        right = extra - left
        start = max(0, start - left)
        end = min(limit, end + right)
        if end - start < minimum:
            if start == 0:
                end = min(limit, minimum)
            elif end == limit:
                start = max(0, limit - minimum)
        return start, end

    x1, x2 = expand_axis(x1, x2, width, min_width)
    y1, y2 = expand_axis(y1, y2, height, min_height)
    return {"x1": int(x1), "y1": int(y1), "x2": int(x2), "y2": int(y2)}


def _save_zoom_crop_with_absolute_ruler(
    *,
    image_path: Path,
    boxes: list[dict[str, int]],
    output_path: Path,
    width: int,
    height: int,
    ruler_step_px: int,
    margin_px: int = 140,
    draw_boxes: bool = True,
    draw_corner_labels: bool = False,
    draw_edge_ruler_labels: bool = False,
) -> dict[str, Any]:
    crop_box = _clamped_union_box(boxes, width=width, height=height, margin_px=margin_px)
    if not crop_box:
        return {}

    with Image.open(image_path) as source_im:
        source_im = source_im.convert("RGB")
        crop = source_im.crop((crop_box["x1"], crop_box["y1"], crop_box["x2"], crop_box["y2"]))

    crop_w, crop_h = crop.size
    longest = max(crop_w, crop_h)
    if longest <= 450:
        scale = 3
    elif longest <= 1000:
        scale = 2
    else:
        scale = 1

    if scale != 1:
        crop = crop.resize((crop_w * scale, crop_h * scale), Image.Resampling.LANCZOS)

    band = 96
    out = Image.new("RGB", (crop.width + band, crop.height + band), "white")
    out.paste(crop, (band, band))
    draw = ImageDraw.Draw(out, "RGBA")
    font = _label_font(18)
    small_font = _label_font(16)

    draw.rectangle((0, 0, out.width - 1, band - 1), fill=(245, 248, 252, 255), outline=(40, 80, 140, 255))
    draw.rectangle((0, 0, band - 1, out.height - 1), fill=(245, 248, 252, 255), outline=(40, 80, 140, 255))
    draw.text((8, 8), "absolute\noriginal\nx/y", fill=(30, 55, 95, 255), font=small_font)
    draw.text(
        (band + 8, 8),
        f"same coordinate system as original image / crop=({crop_box['x1']},{crop_box['y1']})-({crop_box['x2']},{crop_box['y2']}) / scale={scale}x",
        fill=(30, 55, 95, 255),
        font=small_font,
    )

    zoom_adjusted_step = ruler_step_px / max(scale, 1)
    step = max(10, _nearest_nice_interval(zoom_adjusted_step))
    first_x = ((crop_box["x1"] + step - 1) // step) * step
    for x in range(first_x, crop_box["x2"] + 1, step):
        sx = band + int(round((x - crop_box["x1"]) * scale))
        color = (0, 80, 210, 90 if x % (step * 4) else 150)
        draw.line((sx, band, sx, out.height), fill=color, width=1)
        if x % (step * 2) == 0:
            draw.text((sx + 2, 54), str(x), fill=(0, 70, 180, 255), font=font)

    first_y = ((crop_box["y1"] + step - 1) // step) * step
    for y in range(first_y, crop_box["y2"] + 1, step):
        sy = band + int(round((y - crop_box["y1"]) * scale))
        color = (220, 120, 0, 90 if y % (step * 4) else 150)
        draw.line((band, sy, out.width, sy), fill=color, width=1)
        if y % (step * 2) == 0:
            draw.text((6, sy + 2), str(y), fill=(190, 90, 0, 255), font=font)

    if draw_boxes and not draw_edge_ruler_labels:
        for idx, box in enumerate(boxes):
            x1 = band + int(round((box["x1"] - crop_box["x1"]) * scale))
            y1 = band + int(round((box["y1"] - crop_box["y1"]) * scale))
            x2 = band + int(round((box["x2"] - crop_box["x1"]) * scale))
            y2 = band + int(round((box["y2"] - crop_box["y1"]) * scale))
            draw.rectangle((x1, y1, x2, y2), outline=(255, 0, 0, 255), width=max(4, 3 * scale))
            label = f"[{idx}]"
            bbox = draw.textbbox((x1, max(band, y1 - 24)), label, font=font)
            draw.rectangle(
                (bbox[0] - 3, bbox[1] - 2, bbox[2] + 3, bbox[3] + 2),
                fill=(255, 255, 255, 230),
                outline=(255, 0, 0, 255),
            )
            draw.text((x1, max(band, y1 - 24)), label, fill=(255, 0, 0, 255), font=font)
        if draw_corner_labels:
            _draw_box_corner_labels(
                draw,
                boxes,
                transform=lambda original_x, original_y: (
                    band + int(round((original_x - crop_box["x1"]) * scale)),
                    band + int(round((original_y - crop_box["y1"]) * scale)),
                ),
                image_width=out.width,
                image_height=out.height,
                font=small_font,
            )

    edge_label_meta: dict[str, Any] = {}
    if draw_edge_ruler_labels:
        out, edge_label_meta = _draw_draft_edge_ruler_labels(
            out,
            boxes,
            transform=lambda original_x, original_y: (
                band + int(round((original_x - crop_box["x1"]) * scale)),
                band + int(round((original_y - crop_box["y1"]) * scale)),
            ),
        )

    _save_image_as_png(out, output_path)
    return {
        "path": str(output_path),
        "source_image": str(image_path),
        "crop_box": crop_box,
        "scale": scale,
        "ruler_step_px": step,
        "ruler_band_px": band,
        "draw_boxes": draw_boxes,
        "draw_corner_labels": draw_corner_labels,
        "draw_edge_ruler_labels": draw_edge_ruler_labels,
        "edge_label_meta": edge_label_meta,
        "image_width": out.width,
        "image_height": out.height,
    }


def _merged_positions(mask: Any, *, axis: int, threshold: int, tolerance: int) -> list[int]:
    import numpy as np

    projection = np.count_nonzero(mask > 0, axis=axis)
    runs: list[tuple[int, int]] = []
    start: int | None = None
    for idx, value in enumerate(projection):
        if value >= threshold and start is None:
            start = idx
        elif value < threshold and start is not None:
            runs.append((start, idx - 1))
            start = None
    if start is not None:
        runs.append((start, len(projection) - 1))

    positions = [int(round((left + right) / 2)) for left, right in runs]
    if not positions:
        return []

    merged: list[list[int]] = [[positions[0]]]
    for position in positions[1:]:
        if position - merged[-1][-1] <= tolerance:
            merged[-1].append(position)
        else:
            merged.append([position])
    return [int(round(sum(group) / len(group))) for group in merged]


def _line_span(mask: Any, *, orientation: str, position: int, band: int = 3) -> tuple[int, int]:
    import numpy as np

    height, width = mask.shape[:2]
    if orientation == "horizontal":
        top = max(0, position - band)
        bottom = min(height, position + band + 1)
        coords = np.where(mask[top:bottom, :] > 0)[1]
        if coords.size:
            return int(coords.min()), int(coords.max())
        return 0, width - 1

    left = max(0, position - band)
    right = min(width, position + band + 1)
    coords = np.where(mask[:, left:right] > 0)[0]
    if coords.size:
        return int(coords.min()), int(coords.max())
    return 0, height - 1


def _projection_run_width(projection: Any, *, position: int, threshold: int) -> int:
    left = max(0, position)
    right = min(len(projection) - 1, position)
    while left > 0 and projection[left - 1] >= threshold:
        left -= 1
    while right + 1 < len(projection) and projection[right + 1] >= threshold:
        right += 1
    return int(right - left + 1)


def _select_guide_line_indexes(lines: list[dict[str, int]], *, max_count: int) -> set[int]:
    if len(lines) <= max_count:
        return set(range(len(lines)))

    def score(index: int) -> tuple[int, int, int, int]:
        line = lines[index]
        return (
            int(line.get("actual_intersection_count", 0)),
            int(line.get("thickness", 1)),
            int(line.get("span_length", 0)),
            int(line.get("strength", 0)),
        )

    selected = sorted(range(len(lines)), key=score, reverse=True)[:max_count]
    return set(selected)


def create_table_structure_overlay(
    *,
    image_path: Path,
    output_dir: Path,
    base_stem: str | None = None,
    background_image_path: Path | None = None,
    max_labels: int = 160,
    thin_dense_guides: bool = False,
) -> dict[str, Any]:
    """Create a visual hint image for detected table rules and intersections."""
    output_dir.mkdir(parents=True, exist_ok=True)
    stem = base_stem or image_path.stem
    overlay_path = output_dir / f"{stem}__table_lines_intersections.png"
    json_path = output_dir / f"{stem}__table_lines_intersections.json"

    try:
        import cv2
        import numpy as np
    except ImportError as exc:
        payload = {
            "enabled": False,
            "warning": f"OpenCV is not available: {exc}",
            "overlay_image": "",
            "json_path": str(json_path),
            "horizontal_lines": [],
            "vertical_lines": [],
            "intersections": [],
        }
        _json_dump(json_path, payload)
        return payload

    cv_image = cv2.imdecode(np.fromfile(str(image_path), dtype=np.uint8), cv2.IMREAD_COLOR)
    if cv_image is None:
        raise RuntimeError(f"Could not read image for table-structure overlay: {image_path}")

    height, width = cv_image.shape[:2]
    gray = cv2.cvtColor(cv_image, cv2.COLOR_BGR2GRAY)
    gray = cv2.GaussianBlur(gray, (3, 3), 0)
    binary = cv2.adaptiveThreshold(
        gray,
        255,
        cv2.ADAPTIVE_THRESH_MEAN_C,
        cv2.THRESH_BINARY_INV,
        25,
        12,
    )

    horizontal_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (max(24, width // 35), 1))
    vertical_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(24, height // 35)))
    horizontal_mask = cv2.morphologyEx(binary, cv2.MORPH_OPEN, horizontal_kernel, iterations=1)
    vertical_mask = cv2.morphologyEx(binary, cv2.MORPH_OPEN, vertical_kernel, iterations=1)
    horizontal_mask = cv2.dilate(horizontal_mask, cv2.getStructuringElement(cv2.MORPH_RECT, (5, 2)), iterations=1)
    vertical_mask = cv2.dilate(vertical_mask, cv2.getStructuringElement(cv2.MORPH_RECT, (2, 5)), iterations=1)

    horizontal_threshold = max(18, int(width * 0.10))
    vertical_threshold = max(18, int(height * 0.08))
    horizontal_projection = np.count_nonzero(horizontal_mask > 0, axis=1)
    vertical_projection = np.count_nonzero(vertical_mask > 0, axis=0)

    horizontal_positions = _merged_positions(
        horizontal_mask,
        axis=1,
        threshold=horizontal_threshold,
        tolerance=8,
    )
    vertical_positions = _merged_positions(
        vertical_mask,
        axis=0,
        threshold=vertical_threshold,
        tolerance=8,
    )

    horizontal_lines: list[dict[str, int]] = []
    for y in horizontal_positions:
        x1, x2 = _line_span(horizontal_mask, orientation="horizontal", position=y)
        if x2 - x1 >= max(24, int(width * 0.08)):
            horizontal_lines.append(
                {
                    "y": y,
                    "x1": x1,
                    "x2": x2,
                    "span_length": x2 - x1,
                    "strength": int(horizontal_projection[y]),
                    "thickness": _projection_run_width(horizontal_projection, position=y, threshold=horizontal_threshold),
                    "actual_intersection_count": 0,
                }
            )

    vertical_lines: list[dict[str, int]] = []
    for x in vertical_positions:
        y1, y2 = _line_span(vertical_mask, orientation="vertical", position=x)
        if y2 - y1 >= max(24, int(height * 0.06)):
            vertical_lines.append(
                {
                    "x": x,
                    "y1": y1,
                    "y2": y2,
                    "span_length": y2 - y1,
                    "strength": int(vertical_projection[x]),
                    "thickness": _projection_run_width(vertical_projection, position=x, threshold=vertical_threshold),
                    "actual_intersection_count": 0,
                }
            )

    detected_intersections: list[dict[str, int]] = []
    for h_index, hline in enumerate(horizontal_lines):
        for v_index, vline in enumerate(vertical_lines):
            x = vline["x"]
            y = hline["y"]
            if hline["x1"] - 5 <= x <= hline["x2"] + 5 and vline["y1"] - 5 <= y <= vline["y2"] + 5:
                detected_intersections.append({"x": x, "y": y, "horizontal_index": h_index, "vertical_index": v_index})
                horizontal_lines[h_index]["actual_intersection_count"] += 1
                vertical_lines[v_index]["actual_intersection_count"] += 1

    if thin_dense_guides:
        max_vertical_guides = max(8, min(18, width // 120))
        max_horizontal_guides = max(8, min(22, height // 130))
        selected_horizontal_indexes = _select_guide_line_indexes(horizontal_lines, max_count=max_horizontal_guides)
        selected_vertical_indexes = _select_guide_line_indexes(vertical_lines, max_count=max_vertical_guides)
    else:
        selected_horizontal_indexes = set(range(len(horizontal_lines)))
        selected_vertical_indexes = set(range(len(vertical_lines)))

    guide_horizontal_lines = [
        {**line, "source_index": index}
        for index, line in enumerate(horizontal_lines)
        if index in selected_horizontal_indexes
    ]
    guide_vertical_lines = [
        {**line, "source_index": index}
        for index, line in enumerate(vertical_lines)
        if index in selected_vertical_indexes
    ]
    if thin_dense_guides:
        guide_intersections = [
            point
            for point in detected_intersections
            if point["horizontal_index"] in selected_horizontal_indexes and point["vertical_index"] in selected_vertical_indexes
        ]
        extended_intersections: list[dict[str, int]] = []
    else:
        extended_intersections = [
            {"x": int(vline["x"]), "y": int(hline["y"]), "horizontal_index": h_index, "vertical_index": v_index}
            for h_index, hline in enumerate(horizontal_lines)
            for v_index, vline in enumerate(vertical_lines)
        ]
        guide_intersections = extended_intersections

    draw_source = background_image_path or image_path
    pil_image = Image.open(draw_source).convert("RGB")
    draw = ImageDraw.Draw(pil_image, "RGBA")
    coordinate_font = _label_font(24)
    intersection_font = _label_font(20)

    # Add detected table rules as full-page guide lines on top of the fixed grid.
    for vline in guide_vertical_lines:
        x = vline["x"]
        draw.line([(x, 0), (x, height - 1)], fill=(0, 92, 230, 92), width=2)
    for hline in guide_horizontal_lines:
        y = hline["y"]
        draw.line([(0, y), (width - 1, y)], fill=(242, 124, 0, 92), width=2)

    # Re-draw the locally detected segment with higher contrast so the source of the guide is clear.
    for vline in guide_vertical_lines:
        draw.line([(vline["x"], vline["y1"]), (vline["x"], vline["y2"])], fill=(0, 92, 230, 170), width=3)
    for hline in guide_horizontal_lines:
        draw.line([(hline["x1"], hline["y"]), (hline["x2"], hline["y"])], fill=(242, 124, 0, 170), width=3)

    for idx, vline in enumerate(guide_vertical_lines):
        x = int(vline["x"])
        label = f"x{x}"
        label_y = 52 if idx % 2 == 0 else max(52, min(height - 82, int(vline["y1"]) - 34))
        label_x = min(max(x + 5, 0), max(0, width - 86))
        bbox = draw.textbbox((label_x, label_y), label, font=coordinate_font)
        draw.rectangle((bbox[0] - 4, bbox[1] - 3, bbox[2] + 4, bbox[3] + 3), fill=(255, 255, 255, 220))
        draw.text((label_x, label_y), label, fill=(0, 65, 185, 255), font=coordinate_font)

    for idx, hline in enumerate(guide_horizontal_lines):
        y = int(hline["y"])
        label = f"y{y}"
        label_x = 54 if idx % 2 == 0 else max(54, min(width - 92, int(hline["x1"]) - 88))
        label_y = min(max(y + 5, 0), max(0, height - 30))
        bbox = draw.textbbox((label_x, label_y), label, font=coordinate_font)
        draw.rectangle((bbox[0] - 4, bbox[1] - 3, bbox[2] + 4, bbox[3] + 3), fill=(255, 255, 255, 220))
        draw.text((label_x, label_y), label, fill=(184, 80, 0, 255), font=coordinate_font)

    for point in guide_intersections:
        x = int(point["x"])
        y = int(point["y"])
        draw.ellipse((x - 4, y - 4, x + 4, y + 4), fill=(220, 20, 20, 210))

    label_cap = min(max_labels, 80 if thin_dense_guides and len(guide_intersections) > 80 else max_labels)
    selected = guide_intersections
    if len(selected) > label_cap:
        sample_indexes = np.linspace(0, len(selected) - 1, label_cap, dtype=int)
        selected = [selected[int(index)] for index in sample_indexes]

    for point in selected:
        x = int(point["x"])
        y = int(point["y"])
        label = f"x{x} y{y}"
        label_x = min(max(x + 7, 0), max(0, width - 126))
        label_y = min(max(y - 27, 0), max(0, height - 26))
        bbox = draw.textbbox((label_x, label_y), label, font=intersection_font)
        draw.rectangle((bbox[0] - 3, bbox[1] - 2, bbox[2] + 3, bbox[3] + 2), fill=(255, 255, 255, 205))
        draw.text((label_x, label_y), label, fill=(190, 0, 0, 255), font=intersection_font)

    _save_image_as_png(pil_image, overlay_path)
    detected_guide_intersection_count = sum(
        1
        for point in detected_intersections
        if point["horizontal_index"] in selected_horizontal_indexes and point["vertical_index"] in selected_vertical_indexes
    )
    virtual_intersection_count = max(0, len(guide_horizontal_lines) * len(guide_vertical_lines) - detected_guide_intersection_count)
    if thin_dense_guides:
        guide_style = "fixed_grid_with_thinned_actual_table_rule_coordinates"
        note = (
            "The image keeps the fixed full-page ruler grid, overlays selected locally detected table rules "
            "extended across the page, and labels actual detected line intersections only. Dense rules are "
            "thinned by intersection count, line thickness, and span length; virtual intersections created "
            "only by line extension are excluded."
        )
        extended_intersection_count = 0
        excluded_virtual_intersection_count = virtual_intersection_count
    else:
        guide_style = "fixed_grid_with_extended_table_rule_coordinates"
        note = (
            "The image keeps the fixed full-page ruler grid, overlays all locally detected table rules "
            "extended across the page, and labels sampled extended rule intersections as coordinate anchors. "
            "Some red points may be virtual crossings created by line extension; they are coordinate aids only."
        )
        extended_intersection_count = len(extended_intersections)
        excluded_virtual_intersection_count = 0

    payload = {
        "enabled": True,
        "overlay_image": str(overlay_path),
        "json_path": str(json_path),
        "guide_style": guide_style,
        "thin_dense_guides": thin_dense_guides,
        "detection_image": str(image_path),
        "background_image": str(draw_source),
        "image_width": width,
        "image_height": height,
        "horizontal_line_count": len(horizontal_lines),
        "vertical_line_count": len(vertical_lines),
        "drawn_horizontal_line_count": len(guide_horizontal_lines),
        "drawn_vertical_line_count": len(guide_vertical_lines),
        "detected_intersection_count": len(detected_intersections),
        "drawn_intersection_count": len(guide_intersections),
        "virtual_intersection_count": virtual_intersection_count,
        "virtual_intersection_count_excluded": excluded_virtual_intersection_count,
        "extended_intersection_count": extended_intersection_count,
        "intersection_count": len(guide_intersections),
        "labeled_intersection_count": len(selected),
        "horizontal_lines": horizontal_lines,
        "vertical_lines": vertical_lines,
        "guide_horizontal_lines": guide_horizontal_lines,
        "guide_vertical_lines": guide_vertical_lines,
        "detected_intersections": detected_intersections,
        "guide_intersections": guide_intersections,
        "extended_intersections": extended_intersections,
        "intersections": guide_intersections,
        "note": note,
    }
    _json_dump(json_path, payload)
    return payload


def _build_prompt(
    *,
    instruction: str,
    route: TaskRouterResult,
    width: int,
    height: int,
    ruler_config: dict[str, int],
    use_table_structure_overlay: bool = False,
    thin_table_structure_guides: bool = False,
) -> str:
    route_json = json.dumps(route.plan.route.model_dump(mode="json"), ensure_ascii=False, indent=2)
    targets_json = json.dumps(_target_records(route), ensure_ascii=False, indent=2)
    table_structure_note = ""
    if use_table_structure_overlay:
        if thin_table_structure_guides:
            table_structure_note = """
- Image 3 keeps the full-page pixel ruler/grid and overlays selected locally detected table rule coordinates.
  Blue vertical rules and orange horizontal rules are thinned by actual intersection count, line thickness, and span length, then extended across the full page as additional coordinate guides.
  Blue/orange labels show detected x/y rule coordinates. Red points and sampled red labels show actual detected line intersections only; virtual crossings created only by line extension are intentionally excluded.
  This image is a non-authoritative coordinate aid. It may miss lines or over-detect visual strokes; use it only as a hint with Images 1 and 2.
""".rstrip()
        else:
            table_structure_note = """
- Image 3 keeps the full-page pixel ruler/grid and overlays locally detected table rule coordinates.
  Blue vertical rules and orange horizontal rules are extended across the full page as additional coordinate guides.
  Blue/orange labels show detected x/y rule coordinates. Red points and sampled red labels show extended rule intersections as coordinate anchors.
  Some red points may be virtual crossings created only by line extension; use them as coordinate aids, not as proof that a visible cell border exists there.
  This image is a non-authoritative coordinate aid. It may miss lines or over-detect visual strokes; use it only as a hint with Images 1 and 2.
""".rstrip()

    if route.used_llm:
        router_context = """
The upstream TaskRouter was enabled and may contain normalized targets.
Use those targets as strong guidance, but still verify them against the user's original instruction and the visible image.
""".strip()
        target_handling = """
- Treat every TaskRouter target independently when the target is specific.
- If there are multiple targets, return evidence for every visible target.
- Set target_index to the exact 0-based target_index from TaskRouter targets.
- Use target_label and target_role from the same target when possible.
- If one target requires multiple visible regions, return multiple matches with the same target_index.
""".strip()
    else:
        router_context = """
The upstream TaskRouter was disabled. The TaskRouter target list is only a generic container for the user's request, not a complete interpretation.
You must interpret the user's instruction directly from the text and the image, then return the evidence boxes.
""".strip()
        target_handling = """
- The TaskRouter targets may contain only one generic "primary request" target. Do not depend on row_key, column_key, or value_hint being present.
- Internally decompose the user instruction into concrete visual evidence objectives before choosing boxes.
- Keep target_index=0 when there is only the generic primary request target.
- If the instruction implies multiple evidence regions, return multiple matches with the same target_index and explain each region's role.
- Do not force all requests into a table-cell lookup. Choose the evidence pattern that best fits the image and instruction.
""".strip()

    return f"""
You are a vision evidence locator.

Your job is to interpret the user's instruction and return pixel boxes around the visible evidence on the provided image.
The image may be a table, form, report, chart, diagram, scanned document, photo, UI screenshot, or other visual material.

Router context:
{router_context}

User instruction:
{instruction}

Task route:
{route_json}

TaskRouter targets:
{targets_json}

Image size:
- width: {width}px
- height: {height}px

Images:
- Image 1 is a clean readability-enhanced reference image.
- Image 2 is the same image with a full-page pixel ruler/grid.
{table_structure_note}

Interpretation rules:
- First decide what type of visual evidence the instruction asks for: exact text/phrase, key-value field, table cell/range, chart mark/axis/legend, diagram region, photo/object/area, calculation/comparison evidence, or a combination.
- Identify the concrete entities, labels, objects, rows, groups, conditions, metrics, columns, values, or visual regions implied by the instruction.
- Populate interpreted_instruction, evidence_strategy, identified_entities, identified_attributes, and evidence_plan so the decision can be audited.
- If the instruction is abstract, return the visible evidence that most directly supports the requested judgment, not a decorative or merely nearby region.
- Do not target a fixed number of boxes. One box, several boxes, or no boxes can all be correct depending on the instruction and visible evidence.
- For a single requested item, prefer the minimum sufficient visible evidence. Add separate supporting boxes only when the direct evidence would be ambiguous without them.
- If several regions together support the instruction, return several precise boxes instead of one oversized box.
- For table-like structured content, the evidence may need row, column, label, header, or nearby grouping context to prove the selected value/area. Include that context when it is genuinely needed for verification.
- If the instruction asks for a single item, value, object, row, field, or phrase, the final direct evidence box must contain only that item and must not include adjacent candidate items.

Coordinate rules:
- Return pixel coordinates in the original image coordinate system.
- Origin is top-left. Use x1,y1 for top-left and x2,y2 for bottom-right.
- The grid does not change coordinates. Thin grid lines are every {ruler_config["grid_step_px"]} px; tick marks are every {ruler_config["tick_step_px"]} px; major ruler labels are every {ruler_config["major_step_px"]} px.
- Do not describe coordinates in words. Return the structured JSON only.

Target handling rules:
{target_handling}
- Do not stop after the first successful evidence region when the instruction needs more than one region.
- If multiple targets share the same column/key but have different rows/entities, resolve each row/entity separately.
- A shorter key may be contained in a longer visible label, for example an abbreviated name within a full official name. Use the visible longer label when it clearly refers to the same entity.
- Do not create a separate source/context/result box just to fill an expected role. Use evidence_role to describe boxes that are genuinely needed.

Evidence selection rules:
- For table lookups, connect the requested row/entity/group to the requested column/metric/condition, then box the intersection value or required range.
- In tables, verify row alignment and column alignment before returning a box. Avoid neighboring rows, neighboring columns, row numbers, units, and unrelated sub-cells.
- Table-rule guides are coordinate aids only. They help read x/y positions but do not replace visual verification on the clean image.
- Prefer the directly requested value cell as evidence_role="direct_value".
- Add separate label/header/context boxes only when the directly requested evidence alone is visually or semantically ambiguous. If local context can be safely included in the same draft box, do that instead of forcing extra boxes.
- For table cells, first read the exact visible value text in the target cell, then make the returned box include that exact value text.
- In the reason for every table-cell match, quote the exact visible value text that is inside the returned box.
- In dense tables without visible row separators, final boxes should cover the complete readable evidence item with a small margin, not just the black text pixels and not the whole row band.
- For numeric values or labels printed in a vertical list, set y1/y2 so only the requested line is inside the box, with a small readable margin above and below; leave the neighboring line outside the box.
- If adjacent cells contain different metrics such as amount vs count, attendance vs game count, rate vs total, or value vs label, choose the metric requested by value_hint and the user instruction.
- Do not select a small count, row number, unit, or neighboring sub-cell when the requested value is a larger adjacent numeric/text value.
- For text or phrase lookup, box the exact visible phrase/value. Include a label/context box only when the phrase alone is ambiguous.
- For form or key-value lookup, box the requested value and the field label when needed to prove what the value means.
- For chart or graph lookup, box the relevant mark/value/label and any axis, legend, or category label needed to prove the interpretation.
- For diagram, UI, photo, or visual area lookup, box the semantic region/object/state requested by the instruction, with concise context if needed.
- For calculation or comparison evidence, return the visible source values and the result/comparison value if those are present.
- For any modality, the number of boxes should follow the natural evidence structure, not the available evidence_role names.
- Omit decorative headers, unrelated rows, unrelated columns, and surrounding whitespace.
- Use small margins around text/cell/object content so the evidence is readable. As a default, leave roughly 4-12 px of margin in original image coordinates when feasible. Do not clip the box to the text-pixel boundary. Do not box the whole page unless the whole page is necessary.
- A readable margin is not permission to include a neighboring row, neighboring value, neighboring label, or unrelated object.
- Broad draft boxes are allowed only in pass 1 when refinement mode asks for them. Final boxes should be compact readable evidence boxes unless the user explicitly asks for a broad area or range.

Self-check before final answer:
- Every target with visible evidence should have at least one match.
- Every match's reason must refer only to visible content inside that box.
- For table-cell matches, the exact visible value named in the reason must be inside the returned box.
- For table-cell matches, the returned value box must be in the same row as the requested row/entity and the same column as the requested metric/header.
- If a final direct_value/source/context box contains two adjacent rows, two adjacent values, two adjacent labels, or multiple candidate objects when the request is singular, resize or split it before returning, while preserving a small readable margin around the selected evidence.
- If a target asks for several named items, make sure all named items are represented either as separate targets or separate matches.
""".strip()


def annotate_source_with_vision_targets(
    *,
    llm: Any,
    source: Path,
    instruction: str,
    route: TaskRouterResult,
    output_dir: Path,
    image_detail: str,
    dpi: int = 240,
    use_table_structure_overlay: bool = False,
    thin_table_structure_guides: bool = False,
    use_box_refinement: bool = False,
    use_refinement_comparison: bool = True,
    refinement_modes: list[str] | None = None,
    use_draft_box_review: bool = False,
) -> tuple[AnnotationResult, dict[str, Any]]:
    output_dir.mkdir(parents=True, exist_ok=True)
    target_page = (route.plan.route.target_pages or [1])[0]
    base_image = _source_to_image(source, output_dir, page=target_page, dpi=route.plan.route.downstream.render_dpi or dpi)
    with Image.open(base_image) as im:
        width, height = im.size

    prepared_image = output_dir / f"{base_image.stem}__vision_target_prepared.png"
    _prepare_llm_detection_image(base_image, prepared_image)
    grid_image = output_dir / f"{base_image.stem}__vision_target_grid.png"
    ruler_config = _dynamic_ruler_config(width, height)
    _save_ruler_image(
        image_path=prepared_image,
        output_path=grid_image,
        band_px=ruler_config["band_px"],
        tick_step_px=ruler_config["tick_step_px"],
        major_step_px=ruler_config["major_step_px"],
        grid_step_px=ruler_config["grid_step_px"],
        font_size=ruler_config["font_size"],
    )

    table_structure: dict[str, Any] | None = None
    table_structure_image = ""
    if use_table_structure_overlay:
        table_structure = create_table_structure_overlay(
            image_path=prepared_image,
            output_dir=output_dir,
            base_stem=base_image.stem,
            background_image_path=grid_image,
            thin_dense_guides=thin_table_structure_guides,
        )
        table_structure_image = str(table_structure.get("overlay_image") or "")

    prompt = _build_prompt(
        instruction=instruction,
        route=route,
        width=width,
        height=height,
        ruler_config=ruler_config,
        use_table_structure_overlay=bool(table_structure_image),
        thin_table_structure_guides=thin_table_structure_guides,
    )
    comparison_modes = (
        _normalize_refinement_modes(refinement_modes)
        if refinement_modes is not None
        else (list(DEFAULT_REFINEMENT_MODES) if use_refinement_comparison else [])
    )
    comparison_mode_set = set(comparison_modes)
    use_refinement_comparison = bool(comparison_modes)
    refinement_enabled = use_box_refinement or use_refinement_comparison
    use_draft_box_review = bool(use_draft_box_review and refinement_enabled)
    first_pass_prompt = prompt
    if refinement_enabled:
        draft_instruction = (
            "- This is pass 1. Return your best draft boxes.\n"
            "- The draft boxes will be rendered onto the image and reviewed in pass 2 within the same message history.\n"
        )
        if use_refinement_comparison:
            mode_summary = ", ".join(comparison_modes)
            draft_instruction = (
                "- This is pass 1. Return broad draft boxes for a second-pass refinement comparison.\n"
                "- Pass 1 is recall-oriented, not precision-oriented. Your draft boxes are search areas for pass 2.\n"
                "- Prioritize ensuring the target area is fully inside the box over minimizing the box.\n"
                "- Do not make a fixed number of draft boxes. Return only the broad draft boxes that are useful search areas for pass 2.\n"
                "- A single broad draft box is acceptable when it safely contains the requested evidence and enough local context.\n"
                "- Do not hug text or crop to the minimum text-pixel boundary in pass 1. Use generous padding around the likely evidence.\n"
                "- It is acceptable, and often preferred, for a draft box to include nearby label/header/row/column/axis/legend/context needed to identify the target.\n"
                "- Include enough local context so pass 2 can verify alignment, labels, category, object identity, or relationship when needed. Prefer including nearby context inside the same broad draft box over creating separate role boxes by default.\n"
                "- For table-like structured content, include enough row/column/label/header context for pass 2 to verify the selected value or area when that context is necessary.\n"
                "- For forms, charts, diagrams, UI screenshots, photos, or non-table images, include the complete semantic object/region plus a small surrounding context area.\n"
                "- A draft box may include some whitespace or neighboring context, but must not cover unrelated large regions or the whole page.\n"
                "- Treat earlier final compact-box instructions as pass-2 guidance only; for pass 1, broad but relevant containment is the goal.\n"
                f"- Requested comparison modes: {mode_summary}.\n"
                "- Each requested mode will be saved independently for visual comparison.\n"
                "- No comparison result will be adopted automatically as the final result.\n"
            )
        first_pass_prompt = (
            prompt
            + "\n\nRefinement mode:\n"
            + draft_instruction
        )
    prompt_path = output_dir / "vision_target_prompt.txt"
    prompt_path.write_text(first_pass_prompt, encoding="utf-8")
    targets_path = output_dir / "task_targets.json"
    _json_dump(targets_path, _target_records(route))

    message_content: list[dict[str, Any]] = [
        {"type": "text", "text": first_pass_prompt},
        {"type": "image_url", "image_url": {"url": _encode_image_as_data_url(prepared_image), "detail": image_detail}},
        {"type": "image_url", "image_url": {"url": _encode_image_as_data_url(grid_image), "detail": image_detail}},
    ]
    llm_input_images: list[dict[str, str | int]] = [
        {"index": 1, "role": "prepared_reference", "path": str(prepared_image), "detail": image_detail},
        {"index": 2, "role": "fixed_grid", "path": str(grid_image), "detail": image_detail},
    ]
    if table_structure_image:
        message_content.append(
            {
                "type": "image_url",
                "image_url": {"url": _encode_image_as_data_url(Path(table_structure_image)), "detail": image_detail},
            }
        )
        llm_input_images.append(
            {"index": 3, "role": "table_rule_coordinate_guide", "path": table_structure_image, "detail": image_detail}
        )

    msg = HumanMessage(content=message_content)
    conversation_messages: list[Any] = [msg]
    raw = _invoke_structured_output(
        llm,
        VisionTargetProbeOutput,
        conversation_messages,
        trace_name="vision_pass_1_draft",
    )
    draft_parsed = _parse_probe_output(raw)
    draft_result_path = output_dir / "vision_target_draft_result.json"
    _json_dump(draft_result_path, draft_parsed)

    parsed = draft_parsed
    refinement_prompt_path = ""
    refinement_result_path = ""
    draft_boxed = ""
    initial_draft_boxed = ""
    draft_review_prompt_path = ""
    draft_review_result_path = ""
    draft_review_boxed = ""
    draft_review_input_grid_image = ""
    draft_review_input_guide_image = ""
    draft_review_crop_images: list[dict[str, Any]] = []
    draft_review_applied = False
    refinement_changed = False
    refinement_variants: dict[str, Any] = {}
    full_overlay_draft_boxed = ""
    grid_draft_boxed = ""
    guide_draft_boxed = ""
    crop_zoom_draft_boxed = ""
    crop_zoom_grid_draft_boxed = ""
    crop_zoom_guide_draft_boxed = ""
    crop_zoom_info: dict[str, Any] = {}
    crop_zoom_grid_info: dict[str, Any] = {}
    crop_zoom_guide_info: dict[str, Any] = {}
    guide_draft_edge_label_meta: dict[str, Any] = {}

    def _save_variant_boxed(result: VisionTargetProbeOutput, suffix: str) -> str:
        variant_boxes: list[dict[str, int]] = []
        for variant_match in result.matches:
            variant_clamped = _clamp_box(variant_match.box.model_dump(), width, height)
            if variant_clamped:
                variant_boxes.append(variant_clamped)
        if not variant_boxes:
            return ""
        variant_path = output_dir / f"{base_image.stem}__vision_target_boxed__{suffix}.png"
        variant_image = _draw_red_boxes_on_image(base_image, variant_boxes, stroke_width=4, padding_px=2)
        _save_image_as_png(variant_image, variant_path)
        return str(variant_path)

    def _boxes_from_result(result: VisionTargetProbeOutput) -> list[dict[str, int]]:
        result_boxes: list[dict[str, int]] = []
        for result_match in result.matches:
            result_clamped = _clamp_box(result_match.box.model_dump(), width, height)
            if result_clamped:
                result_boxes.append(result_clamped)
        return result_boxes

    if refinement_enabled and draft_parsed.matches:
        draft_boxes: list[dict[str, int]] = []
        for draft_match in draft_parsed.matches:
            clamped = _clamp_box(draft_match.box.model_dump(), width, height)
            if not clamped:
                continue
            draft_boxes.append(clamped)

        if draft_boxes:
            draft_boxed_path = output_dir / f"{base_image.stem}__vision_target_draft_boxed.png"
            draft_boxed_im = _draw_red_boxes_on_image(
                base_image,
                draft_boxes,
                stroke_width=6,
                padding_px=6,
                annotations=None,
            )
            _save_image_as_png(draft_boxed_im, draft_boxed_path)
            draft_boxed = str(draft_boxed_path)
            initial_draft_boxed = draft_boxed

            draft_history = [
                msg,
                AIMessage(content=json.dumps(draft_parsed.model_dump(mode="json"), ensure_ascii=False, indent=2)),
            ]

            if use_refinement_comparison:
                quiet_guide_path = output_dir / f"{base_image.stem}__table_lines_quiet_guide.png"
                guide_background = Path(
                    _save_quiet_table_structure_guide(
                        table_structure=table_structure,
                        background_image_path=grid_image,
                        output_path=quiet_guide_path,
                    )
                )

                if use_draft_box_review:
                    draft_review_input_grid_path = (
                        output_dir / f"{base_image.stem}__vision_target_draft_review_input__grid.png"
                    )
                    draft_review_input_guide_path = (
                        output_dir / f"{base_image.stem}__vision_target_draft_review_input__guide.png"
                    )
                    draft_review_input_grid_image = _draw_draft_boxes_on_image(
                        grid_image,
                        draft_boxes,
                        draft_review_input_grid_path,
                        corner_labels=False,
                    )
                    draft_review_input_guide_image, draft_review_edge_label_meta = (
                        _draw_draft_edge_ruler_guide_on_image(
                            guide_background,
                            draft_boxes,
                            draft_review_input_guide_path,
                        )
                    )
                    draft_review_crop_images = []
                    for draft_index, draft_box in enumerate(draft_boxes, start=1):
                        box_with_label = {**draft_box, "label_index": draft_index}
                        crop_path = output_dir / (
                            f"{base_image.stem}__vision_target_draft_review_crop_B{draft_index}.png"
                        )
                        crop_info = _save_zoom_crop_with_absolute_ruler(
                            image_path=guide_background,
                            boxes=[box_with_label],
                            output_path=crop_path,
                            width=width,
                            height=height,
                            ruler_step_px=ruler_config["grid_step_px"],
                            margin_px=90,
                            draw_edge_ruler_labels=True,
                        )
                        if crop_info:
                            draft_review_crop_images.append(
                                {
                                    "label": f"B{draft_index} crop",
                                    "path": str(crop_path),
                                    "crop_info": crop_info,
                                }
                            )

                    draft_review_prompt_path_obj = output_dir / "vision_target_draft_review_prompt.txt"
                    draft_review_result_path_obj = output_dir / "vision_target_draft_review_result.json"
                    original_instruction_json = json.dumps(instruction, ensure_ascii=False)
                    draft_review_prompt = f"""
You are performing Pass 1.5 draft-box QA before the final comparison modes.

This is not the final evidence-box pass.
The goal is to verify and correct the broad draft boxes from Pass 1 so later comparison modes receive better search areas.

Original user instruction, which is the source of truth:
{original_instruction_json}

Use the retained message history:
- Earlier images contain the clean reference, the full-page grid image, and optional table-rule guide.
- The previous assistant message contains your broad draft structured JSON, but its interpreted_instruction, evidence_plan, reasons, warnings, labels, and claimed readings may be wrong.
- The new full-page images show those broad draft boxes on the fixed grid and coordinate-guide views.
- The B-specific crop images show each draft box region enlarged. Their rulers still use original-image coordinates, not crop-local coordinates. Use these crops only to inspect the proposed draft boxes; do not treat them as proof that no better evidence exists elsewhere.

{EDGE_RULER_LEGEND_PROMPT}

Task:
- Treat every Pass 1 draft box as a hypothesis, not as an anchor that must be preserved.
- Do not inherit Pass 1's semantic interpretation. Use Pass 1 boxes only as visual candidates.
- If Pass 1 changed, corrected, substituted, or reinterpreted any requested entity, value, phrase, object, condition, relationship, or conclusion, discard that reinterpretation and return to the original user instruction above.
- First compare the visible content inside and around each draft box against the original user instruction. Check whether the boxed evidence actually supports the requested text, object, area, relationship, condition, or conclusion.
- If a draft box is plausible but imperfect, return a corrected broad draft box.
- If a draft box is on the wrong content, unrelated to the instruction, or cannot support the requested conclusion, ignore its location and search the full-page images again to identify the correct evidence area from the image.
- When searching again, use the full-page images as the authority. Do not limit the search to the B-specific crops, and do not make a crop-local conclusion about the whole page.
- If the correct evidence is outside all Pass 1 draft boxes or only visible in the earlier clean/reference/grid images, add or replace broad draft boxes so later comparison modes start from the right area.
- If two draft boxes are duplicates for the same evidence and one is unnecessary, merge or remove the duplicate.
- Do not turn draft boxes into final tight evidence boxes in this pass.
- Keep boxes broad enough to contain the likely evidence and the local context needed for Pass 2 verification.
- Prefer containing the target safely over making a small box, but avoid whole-page or unrelated large-region boxes.
- Return corrected broad draft boxes in the original image coordinate system: width={width}px, height={height}px.
- Keep target_index values from the original draft where possible.
- Populate interpreted_instruction, evidence_strategy, identified_entities, identified_attributes, and evidence_plan.
- Return structured JSON only.
""".strip()
                    draft_review_prompt_path_obj.write_text(draft_review_prompt, encoding="utf-8")
                    draft_review_content: list[dict[str, Any]] = [
                        {"type": "text", "text": draft_review_prompt},
                        {"type": "text", "text": "Image: full-page fixed-grid image with Pass 1 broad draft boxes."},
                        {
                            "type": "image_url",
                            "image_url": {
                                "url": _encode_image_as_data_url(Path(draft_review_input_grid_image)),
                                "detail": image_detail,
                            },
                        },
                        {
                            "type": "text",
                            "text": "Image: full-page coordinate-guide image with Pass 1 broad draft boxes and compact edge-ruler labels.",
                        },
                        {
                            "type": "image_url",
                            "image_url": {
                                "url": _encode_image_as_data_url(Path(draft_review_input_guide_image)),
                                "detail": image_detail,
                            },
                        },
                    ]
                    for crop_item in draft_review_crop_images:
                        draft_review_content.extend(
                            [
                                {
                                    "type": "text",
                                    "text": (
                                        f"Image: {crop_item['label']} for Pass 1.5 draft QA. "
                                        "This crop is enlarged but still uses original-image coordinates."
                                    ),
                                },
                                {
                                    "type": "image_url",
                                    "image_url": {
                                        "url": _encode_image_as_data_url(Path(crop_item["path"])),
                                        "detail": image_detail,
                                    },
                                },
                            ]
                        )
                    draft_review_messages = draft_history + [HumanMessage(content=draft_review_content)]
                    draft_review_raw = _invoke_structured_output(
                        llm,
                        VisionTargetProbeOutput,
                        draft_review_messages,
                        trace_name="vision_pass_1_5_draft_review",
                    )
                    draft_review_parsed = _parse_probe_output(draft_review_raw)
                    _json_dump(draft_review_result_path_obj, draft_review_parsed)
                    draft_review_prompt_path = str(draft_review_prompt_path_obj)
                    draft_review_result_path = str(draft_review_result_path_obj)
                    next_image_index = len(llm_input_images) + 1
                    for role, path in [
                        ("draft_review_full_page_grid", draft_review_input_grid_image),
                        ("draft_review_full_page_guide_edge_ruler", draft_review_input_guide_image),
                    ]:
                        if path:
                            llm_input_images.append(
                                {
                                    "index": next_image_index,
                                    "role": role,
                                    "path": path,
                                    "detail": image_detail,
                                }
                            )
                            next_image_index += 1
                    for crop_item in draft_review_crop_images:
                        llm_input_images.append(
                            {
                                "index": next_image_index,
                                "role": f"draft_review_{crop_item['label'].replace(' ', '_').lower()}",
                                "path": crop_item["path"],
                                "detail": image_detail,
                            }
                        )
                        next_image_index += 1

                    reviewed_boxes = _boxes_from_result(draft_review_parsed)
                    if reviewed_boxes:
                        draft_review_applied = True
                        draft_boxes = reviewed_boxes
                        parsed = draft_review_parsed
                        draft_review_boxed_path = output_dir / f"{base_image.stem}__vision_target_draft_review_boxed.png"
                        draft_review_boxed_image = _draw_red_boxes_on_image(
                            base_image,
                            draft_boxes,
                            stroke_width=6,
                            padding_px=6,
                            annotations=None,
                        )
                        _save_image_as_png(draft_review_boxed_image, draft_review_boxed_path)
                        draft_review_boxed = str(draft_review_boxed_path)
                        draft_boxed = draft_review_boxed
                        draft_history = draft_review_messages + [
                            AIMessage(
                                content=json.dumps(
                                    draft_review_parsed.model_dump(mode="json"),
                                    ensure_ascii=False,
                                    indent=2,
                                )
                            )
                        ]

                grid_draft_path = output_dir / f"{base_image.stem}__vision_target_draft_boxed__grid.png"
                guide_draft_path = output_dir / f"{base_image.stem}__vision_target_draft_boxed__guide.png"
                grid_draft_boxed = _draw_draft_boxes_on_image(
                    grid_image,
                    draft_boxes,
                    grid_draft_path,
                    corner_labels=False,
                )
                guide_draft_boxed, guide_draft_edge_label_meta = _draw_draft_edge_ruler_guide_on_image(
                    guide_background,
                    draft_boxes,
                    guide_draft_path,
                )
                full_overlay_draft_boxed = guide_draft_boxed

                if "crop_zoom" in comparison_mode_set:
                    crop_zoom_grid_draft_path = (
                        output_dir / f"{base_image.stem}__vision_target_draft_boxed__crop_zoom_grid.png"
                    )
                    crop_zoom_grid_info = _save_zoom_crop_with_absolute_ruler(
                        image_path=grid_image,
                        boxes=draft_boxes,
                        output_path=crop_zoom_grid_draft_path,
                        width=width,
                        height=height,
                        ruler_step_px=ruler_config["grid_step_px"],
                    )
                    crop_zoom_grid_draft_boxed = str(crop_zoom_grid_draft_path) if crop_zoom_grid_info else ""
                    crop_zoom_guide_draft_path = (
                        output_dir / f"{base_image.stem}__vision_target_draft_boxed__crop_zoom_guide.png"
                    )
                    crop_zoom_guide_info = _save_zoom_crop_with_absolute_ruler(
                        image_path=guide_background,
                        boxes=draft_boxes,
                        output_path=crop_zoom_guide_draft_path,
                        width=width,
                        height=height,
                        ruler_step_px=ruler_config["grid_step_px"],
                        draw_edge_ruler_labels=True,
                    )
                    crop_zoom_guide_draft_boxed = str(crop_zoom_guide_draft_path) if crop_zoom_guide_info else ""
                    crop_zoom_info = crop_zoom_guide_info or crop_zoom_grid_info
                    crop_zoom_draft_boxed = crop_zoom_guide_draft_boxed or crop_zoom_grid_draft_boxed

                full_overlay_prompt_path = output_dir / "vision_target_refinement_prompt__full_overlay.txt"
                full_overlay_result_path = output_dir / "vision_target_refined_full_overlay_result.json"
                full_overlay_boxed = ""
                full_overlay_parsed = VisionTargetProbeOutput(
                    contains=False,
                    warnings=["Full overlay mode was not requested."],
                )
                if "full_overlay" in comparison_mode_set:
                    full_overlay_prompt = f"""
You are now reviewing your own broad draft boxes from the previous assistant message.

Use the retained message history:
- Earlier images contain the clean reference, the full-page grid image, and optional table-rule guide.
- The previous assistant message contains your broad draft structured JSON.
- The new images show the broad draft boxes rendered on the full-page fixed grid and on the full-page coordinate guide.
- The coordinate-guide draft image extends each broad draft-box edge to the right/bottom ruler bands and labels those edges compactly.

{EDGE_RULER_LEGEND_PROMPT}

Task:
- Re-read the original user instruction. Do not assume the broad draft boxes are correct.
- Use both draft-overlay images and the full-page context to decide whether each draft box contains the right text/value/object/region.
- Return final boxes that are precise enough for evidence review, but keep a small readable margin around the selected evidence. Broad draft boxes are only hints; final boxes should be compact, not clipped to text pixels.
- As a default, leave roughly 4-12 px of margin in original image coordinates when feasible. This margin should improve readability, not include neighboring evidence candidates.
- If a draft box contains multiple adjacent rows, values, labels, phrases, objects, or candidate regions, resize or split it so each final box identifies the requested evidence item while preserving a small readable margin.
- For a singular requested value/object/field/phrase, the final direct_value box should exclude the neighboring value/object/field/phrase above, below, left, or right, but it should not hug the selected text/object pixels.
- In dense text/table areas, do not return an estimated row band when the visible printed value is smaller. Use a compact readable evidence area around the full printed value/text/object.
- You may add, remove, split, merge, or move boxes when that better represents the user's requested evidence.
- Keep target_index values from the draft unless a new box belongs to the same primary request.
- Coordinates must remain in the original image coordinate system: width={width}px, height={height}px.
- Populate interpreted_instruction, evidence_strategy, identified_entities, identified_attributes, and evidence_plan.
- For table evidence, verify row alignment and column alignment. For non-table evidence, verify the semantic visual region/object/state.
- Return structured JSON only.
""".strip()
                    full_overlay_prompt_path.write_text(full_overlay_prompt, encoding="utf-8")
                    full_overlay_messages = draft_history + [
                        HumanMessage(
                            content=[
                                {"type": "text", "text": full_overlay_prompt},
                                {"type": "text", "text": "Image: fixed-grid image with broad draft boxes."},
                                {
                                    "type": "image_url",
                                    "image_url": {
                                        "url": _encode_image_as_data_url(Path(grid_draft_boxed)),
                                        "detail": image_detail,
                                    },
                                },
                                {
                                    "type": "text",
                                    "text": "Image: coordinate-guide image with broad draft boxes and compact edge-ruler labels.",
                                },
                                {
                                    "type": "image_url",
                                    "image_url": {
                                        "url": _encode_image_as_data_url(Path(guide_draft_boxed)),
                                        "detail": image_detail,
                                    },
                                },
                            ]
                        )
                    ]
                    full_overlay_raw = _invoke_structured_output(
                        llm,
                        VisionTargetProbeOutput,
                        full_overlay_messages,
                        trace_name="vision_pass_2_full_overlay",
                    )
                    full_overlay_parsed = _parse_probe_output(full_overlay_raw)
                    full_overlay_boxed = _save_variant_boxed(full_overlay_parsed, "full_overlay")
                    _json_dump(full_overlay_result_path, full_overlay_parsed)

                crop_zoom_prompt_path = output_dir / "vision_target_refinement_prompt__crop_zoom.txt"
                crop_zoom_result_path = output_dir / "vision_target_refined_crop_zoom_result.json"
                crop_zoom_boxed = ""
                crop_zoom_parsed = VisionTargetProbeOutput(
                    contains=False,
                    warnings=["Crop zoom mode was not requested."],
                )
                if "crop_zoom" in comparison_mode_set:
                    crop_zoom_parsed = VisionTargetProbeOutput(
                        contains=False,
                        warnings=["Crop zoom image was not produced because no valid draft crop could be computed."],
                    )
                    if crop_zoom_info:
                        crop = crop_zoom_info["crop_box"]
                        crop_zoom_prompt = f"""
You are now reviewing your own broad draft boxes from the previous assistant message.

Use the retained message history:
- Earlier images contain the clean full-page reference, the full-page grid image, and optional table-rule guide.
- The previous assistant message contains your broad draft structured JSON.
- The new images are zoomed crops around the draft boxes:
  1. fixed-grid crop with broad draft boxes,
  2. coordinate-guide crop with broad draft boxes and compact edge-ruler labels.
- The coordinate-guide draft crop extends each broad draft-box edge to the right/bottom ruler bands and labels those edges compactly.

{EDGE_RULER_LEGEND_PROMPT}

Crop metadata:
- Original image size: width={width}px, height={height}px.
- Crop in original coordinates: x1={crop["x1"]}, y1={crop["y1"]}, x2={crop["x2"]}, y2={crop["y2"]}.
- The crop image is scaled by {crop_zoom_info["scale"]}x for readability.
- The ruler labels on the crop are original-image coordinates.

Coordinate contract:
- The coordinate system never changes across the original image, crop image, and zoomed crop image.
- The same visible point must have the same x/y coordinate in every view.
- The crop/zoom is only a magnified display of the original coordinate plane.
- Use only the printed absolute original-coordinate rulers and crop metadata for coordinate values.
- Do not create or use a crop-local coordinate system.

Task:
- Re-read the original user instruction. Do not assume the broad draft boxes are correct.
- Use the zoomed crop to make reliable boundaries around the requested evidence, keeping a small readable margin.
- Broad draft boxes are only hints; final boxes should be compact readable evidence boxes, not boxes clipped to text pixels.
- As a default, leave roughly 4-12 px of margin in original image coordinates when feasible. This margin should improve readability, not include neighboring evidence candidates.
- If a draft box contains multiple adjacent rows, values, labels, phrases, objects, or candidate regions, resize or split it so each final box identifies the requested evidence item while preserving a small readable margin.
- For a singular requested value/object/field/phrase, the final direct_value box should exclude the neighboring value/object/field/phrase above, below, left, or right, but it should not hug the selected text/object pixels.
- In dense text/table areas, do not return an estimated row band when the visible printed value is smaller. Use a compact readable evidence area around the full printed value/text/object.
- Return final coordinates in the original image coordinate system, not crop-image pixel coordinates.
- If the correct evidence is partly outside the crop, use the retained full-page images and return original-image coordinates.
- You may add, remove, split, merge, or move boxes when that better represents the user's requested evidence.
- Populate interpreted_instruction, evidence_strategy, identified_entities, identified_attributes, and evidence_plan.
- For any reason that quotes a visible value or text, make sure that exact value or text is inside the returned box.
- Return structured JSON only.
""".strip()
                        crop_zoom_prompt_path.write_text(crop_zoom_prompt, encoding="utf-8")
                        crop_zoom_messages = draft_history + [
                            HumanMessage(
                                content=[
                                    {"type": "text", "text": crop_zoom_prompt},
                                    {"type": "text", "text": "Image: fixed-grid crop with broad draft boxes."},
                                    {
                                        "type": "image_url",
                                        "image_url": {
                                            "url": _encode_image_as_data_url(Path(crop_zoom_grid_draft_boxed)),
                                            "detail": image_detail,
                                        },
                                    },
                                    {
                                        "type": "text",
                                        "text": "Image: coordinate-guide crop with broad draft boxes and compact edge-ruler labels.",
                                    },
                                    {
                                        "type": "image_url",
                                        "image_url": {
                                            "url": _encode_image_as_data_url(Path(crop_zoom_guide_draft_boxed)),
                                            "detail": image_detail,
                                        },
                                    },
                                ]
                            )
                        ]
                        crop_zoom_raw = _invoke_structured_output(
                            llm,
                            VisionTargetProbeOutput,
                            crop_zoom_messages,
                            trace_name="vision_pass_2_crop_zoom",
                        )
                        crop_zoom_parsed = _parse_probe_output(crop_zoom_raw)
                        crop_zoom_boxed = _save_variant_boxed(crop_zoom_parsed, "crop_zoom")
                    else:
                        crop_zoom_prompt_path.write_text(
                            "Crop zoom image was not produced because no valid draft crop could be computed.",
                            encoding="utf-8",
                        )
                else:
                    pass
                if "crop_zoom" in comparison_mode_set:
                    _json_dump(crop_zoom_result_path, crop_zoom_parsed)

                comparison_summary_path = output_dir / "vision_target_refinement_comparison_summary.json"
                refinement_prompt_path = str(output_dir / "vision_target_refinement_prompt__comparison.txt")
                Path(refinement_prompt_path).write_text(
                    "Refinement comparison ran requested second-pass variants: "
                    + ", ".join(comparison_modes)
                    + ". No variant is adopted automatically.",
                    encoding="utf-8",
                )
                refinement_variants = {
                    "mode": "comparison_only",
                    "selection_policy": "none",
                    "selected": "",
                    "requested_modes": comparison_modes,
                    "available_modes": list(REFINEMENT_MODE_LABELS),
                    "draft_review": {
                        "enabled": use_draft_box_review,
                        "applied": draft_review_applied,
                        "prompt_path": draft_review_prompt_path,
                        "result_path": draft_review_result_path,
                        "input_images": [
                            draft_review_input_grid_image,
                            draft_review_input_guide_image,
                            *[str(item.get("path", "")) for item in draft_review_crop_images],
                        ],
                        "boxed_image": draft_review_boxed,
                    },
                }
                if "full_overlay" in comparison_mode_set:
                    refinement_variants["full_overlay"] = {
                        "label": REFINEMENT_MODE_LABELS["full_overlay"],
                        "input_image": guide_draft_boxed,
                        "input_images": [grid_draft_boxed, guide_draft_boxed],
                        "input_image_labels": [
                            "full-page fixed-grid image with broad draft boxes",
                            "full-page coordinate-guide image with broad draft boxes and compact edge-ruler labels",
                        ],
                        "edge_label_meta": guide_draft_edge_label_meta,
                        "prompt_path": str(full_overlay_prompt_path),
                        "result_path": str(full_overlay_result_path),
                        "boxed_image": full_overlay_boxed,
                        "match_count": len(full_overlay_parsed.matches),
                    }
                if "crop_zoom" in comparison_mode_set:
                    refinement_variants["crop_zoom"] = {
                        "label": REFINEMENT_MODE_LABELS["crop_zoom"],
                        "input_image": crop_zoom_guide_draft_boxed,
                        "input_images": [crop_zoom_grid_draft_boxed, crop_zoom_guide_draft_boxed],
                        "input_image_labels": [
                            "fixed-grid crop with broad draft boxes",
                            "coordinate-guide crop with broad draft boxes and compact edge-ruler labels",
                        ],
                        "prompt_path": str(crop_zoom_prompt_path),
                        "result_path": str(crop_zoom_result_path),
                        "boxed_image": crop_zoom_boxed,
                        "crop_info": crop_zoom_info,
                        "grid_crop_info": crop_zoom_grid_info,
                        "guide_crop_info": crop_zoom_guide_info,
                        "match_count": len(crop_zoom_parsed.matches),
                    }
                _json_dump(comparison_summary_path, refinement_variants)
                refinement_result_path = str(comparison_summary_path)
                refinement_changed = False
                next_input_index = len(llm_input_images) + 1
                llm_input_images.append(
                    {
                        "index": next_input_index,
                        "role": "draft_boxes_for_comparison_base",
                        "path": draft_boxed,
                        "detail": image_detail,
                    }
                )
                next_input_index += 1
                for role, image in [
                    ("full_page_grid_with_draft_boxes", grid_draft_boxed),
                    ("full_page_guide_with_draft_boxes_and_edge_ruler_labels", guide_draft_boxed),
                    ("crop_zoom_grid_with_draft_boxes", crop_zoom_grid_draft_boxed),
                    ("crop_zoom_guide_with_draft_boxes_and_edge_ruler_labels", crop_zoom_guide_draft_boxed),
                ]:
                    if image:
                        llm_input_images.append(
                            {
                                "index": next_input_index,
                                "role": role,
                                "path": image,
                                "detail": image_detail,
                            }
                        )
                        next_input_index += 1
            else:
                refinement_prompt = f"""
You are now reviewing your own draft boxes from the previous assistant message.

Use the retained message history:
- Earlier images contain the clean reference, the grid image, and optional table-rule guide.
- The previous assistant message contains your draft structured JSON.
- The new image shows those draft boxes rendered on the original image with visible box indexes.

Task:
- Re-read the original user instruction. Do not assume the draft boxes are correct.
- If every draft box is correct, return the same boxes as final.
- If any box is shifted, too large, too small, on the wrong row/column/value/object/region, or missing evidence, return corrected final boxes.
- If a draft box contains multiple adjacent rows, values, labels, phrases, objects, or candidate regions for a singular request, resize or split it before returning the final boxes, while preserving a small readable margin around the selected evidence.
- As a default, leave roughly 4-12 px of margin in original image coordinates when feasible. This margin should improve readability, not include neighboring evidence candidates.
- If the first pass misunderstood the task type, change evidence_strategy and the boxes accordingly.
- You may add, remove, split, or merge boxes when that better represents the user's requested evidence.
- Keep the same target_index values.
- Coordinates must remain in the original image coordinate system: width={width}px, height={height}px.
- Populate interpreted_instruction, evidence_strategy, identified_entities, identified_attributes, and evidence_plan in the final response.
- For any reason that quotes a visible value or text, make sure that exact value or text is inside the returned box.
- For table evidence, verify row alignment and column alignment again before returning final boxes.
- Return structured JSON only.
""".strip()
                refinement_prompt_path_obj = output_dir / "vision_target_refinement_prompt.txt"
                refinement_prompt_path_obj.write_text(refinement_prompt, encoding="utf-8")
                refinement_prompt_path = str(refinement_prompt_path_obj)

                conversation_messages = draft_history + [
                    HumanMessage(
                        content=[
                            {"type": "text", "text": refinement_prompt},
                            {
                                "type": "image_url",
                                "image_url": {"url": _encode_image_as_data_url(draft_boxed_path), "detail": image_detail},
                            },
                        ]
                    )
                ]
                refined_raw = _invoke_structured_output(
                    llm,
                    VisionTargetProbeOutput,
                    conversation_messages,
                    trace_name="vision_pass_2_refinement",
                )
                refined_parsed = _parse_probe_output(refined_raw)
                refinement_result_path_obj = output_dir / "vision_target_refined_result.json"
                _json_dump(refinement_result_path_obj, refined_parsed)
                refinement_result_path = str(refinement_result_path_obj)
                refinement_changed = refined_parsed.model_dump(mode="json") != draft_parsed.model_dump(mode="json")
                parsed = refined_parsed

                llm_input_images.append(
                    {
                        "index": 4,
                        "role": "draft_boxes_for_refinement",
                        "path": draft_boxed,
                        "detail": image_detail,
                    }
                )

    result_path = output_dir / "vision_target_result.json"
    _json_dump(result_path, parsed)

    boxes: list[dict[str, int]] = []
    annotations: list[AnnotationInfo] = []
    for match in parsed.matches:
        clamped = _clamp_box(match.box.model_dump(), width, height)
        if not clamped:
            continue
        boxes.append(clamped)
        phrase = f"target[{match.target_index}] {match.target_label or match.target_role}".strip()
        annotations.append(
            AnnotationInfo(
                phrase=phrase,
                reason=match.reason,
                box=BoundingBox(**clamped),
            )
        )

    if boxes:
        boxed = output_dir / f"{base_image.stem}__vision_target_boxed.png"
        boxed_im = _draw_red_boxes_on_image(base_image, boxes, stroke_width=4, padding_px=2)
        _save_image_as_png(boxed_im, boxed)
    else:
        boxed = base_image

    annotation = AnnotationResult(
        image_path=boxed,
        original_image_path=base_image,
        annotations=annotations,
        image_width=width,
        image_height=height,
    )
    annotation_path = output_dir / "annotation_result.json"
    _json_dump(annotation_path, annotation)

    manifest = {
        "executor": "vision_target_locator",
        "instruction": instruction,
        "source": str(source),
        "output_dir": str(output_dir),
        "image_detail": image_detail,
        "ruler_config": ruler_config,
        "llm_input_images": llm_input_images,
        "target_count": len(route.plan.targets),
        "match_count": len(parsed.matches),
        "base_image": str(base_image),
        "prepared_image": str(prepared_image),
        "grid_image": str(grid_image),
        "use_table_structure_overlay": use_table_structure_overlay,
        "thin_table_structure_guides": thin_table_structure_guides,
        "use_box_refinement": use_box_refinement,
        "use_refinement_comparison": use_refinement_comparison,
        "use_draft_box_review": use_draft_box_review,
        "refinement_modes": comparison_modes,
        "box_refinement": {
            "enabled": refinement_enabled,
            "comparison_enabled": use_refinement_comparison,
            "comparison_mode": "comparison_only" if use_refinement_comparison else "",
            "selection_policy": "none" if use_refinement_comparison else "",
            "requested_modes": comparison_modes,
            "draft_result_path": str(draft_result_path),
            "initial_draft_boxed_image": initial_draft_boxed,
            "draft_boxed_image": draft_boxed,
            "draft_review_enabled": use_draft_box_review,
            "draft_review_applied": draft_review_applied,
            "draft_review_prompt_path": draft_review_prompt_path,
            "draft_review_result_path": draft_review_result_path,
            "draft_review_input_grid_image": draft_review_input_grid_image,
            "draft_review_input_guide_image": draft_review_input_guide_image,
            "draft_review_crop_images": draft_review_crop_images,
            "draft_review_boxed_image": draft_review_boxed,
            "grid_draft_boxed_image": grid_draft_boxed,
            "guide_draft_boxed_image": guide_draft_boxed,
            "full_overlay_draft_boxed_image": full_overlay_draft_boxed,
            "crop_zoom_draft_boxed_image": crop_zoom_draft_boxed,
            "crop_zoom_grid_draft_boxed_image": crop_zoom_grid_draft_boxed,
            "crop_zoom_guide_draft_boxed_image": crop_zoom_guide_draft_boxed,
            "refinement_prompt_path": refinement_prompt_path,
            "refinement_result_path": refinement_result_path,
            "changed": refinement_changed,
            "selected_variant": "",
            "variants": refinement_variants,
            "conversation_message_count": len(draft_history) if refinement_enabled and draft_boxed else len(conversation_messages),
        },
        "table_structure_image": table_structure_image,
        "table_structure_json": str(table_structure.get("json_path")) if table_structure else "",
        "table_structure_counts": {
            "guide_style": table_structure.get("guide_style") if table_structure else "",
            "thin_dense_guides": table_structure.get("thin_dense_guides") if table_structure else False,
            "horizontal_line_count": table_structure.get("horizontal_line_count") if table_structure else 0,
            "vertical_line_count": table_structure.get("vertical_line_count") if table_structure else 0,
            "drawn_horizontal_line_count": table_structure.get("drawn_horizontal_line_count") if table_structure else 0,
            "drawn_vertical_line_count": table_structure.get("drawn_vertical_line_count") if table_structure else 0,
            "detected_intersection_count": table_structure.get("detected_intersection_count") if table_structure else 0,
            "drawn_intersection_count": table_structure.get("drawn_intersection_count") if table_structure else 0,
            "virtual_intersection_count": table_structure.get("virtual_intersection_count") if table_structure else 0,
            "virtual_intersection_count_excluded": table_structure.get("virtual_intersection_count_excluded") if table_structure else 0,
            "extended_intersection_count": table_structure.get("extended_intersection_count") if table_structure else 0,
            "intersection_count": table_structure.get("intersection_count") if table_structure else 0,
            "labeled_intersection_count": table_structure.get("labeled_intersection_count") if table_structure else 0,
        },
        "boxed_image": str(boxed),
        "prompt_path": str(prompt_path),
        "targets_path": str(targets_path),
        "draft_result_path": str(draft_result_path),
        "initial_draft_boxed_image": initial_draft_boxed,
        "draft_boxed_image": draft_boxed,
        "draft_review_enabled": use_draft_box_review,
        "draft_review_applied": draft_review_applied,
        "draft_review_prompt_path": draft_review_prompt_path,
        "draft_review_result_path": draft_review_result_path,
        "draft_review_input_grid_image": draft_review_input_grid_image,
        "draft_review_input_guide_image": draft_review_input_guide_image,
        "draft_review_crop_images": draft_review_crop_images,
        "draft_review_boxed_image": draft_review_boxed,
        "grid_draft_boxed_image": grid_draft_boxed,
        "guide_draft_boxed_image": guide_draft_boxed,
        "full_overlay_draft_boxed_image": full_overlay_draft_boxed,
        "crop_zoom_draft_boxed_image": crop_zoom_draft_boxed,
        "crop_zoom_grid_draft_boxed_image": crop_zoom_grid_draft_boxed,
        "crop_zoom_guide_draft_boxed_image": crop_zoom_guide_draft_boxed,
        "crop_zoom_info": crop_zoom_info,
        "crop_zoom_grid_info": crop_zoom_grid_info,
        "crop_zoom_guide_info": crop_zoom_guide_info,
        "refinement_prompt_path": refinement_prompt_path,
        "refinement_result_path": refinement_result_path,
        "refinement_variants": refinement_variants,
        "result_path": str(result_path),
        "annotation_path": str(annotation_path),
        "warnings": parsed.warnings,
    }
    manifest_path = output_dir / "manifest.json"
    _json_dump(manifest_path, manifest)
    manifest["manifest_path"] = str(manifest_path)
    return annotation, manifest


def run_probe(
    *,
    source: Path,
    instruction: str,
    output_dir: Path,
    locator_model: str,
    image_detail: str,
    dpi: int = 240,
    use_table_structure_overlay: bool = False,
    thin_table_structure_guides: bool = False,
    use_box_refinement: bool = False,
    use_refinement_comparison: bool = True,
    refinement_modes: list[str] | None = None,
    use_draft_box_review: bool = False,
) -> dict[str, Any]:
    output_dir.mkdir(parents=True, exist_ok=True)
    run_started_perf = time.perf_counter()
    llm_trace_path = output_dir / "llm_trace.json"
    llm_trace = LLMTraceCollector(run_id=output_dir.name)
    llm_trace_token = set_current_llm_trace(llm_trace)
    try:
        manifest = _run_probe_impl(
            source=source,
            instruction=instruction,
            output_dir=output_dir,
            locator_model=locator_model,
            image_detail=image_detail,
            dpi=dpi,
            use_table_structure_overlay=use_table_structure_overlay,
            thin_table_structure_guides=thin_table_structure_guides,
            use_box_refinement=use_box_refinement,
            use_refinement_comparison=use_refinement_comparison,
            refinement_modes=refinement_modes,
            use_draft_box_review=use_draft_box_review,
        )
        llm_trace.finish_run(started_perf=run_started_perf)
        llm_trace_payload = llm_trace.to_json()
        _json_dump(llm_trace_path, llm_trace_payload)
        manifest["llm_trace"] = llm_trace_payload["summary"]
        manifest["llm_trace_json"] = str(llm_trace_path)
        _json_dump(output_dir / "manifest.json", manifest)
        return manifest
    except BaseException:
        llm_trace.finish_run(started_perf=run_started_perf)
        _json_dump(llm_trace_path, llm_trace.to_json())
        raise
    finally:
        reset_current_llm_trace(llm_trace_token)


def run_sources_probe(
    *,
    sources: list[Path],
    instruction: str,
    output_dir: Path,
    locator_model: str,
    image_detail: str,
    dpi: int = 240,
    use_table_structure_overlay: bool = True,
    thin_table_structure_guides: bool = False,
    use_box_refinement: bool = False,
    use_refinement_comparison: bool = True,
    refinement_modes: list[str] | None = None,
    use_draft_box_review: bool = False,
    instruction_map: dict[str, Any] | None = None,
) -> dict[str, Any]:
    output_dir.mkdir(parents=True, exist_ok=True)
    run_started_perf = time.perf_counter()
    llm_trace_path = output_dir / "llm_trace.json"
    llm_trace = LLMTraceCollector(run_id=output_dir.name)
    llm_trace_token = set_current_llm_trace(llm_trace)
    try:
        manifest = _run_sources_probe_impl(
            sources=sources,
            instruction=instruction,
            output_dir=output_dir,
            locator_model=locator_model,
            image_detail=image_detail,
            dpi=dpi,
            use_table_structure_overlay=use_table_structure_overlay,
            thin_table_structure_guides=thin_table_structure_guides,
            use_box_refinement=use_box_refinement,
            use_refinement_comparison=use_refinement_comparison,
            refinement_modes=refinement_modes,
            use_draft_box_review=use_draft_box_review,
            instruction_map=instruction_map,
        )
        llm_trace.finish_run(started_perf=run_started_perf)
        llm_trace_payload = llm_trace.to_json()
        _json_dump(llm_trace_path, llm_trace_payload)
        manifest["llm_trace"] = llm_trace_payload["summary"]
        manifest["llm_trace_json"] = str(llm_trace_path)
        _json_dump(output_dir / "manifest.json", manifest)
        return manifest
    except BaseException:
        llm_trace.finish_run(started_perf=run_started_perf)
        _json_dump(llm_trace_path, llm_trace.to_json())
        raise
    finally:
        reset_current_llm_trace(llm_trace_token)


def _run_sources_probe_impl(
    *,
    sources: list[Path],
    instruction: str,
    output_dir: Path,
    locator_model: str,
    image_detail: str,
    dpi: int = 240,
    use_table_structure_overlay: bool = True,
    thin_table_structure_guides: bool = False,
    use_box_refinement: bool = False,
    use_refinement_comparison: bool = True,
    refinement_modes: list[str] | None = None,
    use_draft_box_review: bool = False,
    instruction_map: dict[str, Any] | None = None,
) -> dict[str, Any]:
    output_dir.mkdir(parents=True, exist_ok=True)
    source_paths = [Path(source) for source in sources]
    for source in source_paths:
        if not source.exists():
            raise FileNotFoundError(source)

    batch_route = route_task(
        instruction=instruction,
        sources=source_paths,
        llm=None,
        use_llm=False,
        model_name="",
    )
    batch_route_path = output_dir / "task_route.json"
    _json_dump(batch_route_path, batch_route)

    input_items = _expand_capture_sources(source_paths, output_dir=output_dir, dpi=dpi)
    for item in input_items:
        item_instructions = resolve_instructions_for_item(
            global_instruction=instruction,
            instruction_map=instruction_map,
            item=item,
        )
        item["instructions"] = item_instructions
        item["instruction"] = _join_item_instructions(item_instructions)
    items_path = output_dir / "expanded_inputs.json"
    _json_dump(
        items_path,
        [
            {key: str(value) if isinstance(value, Path) else value for key, value in item.items()}
            for item in input_items
        ],
    )

    locator_llm = build_llm(locator_model)
    workbook_items: list[dict[str, Any]] = []
    item_payloads: list[dict[str, Any]] = []
    vision_count = 0
    csv_count = 0
    unsupported_count = 0

    for item_index, item in enumerate(input_items, start=1):
        item_type = item["type"]
        item_path = Path(item["path"])
        item_label = str(item.get("label") or item_path.name)
        item_instructions = _normalize_instruction_value(item.get("instructions"))
        item_instruction = _join_item_instructions(item_instructions) or instruction
        item_dir = output_dir / "items" / f"{item_index:03d}_{re_safe(item.get('sheet_prefix') or item_path.stem)}"
        item_dir.mkdir(parents=True, exist_ok=True)

        if item_type == "csv":
            csv_count += 1
            workbook_items.append(
                {
                    "type": "csv",
                    "csv_path": item_path,
                    "instructions": item_instructions or [instruction],
                    "sheet_prefix": item.get("sheet_prefix") or f"CSV_{item_index:02d}",
                }
            )
            item_payloads.append(
                {
                    **{key: str(value) if isinstance(value, Path) else value for key, value in item.items()},
                    "executor": "csv_sheet_geometry",
                    "status": "queued_for_combined_excel",
                    "instructions": item_instructions,
                }
            )
            continue

        if item_type != "image":
            unsupported_count += 1
            item_payloads.append(
                {
                    **{key: str(value) if isinstance(value, Path) else value for key, value in item.items()},
                    "executor": "unsupported",
                    "status": "skipped",
                    "warning": item.get("warning") or "Unsupported input type.",
                }
            )
            continue

        vision_count += 1
        item_route = route_task(
            instruction=item_instruction,
            sources=[item_path],
            llm=None,
            use_llm=False,
            model_name="",
        )
        item_route_path = item_dir / "task_route.json"
        _json_dump(item_route_path, item_route)
        annotation, meta = annotate_source_with_vision_targets(
            llm=locator_llm,
            source=item_path,
            instruction=item_instruction,
            route=item_route,
            output_dir=item_dir / "vision_target_locator",
            image_detail=image_detail,
            dpi=int(item_route.plan.route.downstream.render_dpi or dpi),
            use_table_structure_overlay=use_table_structure_overlay,
            thin_table_structure_guides=thin_table_structure_guides,
            use_box_refinement=use_box_refinement,
            use_refinement_comparison=use_refinement_comparison,
            refinement_modes=refinement_modes,
            use_draft_box_review=use_draft_box_review,
        )
        captures = capture_entries_from_vision_result(
            instruction=item_instruction,
            annotation=annotation,
            meta=meta,
            use_refinement_comparison=use_refinement_comparison,
            source_label=item_label,
        )
        workbook_items.append(
            {
                "type": "vision",
                "captures": captures,
                "sheet_name_prefix": item.get("sheet_prefix") or f"Evidence_{item_index:02d}",
            }
        )
        item_payloads.append(
            {
                **{key: str(value) if isinstance(value, Path) else value for key, value in item.items()},
                "executor": "vision_target_locator",
                "status": "ok",
                "route_json": str(item_route_path),
                "manifest_json": str(meta.get("manifest_path") or ""),
                "annotation_json": str(meta.get("annotation_path") or ""),
                "boxed_image": str(meta.get("boxed_image") or annotation.image_path),
                "base_image": str(meta.get("base_image") or annotation.original_image_path),
                "match_count": len(annotation.annotations),
                "capture_sheet_count": len(captures),
                "executor_meta": meta,
            }
        )

    excel_capture_path = output_dir / "excel_capture" / "evidence_capture.xlsx"
    create_evidence_workbook_from_items(
        output_excel_path=excel_capture_path,
        items=workbook_items,
        csv_interpretation_llm=locator_llm,
        use_shape_overlay=True,
        use_textbox_annotation=True,
    )

    manifest = {
        "instruction": instruction,
        "sources": [str(source) for source in source_paths],
        "output_dir": str(output_dir),
        "locator_model": locator_model,
        "image_detail": image_detail,
        "use_table_structure_overlay": use_table_structure_overlay,
        "thin_table_structure_guides": thin_table_structure_guides,
        "use_box_refinement": use_box_refinement,
        "use_refinement_comparison": use_refinement_comparison,
        "use_draft_box_review": use_draft_box_review,
        "instruction_map": instruction_map or {},
        "refinement_modes": refinement_modes if refinement_modes is not None else list(DEFAULT_REFINEMENT_MODES),
        "task_route_json": str(batch_route_path),
        "expanded_inputs_json": str(items_path),
        "input_count": len(input_items),
        "vision_item_count": vision_count,
        "csv_item_count": csv_count,
        "unsupported_item_count": unsupported_count,
        "items": item_payloads,
        "excel_capture": str(excel_capture_path),
    }
    _json_dump(output_dir / "manifest.json", manifest)
    return manifest


def _run_probe_impl(
    *,
    source: Path,
    instruction: str,
    output_dir: Path,
    locator_model: str,
    image_detail: str,
    dpi: int = 240,
    use_table_structure_overlay: bool = False,
    thin_table_structure_guides: bool = False,
    use_box_refinement: bool = False,
    use_refinement_comparison: bool = True,
    refinement_modes: list[str] | None = None,
    use_draft_box_review: bool = False,
) -> dict[str, Any]:
    output_dir.mkdir(parents=True, exist_ok=True)
    route = route_task(
        instruction=instruction,
        sources=[source],
        llm=None,
        use_llm=False,
        model_name="",
    )
    _json_dump(output_dir / "task_route.json", route)
    locator_llm = build_llm(locator_model)
    annotation, meta = annotate_source_with_vision_targets(
        llm=locator_llm,
        source=source,
        instruction=instruction,
        route=route,
        output_dir=output_dir,
        image_detail=image_detail,
        dpi=dpi,
        use_table_structure_overlay=use_table_structure_overlay,
        thin_table_structure_guides=thin_table_structure_guides,
        use_box_refinement=use_box_refinement,
        use_refinement_comparison=use_refinement_comparison,
        refinement_modes=refinement_modes,
        use_draft_box_review=use_draft_box_review,
    )

    capture_entries: list[dict[str, Any]] = []
    base_image = Path(meta["base_image"])
    width = int(annotation.image_width)
    height = int(annotation.image_height)
    variants = meta.get("refinement_variants") or {}
    if use_refinement_comparison and isinstance(variants, dict):
        if meta.get("draft_review_applied"):
            capture_entries.append(
                _capture_entry(
                    sheet_name="Pass 1.5 Draft",
                    description=f"Pass 1.5 draft boxes: {instruction}",
                    annotation_result=annotation,
                    image_path=base_image,
                )
            )
        for mode_key in variants.get("requested_modes", []):
            mode_data = variants.get(mode_key) or {}
            if not isinstance(mode_data, dict):
                continue
            result_path = Path(str(mode_data.get("result_path") or ""))
            if not result_path.is_file():
                continue
            mode_output = _parse_probe_output(json.loads(result_path.read_text(encoding="utf-8")))
            mode_annotation = _annotation_result_from_probe_output(
                probe_output=mode_output,
                base_image=base_image,
                boxed_image=mode_data.get("boxed_image") or None,
                width=width,
                height=height,
            )
            mode_label = str(mode_data.get("label") or REFINEMENT_MODE_LABELS.get(mode_key, mode_key))
            capture_entries.append(
                _capture_entry(
                    sheet_name=mode_label,
                    description=f"{mode_label}: {instruction}",
                    annotation_result=mode_annotation,
                    image_path=base_image,
                )
            )
    if not capture_entries:
        capture_entries.append(
            _capture_entry(
                sheet_name="Vision Result",
                description=instruction,
                annotation_result=annotation,
                image_path=base_image,
            )
        )
    excel_capture_path = output_dir / "excel_capture" / f"{re_safe(source.stem)}__evidence_capture.xlsx"
    create_capture_workbook_from_annotation_results(
        output_excel_path=excel_capture_path,
        captures=capture_entries,
        sheet_name_prefix="Evidence",
        use_shape_overlay=True,
        use_textbox_annotation=True,
    )
    meta["excel_capture_path"] = str(excel_capture_path)
    meta["excel_capture_sheet_count"] = len(capture_entries)

    manifest = {
        "instruction": instruction,
        "source": str(source),
        "output_dir": str(output_dir),
        "locator_model": locator_model,
        "image_detail": image_detail,
        "target_count": len(route.plan.targets),
        "match_count": len(annotation.annotations),
        "base_image": meta["base_image"],
        "prepared_image": meta["prepared_image"],
        "grid_image": meta["grid_image"],
        "ruler_config": meta.get("ruler_config", {}),
        "use_table_structure_overlay": use_table_structure_overlay,
        "thin_table_structure_guides": thin_table_structure_guides,
        "use_box_refinement": use_box_refinement,
        "use_refinement_comparison": use_refinement_comparison,
        "use_draft_box_review": use_draft_box_review,
        "refinement_modes": meta.get("refinement_modes", []),
        "box_refinement": meta.get("box_refinement", {}),
        "table_structure_image": meta.get("table_structure_image", ""),
        "table_structure_json": meta.get("table_structure_json", ""),
        "table_structure_counts": meta.get("table_structure_counts", {}),
        "boxed_image": meta["boxed_image"],
        "task_route_json": str(output_dir / "task_route.json"),
        "task_targets_json": meta["targets_path"],
        "result_json": meta["result_path"],
        "annotation_json": meta["annotation_path"],
        "excel_capture": str(excel_capture_path),
    }
    _json_dump(output_dir / "manifest.json", manifest)
    return manifest


def main() -> None:
    parser = argparse.ArgumentParser(description="Probe Vision coordinate extraction with TaskRouter targets and a grid image.")
    parser.add_argument("--source", action="append", default=[], help="Source file or directory. May be provided multiple times.")
    parser.add_argument("--source-dir", action="append", default=[], help="Directory containing PDF/image/CSV sources.")
    parser.add_argument("--instruction", required=True)
    parser.add_argument(
        "--instruction-map",
        "--instructions-json",
        dest="instructions_json",
        default="",
        help=(
            "Optional JSON object or JSON file path for per-source instructions. "
            "Keys may be source file names, rendered page names, or PDF page keys like document.pdf#page=2."
        ),
    )
    parser.add_argument("--output-dir", default="")
    parser.add_argument("--locator-model", default="gpt-5.4")
    parser.add_argument("--image-detail", default="high")
    parser.add_argument("--use-table-structure-overlay", action="store_true")
    parser.add_argument("--thin-table-structure-guides", action="store_true")
    parser.add_argument("--use-box-refinement", action="store_true")
    parser.add_argument(
        "--use-refinement-comparison",
        dest="use_refinement_comparison",
        action="store_true",
        default=True,
        help="Run comparison-mode refinement. This is the default and uses crop_zoom unless --refinement-modes is specified.",
    )
    parser.add_argument(
        "--no-refinement-comparison",
        dest="use_refinement_comparison",
        action="store_false",
        help="Disable comparison-mode refinement and run a single-pass probe unless --use-box-refinement is set.",
    )
    parser.add_argument(
        "--use-draft-box-review",
        dest="use_draft_box_review",
        action="store_true",
        default=False,
        help="Run optional Pass 1.5 draft-box QA before comparison modes.",
    )
    parser.add_argument(
        "--no-draft-box-review",
        dest="use_draft_box_review",
        action="store_false",
        help="Disable Pass 1.5 draft-box QA. This is the default.",
    )
    parser.add_argument(
        "--refinement-modes",
        default="",
        help=(
            "Comma-separated comparison modes to run. "
            "Valid: full_overlay,crop_zoom. "
            "Passing this enables comparison mode; use 'none' to disable."
        ),
    )
    args = parser.parse_args()

    source_paths = [Path(source) for source in [*args.source, *args.source_dir]]
    if not source_paths:
        raise ValueError("At least one --source or --source-dir is required.")
    for source in source_paths:
        if not source.exists():
            raise FileNotFoundError(source)
    if args.output_dir:
        output_dir = Path(args.output_dir)
    else:
        safe_stem = re_safe(source_paths[0].stem if len(source_paths) == 1 else "batch")
        run_id = f"{time.strftime('%Y%m%d_%H%M%S')}_{safe_stem}_{uuid.uuid4().hex[:8]}"
        output_dir = Path("data/output/vision_target_probe") / run_id

    refinement_modes = None
    use_refinement_comparison = args.use_refinement_comparison
    if args.refinement_modes.strip():
        refinement_modes = _normalize_refinement_modes(args.refinement_modes)
        use_refinement_comparison = bool(refinement_modes)
    instruction_map = _load_instruction_map(args.instructions_json)

    manifest = run_sources_probe(
        sources=source_paths,
        instruction=args.instruction,
        output_dir=output_dir,
        locator_model=args.locator_model,
        image_detail=args.image_detail,
        use_table_structure_overlay=args.use_table_structure_overlay,
        thin_table_structure_guides=args.thin_table_structure_guides,
        use_box_refinement=args.use_box_refinement,
        use_refinement_comparison=use_refinement_comparison,
        refinement_modes=refinement_modes,
        use_draft_box_review=args.use_draft_box_review,
        instruction_map=instruction_map,
    )
    print(json.dumps(manifest, ensure_ascii=False, indent=2))


def re_safe(value: str) -> str:
    import re

    return re.sub(r"[^A-Za-z0-9_.-]+", "_", value).strip("._")[:40] or "source"


if __name__ == "__main__":
    main()
