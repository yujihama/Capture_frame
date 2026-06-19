from __future__ import annotations

import json
import math
import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable, Literal, Optional

from pydantic import BaseModel, Field

from src.capture_poc import (
    AnnotationInfo,
    AnnotationResult,
    BoundingBox,
    _box_iou,
    _clamp_box,
    _draw_red_boxes_on_image,
    _save_image_as_png,
    capture_insert_csv_sheet,
    render_pdf_to_png_pages,
)
from src.task_router import TaskRouterResult, _invoke_structured_output


@dataclass
class PdfWord:
    text: str
    page: int
    x1_pt: float
    y1_pt: float
    x2_pt: float
    y2_pt: float
    block: int
    line: int
    word_no: int

    @property
    def cx_pt(self) -> float:
        return (self.x1_pt + self.x2_pt) / 2.0

    @property
    def cy_pt(self) -> float:
        return (self.y1_pt + self.y2_pt) / 2.0

    @property
    def height_pt(self) -> float:
        return max(0.1, self.y2_pt - self.y1_pt)


@dataclass
class PdfTextUnit:
    id: str
    page: int
    kind: Literal["word", "line", "row", "block"]
    text: str
    box: dict[str, int]
    words: list[PdfWord]


class PdfGeometrySelection(BaseModel):
    phrase: str = Field("", description="Original user instruction or target phrase.")
    evidence_unit: Literal["row_column_intersection", "single_candidate", "multiple_candidates"] = "single_candidate"
    row_candidate_ids: list[str] = Field(default_factory=list)
    column_candidate_ids: list[str] = Field(default_factory=list)
    value_candidate_ids: list[str] = Field(default_factory=list)
    context_candidate_ids: list[str] = Field(default_factory=list)
    reason: str = ""
    evidence_role: str = "combined"
    confidence: Literal["high", "medium", "low"] = "medium"


class PdfGeometrySelectionOutput(BaseModel):
    selections: list[PdfGeometrySelection] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)


def _norm_text(value: str) -> str:
    text = unicodedata.normalize("NFKC", str(value or "")).casefold()
    text = re.sub(r"[\s\u3000]+", "", text)
    return text


def _term_candidates(value: str) -> list[str]:
    normalized = unicodedata.normalize("NFKC", str(value or ""))
    parts = re.split(r"[、。，．,\s\u3000/／:：;；\n\r\t]+|(?:の|を|が|は|で|に|と|から|まで|した|する|確認|検証|参照)", normalized)
    terms: list[str] = []
    for part in parts:
        part = part.strip()
        if len(_norm_text(part)) >= 2:
            terms.append(part)
    if len(_norm_text(normalized)) >= 2:
        terms.append(normalized)
    unique: list[str] = []
    seen: set[str] = set()
    for term in terms:
        key = _norm_text(term)
        if key and key not in seen:
            unique.append(term)
            seen.add(key)
    return unique


def _union_boxes(boxes: Iterable[dict[str, int]]) -> Optional[dict[str, int]]:
    valid = list(boxes)
    if not valid:
        return None
    return {
        "x1": min(box["x1"] for box in valid),
        "y1": min(box["y1"] for box in valid),
        "x2": max(box["x2"] for box in valid),
        "y2": max(box["y2"] for box in valid),
    }


def _word_box_px(word: PdfWord, *, scale: float, width: int, height: int, pad_px: int = 2) -> dict[str, int]:
    return {
        "x1": max(0, int(math.floor(word.x1_pt * scale)) - pad_px),
        "y1": max(0, int(math.floor(word.y1_pt * scale)) - pad_px),
        "x2": min(width - 1, int(math.ceil(word.x2_pt * scale)) + pad_px),
        "y2": min(height - 1, int(math.ceil(word.y2_pt * scale)) + pad_px),
    }


def _words_box_px(words: list[PdfWord], *, scale: float, width: int, height: int, pad_px: int = 3) -> dict[str, int]:
    boxes = [_word_box_px(word, scale=scale, width=width, height=height, pad_px=pad_px) for word in words]
    merged = _union_boxes(boxes) or {"x1": 0, "y1": 0, "x2": 1, "y2": 1}
    return merged


def _group_words_by_y(words: list[PdfWord]) -> list[list[PdfWord]]:
    if not words:
        return []
    heights = sorted(word.height_pt for word in words)
    median_h = heights[len(heights) // 2]
    threshold = max(3.2, median_h * 0.55)
    groups: list[list[PdfWord]] = []
    for word in sorted(words, key=lambda item: (item.cy_pt, item.x1_pt)):
        for group in groups:
            group_cy = sum(item.cy_pt for item in group) / len(group)
            if abs(word.cy_pt - group_cy) <= threshold:
                group.append(word)
                break
        else:
            groups.append([word])
    for group in groups:
        group.sort(key=lambda item: item.x1_pt)
    groups.sort(key=lambda group: (sum(item.cy_pt for item in group) / len(group), min(item.x1_pt for item in group)))
    return groups


def _rendered_page_size(page: Any, dpi: int) -> tuple[int, int]:
    scale = dpi / 72.0
    return int(round(page.rect.width * scale)), int(round(page.rect.height * scale))


def _extract_pdf_text_units(pdf_path: Path, *, dpi: int, page_numbers: list[int]) -> tuple[list[PdfTextUnit], dict[str, PdfTextUnit]]:
    import fitz

    scale = dpi / 72.0
    units: list[PdfTextUnit] = []
    doc = fitz.open(stream=pdf_path.read_bytes(), filetype="pdf")
    try:
        for page_number in page_numbers:
            if page_number < 1 or page_number > doc.page_count:
                continue
            page = doc.load_page(page_number - 1)
            width, height = _rendered_page_size(page, dpi)
            raw_words = page.get_text("words", sort=True) or []
            words: list[PdfWord] = []
            for raw in raw_words:
                if len(raw) < 8:
                    continue
                x1, y1, x2, y2, text, block, line, word_no = raw[:8]
                text = str(text or "").strip()
                if not text:
                    continue
                words.append(
                    PdfWord(
                        text=text,
                        page=page_number,
                        x1_pt=float(x1),
                        y1_pt=float(y1),
                        x2_pt=float(x2),
                        y2_pt=float(y2),
                        block=int(block),
                        line=int(line),
                        word_no=int(word_no),
                    )
                )

            for idx, word in enumerate(words, start=1):
                units.append(
                    PdfTextUnit(
                        id=f"p{page_number}_w{idx:04d}",
                        page=page_number,
                        kind="word",
                        text=word.text,
                        box=_word_box_px(word, scale=scale, width=width, height=height),
                        words=[word],
                    )
                )

            block_map: dict[int, list[PdfWord]] = {}
            line_map: dict[tuple[int, int], list[PdfWord]] = {}
            for word in words:
                block_map.setdefault(word.block, []).append(word)
                line_map.setdefault((word.block, word.line), []).append(word)
            for idx, group in enumerate(block_map.values(), start=1):
                group.sort(key=lambda item: (item.y1_pt, item.x1_pt))
                units.append(
                    PdfTextUnit(
                        id=f"p{page_number}_b{idx:03d}",
                        page=page_number,
                        kind="block",
                        text=" ".join(word.text for word in group),
                        box=_words_box_px(group, scale=scale, width=width, height=height),
                        words=list(group),
                    )
                )
            for idx, group in enumerate(line_map.values(), start=1):
                group.sort(key=lambda item: item.x1_pt)
                units.append(
                    PdfTextUnit(
                        id=f"p{page_number}_l{idx:03d}",
                        page=page_number,
                        kind="line",
                        text=" ".join(word.text for word in group),
                        box=_words_box_px(group, scale=scale, width=width, height=height),
                        words=list(group),
                    )
                )
            for idx, group in enumerate(_group_words_by_y(words), start=1):
                units.append(
                    PdfTextUnit(
                        id=f"p{page_number}_r{idx:03d}",
                        page=page_number,
                        kind="row",
                        text=" ".join(word.text for word in group),
                        box=_words_box_px(group, scale=scale, width=width, height=height),
                        words=list(group),
                    )
                )
    finally:
        doc.close()
    return units, {unit.id: unit for unit in units}


def _units_for_llm(units: list[PdfTextUnit], *, limit: int = 260) -> list[dict[str, Any]]:
    ranked = sorted(
        units,
        key=lambda unit: (
            {"row": 0, "line": 1, "block": 2, "word": 3}.get(unit.kind, 9),
            unit.page,
            unit.box["y1"],
            unit.box["x1"],
        ),
    )
    payload: list[dict[str, Any]] = []
    for unit in ranked:
        text = unit.text.strip()
        if not text:
            continue
        if unit.kind == "word" and len(_norm_text(text)) < 2:
            continue
        payload.append(
            {
                "id": unit.id,
                "page": unit.page,
                "kind": unit.kind,
                "text": text[:180],
                "box": unit.box,
            }
        )
        if len(payload) >= limit:
            break
    return payload


def _target_terms(route: TaskRouterResult, instruction: str) -> tuple[list[str], list[str], list[str]]:
    row_terms: list[str] = []
    column_terms: list[str] = []
    value_terms: list[str] = []
    has_explicit_column_key = any(
        bool(target.column_key) or target.role == "column_key"
        for target in route.plan.targets
    )
    for target in route.plan.targets:
        if target.row_key:
            row_terms.extend(_term_candidates(target.row_key))
        if target.column_key:
            column_terms.extend(_term_candidates(target.column_key))
        if target.sub_column_key:
            if has_explicit_column_key:
                value_terms.extend(_term_candidates(target.sub_column_key))
            else:
                column_terms.extend(_term_candidates(target.sub_column_key))
        if target.value_hint:
            value_terms.extend(_term_candidates(target.value_hint))
        if target.role == "row_key":
            row_terms.extend(_term_candidates(target.query))
        elif target.role == "column_key":
            column_terms.extend(_term_candidates(target.query))
        elif target.role == "value":
            value_terms.extend(_term_candidates(target.query))
        else:
            value_terms.extend(_term_candidates(target.query))

    if not row_terms or not column_terms:
        parts = [
            re.sub(r"(を)?(確認|検証|参照|チェック|した|する|しました|します).*$", "", part).strip()
            for part in re.split(r"の", unicodedata.normalize("NFKC", instruction))
        ]
        parts = [part for part in parts if len(_norm_text(part)) >= 2]
        if len(parts) >= 3 and not (row_terms and column_terms):
            column_terms.extend([parts[0], parts[-1]])
            row_terms.append(parts[1])
        elif len(parts) == 2:
            if not row_terms:
                row_terms.append(parts[0])
            if not column_terms:
                column_terms.append(parts[1])

    if not row_terms and not column_terms:
        terms = _term_candidates(instruction)
        value_terms.extend(terms)

    def dedupe(items: list[str]) -> list[str]:
        seen: set[str] = set()
        out: list[str] = []
        for item in items:
            key = _norm_text(item)
            if key and key not in seen:
                out.append(item)
                seen.add(key)
        return out

    return dedupe(row_terms), dedupe(column_terms), dedupe(value_terms)


def _find_units_containing(units: list[PdfTextUnit], terms: list[str], *, kinds: set[str] | None = None) -> list[PdfTextUnit]:
    normalized_terms = [_norm_text(term) for term in terms if len(_norm_text(term)) >= 2]
    if not normalized_terms:
        return []
    matches: list[PdfTextUnit] = []
    for unit in units:
        if kinds and unit.kind not in kinds:
            continue
        text = _norm_text(unit.text)
        if any(term in text for term in normalized_terms):
            matches.append(unit)
    return matches


def _matching_word_box(row: PdfTextUnit, terms: list[str], *, page_width: int, page_height: int, dpi: int) -> Optional[dict[str, int]]:
    normalized_terms = [_norm_text(term) for term in terms if len(_norm_text(term)) >= 2]
    if not normalized_terms:
        return None
    words = row.words
    scale = dpi / 72.0
    boxes: list[dict[str, int]] = []
    for start in range(len(words)):
        text = ""
        selected: list[PdfWord] = []
        for end in range(start, min(len(words), start + 8)):
            selected.append(words[end])
            text += words[end].text
            norm = _norm_text(text)
            if any(term in norm for term in normalized_terms):
                boxes.append(_words_box_px(selected, scale=scale, width=page_width, height=page_height, pad_px=4))
                break
    return _union_boxes(boxes)


def _subterm_span_from_header(header_unit: PdfTextUnit, column_terms: list[str]) -> Optional[tuple[float, float]]:
    normalized_terms = [_norm_text(term) for term in column_terms if len(_norm_text(term)) >= 2]
    if not normalized_terms:
        return None
    for word in header_unit.words:
        word_norm = _norm_text(word.text)
        if not word_norm:
            continue
        for term in normalized_terms:
            pos = word_norm.find(term)
            if pos < 0:
                continue
            width = word.x2_pt - word.x1_pt
            start = word.x1_pt + width * (pos / max(1, len(word_norm)))
            end = word.x1_pt + width * ((pos + len(term)) / max(1, len(word_norm)))
            pad = max(3.0, (end - start) * 0.25)
            return start - pad, end + pad
    return None


def _column_span_from_header(header_unit: PdfTextUnit, units: list[PdfTextUnit], column_terms: list[str]) -> tuple[float, float]:
    subterm_span = _subterm_span_from_header(header_unit, column_terms)
    if subterm_span is not None:
        return subterm_span
    rows = [unit for unit in units if unit.kind == "row" and unit.page == header_unit.page]
    header_row = min(
        rows,
        key=lambda row: abs((row.box["y1"] + row.box["y2"]) / 2 - (header_unit.box["y1"] + header_unit.box["y2"]) / 2),
        default=None,
    )
    if header_row is None or not header_row.words:
        return min(word.x1_pt for word in header_unit.words), max(word.x2_pt for word in header_unit.words)

    words = sorted(header_row.words, key=lambda word: word.cx_pt)
    centers = [word.cx_pt for word in words]
    matching_indices = [idx for idx, word in enumerate(words) if any(word is h_word for h_word in header_unit.words)]
    if not matching_indices:
        h_norm = _norm_text(header_unit.text)
        matching_indices = [idx for idx, word in enumerate(words) if _norm_text(word.text) and _norm_text(word.text) in h_norm]
    if not matching_indices:
        return min(word.x1_pt for word in header_unit.words), max(word.x2_pt for word in header_unit.words)

    left_idx = min(matching_indices)
    right_idx = max(matching_indices)
    left = words[left_idx].x1_pt
    right = words[right_idx].x2_pt
    if left_idx > 0:
        left = (centers[left_idx - 1] + centers[left_idx]) / 2.0
    if right_idx < len(words) - 1:
        right = (centers[right_idx] + centers[right_idx + 1]) / 2.0
    return left, right


def _is_average_instruction(instruction: str) -> bool:
    return any(term in instruction.casefold() for term in ["平均", "average", "avg"])


def _next_unlabeled_value_row(row_unit: PdfTextUnit, units: list[PdfTextUnit]) -> Optional[PdfTextUnit]:
    row_words = sorted(row_unit.words, key=lambda word: word.x1_pt)
    if not row_words:
        return None
    row_label_x1 = row_words[0].x1_pt
    row_cy = sum(word.cy_pt for word in row_words) / len(row_words)
    candidates = [
        unit
        for unit in units
        if unit.kind == "row"
        and unit.page == row_unit.page
        and unit.words
        and (sum(word.cy_pt for word in unit.words) / len(unit.words)) > row_cy
    ]
    candidates.sort(key=lambda unit: (sum(word.cy_pt for word in unit.words) / len(unit.words)) - row_cy)
    for candidate in candidates[:3]:
        cand_words = sorted(candidate.words, key=lambda word: word.x1_pt)
        cand_cy = sum(word.cy_pt for word in cand_words) / len(cand_words)
        if cand_cy - row_cy > max(28.0, row_unit.words[0].height_pt * 3.0):
            continue
        if cand_words[0].x1_pt <= row_label_x1 + 45.0:
            continue
        numeric_like = sum(1 for word in cand_words if re.search(r"\d", word.text))
        if numeric_like >= max(2, len(cand_words) // 2):
            return candidate
    return None


def _derive_row_column_box(
    *,
    row_unit: PdfTextUnit,
    column_unit: PdfTextUnit,
    units: list[PdfTextUnit],
    row_terms: list[str],
    column_terms: list[str],
    instruction: str,
    dpi: int,
    page_width: int,
    page_height: int,
) -> Optional[dict[str, int]]:
    scale = dpi / 72.0
    left_pt, right_pt = _column_span_from_header(column_unit, units, column_terms)
    value_row = row_unit
    if _is_average_instruction(instruction):
        value_row = _next_unlabeled_value_row(row_unit, units) or row_unit
    selected_words = [
        word
        for word in value_row.words
        if left_pt <= word.cx_pt <= right_pt
    ]
    boxes: list[dict[str, int]] = []
    if selected_words:
        boxes.append(_words_box_px(selected_words, scale=scale, width=page_width, height=page_height, pad_px=5))
    row_label_box = _matching_word_box(row_unit, row_terms, page_width=page_width, page_height=page_height, dpi=dpi)
    if row_label_box:
        boxes.append(row_label_box)
    merged = _union_boxes(boxes)
    return _clamp_box(merged, page_width, page_height) if merged else None


def _header_box_from_column_terms(
    column_unit: PdfTextUnit,
    column_terms: list[str],
    *,
    dpi: int,
    page_width: int,
    page_height: int,
) -> Optional[dict[str, int]]:
    scale = dpi / 72.0
    span = _subterm_span_from_header(column_unit, column_terms)
    if span is not None:
        x1_pt, x2_pt = span
        y1_pt = min(word.y1_pt for word in column_unit.words)
        y2_pt = max(word.y2_pt for word in column_unit.words)
        return _clamp_box(
            {
                "x1": int(math.floor(x1_pt * scale)) - 3,
                "y1": int(math.floor(y1_pt * scale)) - 3,
                "x2": int(math.ceil(x2_pt * scale)) + 3,
                "y2": int(math.ceil(y2_pt * scale)) + 3,
            },
            page_width,
            page_height,
        )
    return _matching_word_box(column_unit, column_terms, page_width=page_width, page_height=page_height, dpi=dpi)


def _derive_row_column_evidence_boxes(
    *,
    row_unit: PdfTextUnit,
    column_unit: PdfTextUnit,
    units: list[PdfTextUnit],
    row_terms: list[str],
    column_terms: list[str],
    instruction: str,
    dpi: int,
    page_width: int,
    page_height: int,
) -> list[dict[str, int]]:
    scale = dpi / 72.0
    left_pt, right_pt = _column_span_from_header(column_unit, units, column_terms)
    value_row = row_unit
    if _is_average_instruction(instruction):
        value_row = _next_unlabeled_value_row(row_unit, units) or row_unit
    selected_words = [
        word
        for word in value_row.words
        if left_pt <= word.cx_pt <= right_pt
    ]
    value_box = (
        _words_box_px(selected_words, scale=scale, width=page_width, height=page_height, pad_px=5)
        if selected_words
        else None
    )
    row_label_box = _matching_word_box(row_unit, row_terms, page_width=page_width, page_height=page_height, dpi=dpi)
    header_box = _header_box_from_column_terms(
        column_unit,
        column_terms,
        dpi=dpi,
        page_width=page_width,
        page_height=page_height,
    )
    boxes = [box for box in [row_label_box, header_box, value_box] if box]
    deduped: list[dict[str, int]] = []
    for box in boxes:
        if any(_box_iou(box, existing) > 0.75 for existing in deduped):
            continue
        deduped.append(box)
    return deduped


def _note_label_terms(instruction: str) -> list[str]:
    text = unicodedata.normalize("NFKC", instruction or "")
    candidates = ["最短試合", "最長試合", "最短", "最長"]
    terms: list[str] = []
    seen: set[str] = set()
    for candidate in candidates:
        if candidate in text:
            key = _norm_text(candidate)
            if key and key not in seen:
                terms.append(candidate)
                seen.add(key)
    return terms


def _looks_like_note_line_request(instruction: str) -> bool:
    text = unicodedata.normalize("NFKC", instruction or "").casefold()
    has_label = any(term in text for term in ["最短試合", "最長試合", "最短", "最長"])
    wants_value = any(term in text for term in ["時間", "球場", "会場", "開催地", "stadium", "venue"])
    return has_label and wants_value


def _row_center_pt(row: PdfTextUnit) -> float:
    if not row.words:
        return (row.box["y1"] + row.box["y2"]) / 2.0
    return sum(word.cy_pt for word in row.words) / len(row.words)


def _row_has_duration(row: PdfTextUnit) -> bool:
    return bool(re.search(r"\d+\s*時間\s*\d+\s*分|\d+\s*:\s*\d+", unicodedata.normalize("NFKC", row.text)))


def _row_has_venue(row: PdfTextUnit) -> bool:
    text = unicodedata.normalize("NFKC", row.text)
    return any(term in text for term in ["ドーム", "球場", "スタジアム", "PayPay", "モバイル", "ベルーナ"])


def _box_words_by_regex(
    row: PdfTextUnit,
    pattern: str,
    *,
    page_width: int,
    page_height: int,
    dpi: int,
) -> Optional[dict[str, int]]:
    scale = dpi / 72.0
    boxes: list[dict[str, int]] = []
    regex = re.compile(pattern)
    for word in row.words:
        text = unicodedata.normalize("NFKC", word.text)
        if regex.search(text):
            boxes.append(_word_box_px(word, scale=scale, width=page_width, height=page_height, pad_px=5))
    return _union_boxes(boxes)


def _box_words_containing_any(
    row: PdfTextUnit,
    terms: list[str],
    *,
    page_width: int,
    page_height: int,
    dpi: int,
) -> Optional[dict[str, int]]:
    scale = dpi / 72.0
    boxes: list[dict[str, int]] = []
    normalized_terms = [_norm_text(term) for term in terms if _norm_text(term)]
    for word in row.words:
        word_norm = _norm_text(word.text)
        if any(term in word_norm for term in normalized_terms):
            boxes.append(_word_box_px(word, scale=scale, width=page_width, height=page_height, pad_px=5))
    return _union_boxes(boxes)


def _next_note_value_row(label_row: PdfTextUnit, rows: list[PdfTextUnit]) -> Optional[PdfTextUnit]:
    label_y = _row_center_pt(label_row)
    candidates = [
        row
        for row in rows
        if row.page == label_row.page
        and row.id != label_row.id
        and row.words
        and _row_center_pt(row) > label_y
    ]
    candidates.sort(key=lambda row: _row_center_pt(row) - label_y)
    max_gap = max(36.0, max((word.height_pt for word in label_row.words), default=10.0) * 4.0)
    for row in candidates[:4]:
        if _row_center_pt(row) - label_y > max_gap:
            continue
        if _row_has_duration(row) or _row_has_venue(row):
            return row
    return None


def _derive_note_line_evidence_boxes(
    *,
    instruction: str,
    units: list[PdfTextUnit],
    page_sizes: dict[int, tuple[int, int]],
    dpi: int,
) -> list[tuple[int, dict[str, int], str]]:
    if not _looks_like_note_line_request(instruction):
        return []

    label_terms = _note_label_terms(instruction)
    if not label_terms:
        return []

    rows = [unit for unit in units if unit.kind == "row" and unit.words]
    label_rows = _find_units_containing(rows, label_terms, kinds={"row"})
    if not label_rows:
        return []

    wants_interleague = "交流戦" in unicodedata.normalize("NFKC", instruction or "")
    scored: list[tuple[float, PdfTextUnit, PdfTextUnit]] = []
    for label_row in label_rows:
        value_row = label_row if (_row_has_duration(label_row) and _row_has_venue(label_row)) else _next_note_value_row(label_row, rows)
        if value_row is None:
            continue
        score = 0.0
        label_text = unicodedata.normalize("NFKC", label_row.text)
        if "交流戦" in label_text and not wants_interleague:
            score += 500.0
        if re.search(r"\b20\d{2}\b", label_text):
            score += 120.0
        if value_row.id == label_row.id:
            score += 30.0
        if not _row_has_duration(value_row):
            score += 80.0
        if any(term in unicodedata.normalize("NFKC", instruction or "") for term in ["球場", "会場", "開催地"]) and not _row_has_venue(value_row):
            score += 80.0
        score += abs(_row_center_pt(value_row) - _row_center_pt(label_row))
        scored.append((score, label_row, value_row))

    if not scored:
        return []

    scored.sort(key=lambda item: item[0])
    _score, label_row, value_row = scored[0]
    width, height = page_sizes.get(label_row.page, (0, 0))
    if not width or not height:
        return []

    boxes: list[dict[str, int]] = []
    label_box = _box_words_containing_any(
        label_row,
        label_terms,
        page_width=width,
        page_height=height,
        dpi=dpi,
    ) or _matching_word_box(label_row, label_terms, page_width=width, page_height=height, dpi=dpi)
    if label_box:
        boxes.append(label_box)

    text = unicodedata.normalize("NFKC", instruction or "")
    if "時間" in text:
        time_box = _box_words_by_regex(
            value_row,
            r"\d+\s*時間\s*\d+\s*分|\d+\s*:\s*\d+",
            page_width=width,
            page_height=height,
            dpi=dpi,
        )
        if time_box:
            boxes.append(time_box)

    if any(term in text for term in ["球場", "会場", "開催地", "stadium", "venue"]):
        venue_box = _box_words_containing_any(
            value_row,
            ["ドーム", "球場", "スタジアム", "PayPay", "モバイル", "ベルーナ"],
            page_width=width,
            page_height=height,
            dpi=dpi,
        )
        if venue_box:
            boxes.append(venue_box)

    if len(boxes) <= 1:
        boxes.append(value_row.box)

    deduped: list[dict[str, int]] = []
    for box in boxes:
        clamped = _clamp_box(box, width, height)
        if any(_box_iou(clamped, existing) > 0.75 for existing in deduped):
            continue
        deduped.append(clamped)

    reason = f"PDF text note-line geometry: label={label_row.text[:80]} / value={value_row.text[:100]}"
    return [(label_row.page, box, reason) for box in deduped]


def _local_pdf_geometry_selections(
    *,
    route: TaskRouterResult,
    instruction: str,
    units: list[PdfTextUnit],
    page_sizes: dict[int, tuple[int, int]],
    dpi: int,
) -> list[tuple[int, dict[str, int], str]]:
    row_terms, column_terms, value_terms = _target_terms(route, instruction)
    selections: list[tuple[int, dict[str, int], str]] = []

    note_line_selections = _derive_note_line_evidence_boxes(
        instruction=instruction,
        units=units,
        page_sizes=page_sizes,
        dpi=dpi,
    )
    if note_line_selections:
        return note_line_selections

    rows = _find_units_containing(units, row_terms, kinds={"row"})
    columns = _find_units_containing(units, column_terms, kinds={"word", "line", "row"})
    if rows and columns:
        pair_candidates: list[tuple[float, PdfTextUnit, PdfTextUnit]] = []
        for row in rows:
            width, height = page_sizes.get(row.page, (0, 0))
            for column in [unit for unit in columns if unit.page == row.page]:
                if row.box["y1"] <= column.box["y2"]:
                    continue
                vertical_gap = row.box["y1"] - column.box["y2"]
                if height and vertical_gap > height * 0.35:
                    continue
                kind_penalty = {"word": 0.0, "line": 20.0, "row": 45.0, "block": 60.0}.get(column.kind, 50.0)
                text_penalty = max(0, len(_norm_text(column.text)) - 18) * 1.5
                pair_candidates.append((vertical_gap + kind_penalty + text_penalty, row, column))
        pair_candidates.sort(key=lambda item: item[0])
        for _score, row, column in pair_candidates[:3]:
            width, height = page_sizes.get(row.page, (0, 0))
            evidence_boxes = _derive_row_column_evidence_boxes(
                row_unit=row,
                column_unit=column,
                units=units,
                row_terms=row_terms,
                column_terms=column_terms,
                instruction=instruction,
                dpi=dpi,
                page_width=width,
                page_height=height,
            )
            if evidence_boxes:
                reason = f"PDF text geometry: row={row.text[:80]} / column={column.text[:80]}"
                for box in evidence_boxes:
                    selections.append((row.page, box, reason))
                break

    if selections:
        return selections

    search_terms = value_terms or row_terms or _term_candidates(instruction)
    direct = _find_units_containing(units, search_terms, kinds={"row", "line", "word"})
    for unit in direct[:3]:
        selections.append((unit.page, unit.box, f"PDF text geometry: candidate={unit.id} text={unit.text[:120]}"))
    return selections


def _select_pdf_geometry_with_llm(
    *,
    llm: Any,
    instruction: str,
    route: TaskRouterResult,
    candidates: list[dict[str, Any]],
) -> PdfGeometrySelectionOutput:
    from langchain_core.messages import HumanMessage

    route_json = json.dumps(route.plan.model_dump(mode="json"), ensure_ascii=False, indent=2)
    candidates_json = json.dumps(candidates, ensure_ascii=False, indent=2)
    prompt = f"""
You are selecting evidence from PDF text geometry candidates.

Important:
- Do not return pixel coordinates.
- Select only candidate IDs that are present in the candidate list.
- The executor will compute final boxes from the selected PDF text geometry.
- For table lookup, prefer evidence_unit="row_column_intersection" and provide row_candidate_ids and column_candidate_ids.
- If the exact value cell is already a candidate, put it in value_candidate_ids.
- Use the smallest sufficient evidence. Avoid selecting whole-page or unrelated rows.

TaskRouter plan:
{route_json}

User instruction:
{instruction}

Candidates:
{candidates_json}
""".strip()
    msg = HumanMessage(content=[{"type": "text", "text": prompt}])
    out = _invoke_structured_output(llm, PdfGeometrySelectionOutput, [msg])
    if isinstance(out, PdfGeometrySelectionOutput):
        return out
    if isinstance(out, BaseModel):
        return PdfGeometrySelectionOutput.model_validate(out.model_dump())
    if isinstance(out, dict):
        return PdfGeometrySelectionOutput.model_validate(out)
    return PdfGeometrySelectionOutput.model_validate(json.loads(str(out)))


def _boxes_from_llm_pdf_selection(
    *,
    selection: PdfGeometrySelection,
    unit_index: dict[str, PdfTextUnit],
    units: list[PdfTextUnit],
    row_terms: list[str],
    page_sizes: dict[int, tuple[int, int]],
    dpi: int,
) -> list[tuple[int, dict[str, int], str]]:
    out: list[tuple[int, dict[str, int], str]] = []
    row_units = [unit_index[item] for item in selection.row_candidate_ids if item in unit_index]
    column_units = [unit_index[item] for item in selection.column_candidate_ids if item in unit_index]
    value_units = [unit_index[item] for item in selection.value_candidate_ids if item in unit_index]
    context_units = [unit_index[item] for item in selection.context_candidate_ids if item in unit_index]

    if row_units and column_units:
        for row in row_units[:2]:
            for column in [unit for unit in column_units if unit.page == row.page][:2]:
                width, height = page_sizes.get(row.page, (0, 0))
                box = _derive_row_column_box(
                    row_unit=row,
                    column_unit=column,
                    units=units,
                    row_terms=row_terms,
                    column_terms=[],
                    instruction="",
                    dpi=dpi,
                    page_width=width,
                    page_height=height,
                )
                if box:
                    out.append((row.page, box, selection.reason or "PDF text row/column intersection."))

    for unit in value_units or context_units:
        out.append((unit.page, unit.box, selection.reason or f"PDF text candidate {unit.id}."))

    if not out:
        selected = row_units + column_units + context_units
        by_page: dict[int, list[dict[str, int]]] = {}
        for unit in selected:
            by_page.setdefault(unit.page, []).append(unit.box)
        for page, boxes in by_page.items():
            merged = _union_boxes(boxes)
            width, height = page_sizes.get(page, (0, 0))
            clamped = _clamp_box(merged, width, height) if merged else None
            if clamped:
                out.append((page, clamped, selection.reason or "PDF text candidates."))
    return out


def annotate_pdf_with_text_geometry(
    *,
    llm: Any | None,
    pdf_path: Path,
    instruction: str,
    route: TaskRouterResult,
    output_dir: Path,
    dpi: int = 240,
    stroke_width: int = 6,
    padding_px: int = 6,
) -> tuple[AnnotationResult, dict[str, Any]]:
    pdf_path = Path(pdf_path)
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    render_dir = output_dir / "pdf_text_pages"
    rendered_pages = render_pdf_to_png_pages(pdf_path, output_dir=render_dir, dpi=dpi)

    target_pages = route.plan.route.target_pages or []
    if not target_pages:
        for profile in route.input_profiles:
            if profile.file_type == "pdf" and profile.text_layer_pages:
                target_pages = [profile.text_layer_pages[0]]
                break
    if not target_pages:
        target_pages = [1]

    units, unit_index = _extract_pdf_text_units(pdf_path, dpi=dpi, page_numbers=target_pages)
    page_sizes: dict[int, tuple[int, int]] = {}
    for page_number in target_pages:
        if 1 <= page_number <= len(rendered_pages):
            from PIL import Image

            with Image.open(rendered_pages[page_number - 1]) as im:
                page_sizes[page_number] = im.size

    candidates = _units_for_llm(units)
    candidates_path = output_dir / "pdf_text_candidates.json"
    candidates_path.write_text(json.dumps(candidates, ensure_ascii=False, indent=2), encoding="utf-8")

    row_terms, _column_terms, _value_terms = _target_terms(route, instruction)
    selected_boxes = _local_pdf_geometry_selections(
        route=route,
        instruction=instruction,
        units=units,
        page_sizes=page_sizes,
        dpi=dpi,
    )
    selection_payload: dict[str, Any] = {
        "strategy": "local_pdf_text_geometry",
        "selections": [],
        "warnings": [],
    }
    if selected_boxes:
        selection_payload["selections"] = [
            {
                "page": page,
                "box": box,
                "reason": reason,
            }
            for page, box, reason in selected_boxes
        ]

    if not selected_boxes and llm is not None and candidates:
        llm_selection = _select_pdf_geometry_with_llm(
            llm=llm,
            instruction=instruction,
            route=route,
            candidates=candidates,
        )
        selection_payload = llm_selection.model_dump(mode="json")
        for selection in llm_selection.selections:
            for page, box, reason in _boxes_from_llm_pdf_selection(
                selection=selection,
                unit_index=unit_index,
                units=units,
                row_terms=row_terms,
                page_sizes=page_sizes,
                dpi=dpi,
            ):
                selected_boxes.append((page, box, reason))

    selections_path = output_dir / "pdf_text_selections.json"
    selections_path.write_text(json.dumps(selection_payload, ensure_ascii=False, indent=2), encoding="utf-8")

    by_page: dict[int, list[tuple[dict[str, int], str]]] = {}
    for page, box, reason in selected_boxes:
        by_page.setdefault(page, []).append((box, reason))

    output_page = sorted(by_page.keys())[0] if by_page else target_pages[0]
    base_image = rendered_pages[output_page - 1] if 1 <= output_page <= len(rendered_pages) else rendered_pages[0]
    page_boxes = by_page.get(output_page, [])
    boxes = [item[0] for item in page_boxes]
    annotations = [
        AnnotationInfo(
            phrase=instruction,
            reason=reason,
            box=BoundingBox(**box),
        )
        for box, reason in page_boxes
    ]
    if boxes:
        final_path = output_dir / f"{pdf_path.stem}__p{output_page:03d}__pdf_text_boxed.png"
        final_im = _draw_red_boxes_on_image(
            base_image,
            boxes,
            stroke_width=stroke_width,
            padding_px=padding_px,
        )
        _save_image_as_png(final_im, final_path)
    else:
        final_path = base_image

    width, height = page_sizes.get(output_page, (0, 0))
    metadata = {
        "executor": "pdf_text_geometry",
        "target_pages": target_pages,
        "output_page": output_page,
        "candidate_count": len(candidates),
        "candidates_path": str(candidates_path),
        "selections_path": str(selections_path),
        "rendered_page_path": str(base_image),
        "boxes": boxes,
    }
    return (
        AnnotationResult(
            image_path=final_path,
            original_image_path=base_image,
            annotations=annotations,
            image_width=width,
            image_height=height,
        ),
        metadata,
    )


def create_csv_capture_workbook(
    *,
    llm: Any,
    csv_path: Path,
    instruction: str,
    output_dir: Path,
) -> Path:
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"{Path(csv_path).stem}__csv_capture.xlsx"
    return capture_insert_csv_sheet(
        str(output_path),
        str(csv_path),
        instruction,
        output_excel_path=str(output_path),
        csv_interpretation_llm=llm,
    )
