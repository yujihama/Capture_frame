from __future__ import annotations

import argparse
import json
import math
import sys
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Literal

from langchain_core.messages import HumanMessage
from PIL import Image, ImageDraw, ImageFont
from pydantic import BaseModel, Field

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.append(str(ROOT))

from src.capture_poc import _encode_image_as_data_url  # noqa: E402
from src.llm_trace import make_structured_runnable  # noqa: E402
from src.utils import build_llm  # noqa: E402


Box = dict[str, int]


@dataclass(frozen=True)
class Target:
    target_id: str
    label: str
    center: tuple[int, int]
    radius: int
    color: tuple[int, int, int]

    @property
    def box(self) -> Box:
        x, y = self.center
        return {
            "x1": x - self.radius,
            "y1": y - self.radius,
            "x2": x + self.radius,
            "y2": y + self.radius,
        }


class PredictedPoint(BaseModel):
    target_id: str = Field(..., description="Exact target id, for example T1.")
    x: int = Field(..., description="Predicted center x coordinate in original image pixels.")
    y: int = Field(..., description="Predicted center y coordinate in original image pixels.")
    x1: int = Field(..., description="Predicted left edge of the visible target marker.")
    y1: int = Field(..., description="Predicted top edge of the visible target marker.")
    x2: int = Field(..., description="Predicted right edge of the visible target marker.")
    y2: int = Field(..., description="Predicted bottom edge of the visible target marker.")
    confidence: Literal["high", "medium", "low"] = "medium"
    reason: str = ""


class CoordinateEvalResponse(BaseModel):
    image_width: int
    image_height: int
    points: list[PredictedPoint]
    warnings: list[str] = Field(default_factory=list)


def _font(size: int, bold: bool = False) -> ImageFont.ImageFont:
    candidates = [
        "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/meiryob.ttc" if bold else "C:/Windows/Fonts/meiryo.ttc",
        "C:/Windows/Fonts/msgothic.ttc",
    ]
    for candidate in candidates:
        if Path(candidate).exists():
            return ImageFont.truetype(candidate, size=size)
    return ImageFont.load_default()


def _targets() -> list[Target]:
    return [
        Target("T1", "red upper left", (127, 92), 22, (220, 55, 55)),
        Target("T2", "blue top bar", (384, 141), 20, (45, 105, 220)),
        Target("T3", "green left panel", (78, 428), 18, (40, 170, 88)),
        Target("T4", "orange center card", (542, 356), 24, (236, 146, 35)),
        Target("T5", "purple lower chart", (810, 609), 21, (132, 82, 190)),
        Target("T6", "cyan right rail", (947, 236), 19, (30, 175, 190)),
        Target("T7", "yellow footer", (235, 692), 20, (210, 180, 45)),
        Target("T8", "pink action", (710, 102), 18, (220, 80, 150)),
    ]


def _draw_ui_background(draw: ImageDraw.ImageDraw) -> None:
    draw.rectangle((0, 0, 1023, 767), fill=(246, 248, 251))
    draw.rectangle((0, 0, 1023, 58), fill=(32, 42, 55))
    draw.rectangle((28, 86, 290, 714), fill=(255, 255, 255), outline=(202, 209, 219), width=2)
    draw.rectangle((320, 86, 742, 278), fill=(255, 255, 255), outline=(202, 209, 219), width=2)
    draw.rectangle((320, 312, 742, 714), fill=(255, 255, 255), outline=(202, 209, 219), width=2)
    draw.rectangle((774, 86, 984, 714), fill=(255, 255, 255), outline=(202, 209, 219), width=2)
    draw.rectangle((348, 128, 704, 230), fill=(234, 241, 250), outline=(185, 197, 212), width=2)
    for i in range(5):
        y = 365 + i * 54
        draw.rectangle((352, y, 708, y + 28), fill=(239, 242, 247), outline=(215, 221, 229))
    for i in range(4):
        x = 368 + i * 74
        draw.rectangle((x, 575 - i * 30, x + 46, 662), fill=(225, 233, 242), outline=(196, 206, 219))


def _draw_grid(draw: ImageDraw.ImageDraw, width: int, height: int) -> None:
    grid_font = _font(14)
    for x in range(0, width, 50):
        major = x % 100 == 0
        fill = (175, 190, 205) if major else (215, 224, 233)
        draw.line((x, 0, x, height), fill=fill, width=2 if major else 1)
        if major and x > 0:
            draw.text((x + 3, 3), str(x), fill=(75, 83, 96), font=grid_font)
            draw.text((x + 3, height - 20), str(x), fill=(75, 83, 96), font=grid_font)
    for y in range(0, height, 50):
        major = y % 100 == 0
        fill = (175, 190, 205) if major else (215, 224, 233)
        draw.line((0, y, width, y), fill=fill, width=2 if major else 1)
        if major and y > 0:
            draw.text((3, y + 3), str(y), fill=(75, 83, 96), font=grid_font)
            draw.text((width - 38, y + 3), str(y), fill=(75, 83, 96), font=grid_font)


def _draw_targets(draw: ImageDraw.ImageDraw, targets: list[Target]) -> None:
    label_font = _font(18, bold=True)
    for target in targets:
        x, y = target.center
        r = target.radius
        draw.ellipse((x - r, y - r, x + r, y + r), fill=target.color, outline=(15, 25, 35), width=3)
        draw.line((x - r - 8, y, x + r + 8, y), fill=(15, 25, 35), width=2)
        draw.line((x, y - r - 8, x, y + r + 8), fill=(15, 25, 35), width=2)
        label = target.target_id
        bbox = draw.textbbox((0, 0), label, font=label_font)
        tw = bbox[2] - bbox[0]
        th = bbox[3] - bbox[1]
        draw.rectangle((x - tw // 2 - 5, y + r + 7, x + tw // 2 + 5, y + r + th + 11), fill=(255, 255, 255), outline=(80, 90, 100))
        draw.text((x - tw // 2, y + r + 8), label, fill=(25, 32, 40), font=label_font)


def create_case_image(path: Path, *, variant: str) -> tuple[Path, list[Target]]:
    width, height = 1024, 768
    image = Image.new("RGB", (width, height), (246, 248, 251))
    draw = ImageDraw.Draw(image)
    _draw_ui_background(draw)
    if variant == "ruler":
        _draw_grid(draw, width, height)
    targets = _targets()
    _draw_targets(draw, targets)
    path.parent.mkdir(parents=True, exist_ok=True)
    image.save(path)
    return path, targets


def _clamp_box(box: Box, width: int, height: int) -> Box:
    x1 = max(0, min(width - 1, int(box["x1"])))
    y1 = max(0, min(height - 1, int(box["y1"])))
    x2 = max(x1 + 1, min(width, int(box["x2"])))
    y2 = max(y1 + 1, min(height, int(box["y2"])))
    return {"x1": x1, "y1": y1, "x2": x2, "y2": y2}


def _area(box: Box) -> int:
    return max(0, box["x2"] - box["x1"]) * max(0, box["y2"] - box["y1"])


def _iou(a: Box, b: Box) -> float:
    x1 = max(a["x1"], b["x1"])
    y1 = max(a["y1"], b["y1"])
    x2 = min(a["x2"], b["x2"])
    y2 = min(a["y2"], b["y2"])
    inter = max(0, x2 - x1) * max(0, y2 - y1)
    union = _area(a) + _area(b) - inter
    return inter / union if union else 0.0


def _center(box: Box) -> tuple[float, float]:
    return ((box["x1"] + box["x2"]) / 2.0, (box["y1"] + box["y2"]) / 2.0)


def _metric_rows(targets: list[Target], response: CoordinateEvalResponse) -> list[dict[str, Any]]:
    predicted_by_id = {item.target_id.strip().upper(): item for item in response.points}
    rows: list[dict[str, Any]] = []
    for target in targets:
        pred = predicted_by_id.get(target.target_id)
        expected_box = target.box
        if pred is None:
            rows.append(
                {
                    "target_id": target.target_id,
                    "label": target.label,
                    "expected_center": {"x": target.center[0], "y": target.center[1]},
                    "expected_box": expected_box,
                    "found": False,
                    "point_error_px": None,
                    "box_center_error_px": None,
                    "edge_abs_error_px": None,
                    "iou": 0.0,
                    "pass_10px": False,
                    "pass_20px": False,
                }
            )
            continue
        predicted_box = _clamp_box(pred.model_dump(include={"x1", "y1", "x2", "y2"}), 1024, 768)
        pcx, pcy = _center(predicted_box)
        point_error = math.hypot(pred.x - target.center[0], pred.y - target.center[1])
        box_center_error = math.hypot(pcx - target.center[0], pcy - target.center[1])
        edge_errors = {
            edge: abs(predicted_box[edge] - expected_box[edge])
            for edge in ("x1", "y1", "x2", "y2")
        }
        rows.append(
            {
                "target_id": target.target_id,
                "label": target.label,
                "expected_center": {"x": target.center[0], "y": target.center[1]},
                "predicted_center": {"x": pred.x, "y": pred.y},
                "expected_box": expected_box,
                "predicted_box": predicted_box,
                "found": True,
                "confidence": pred.confidence,
                "reason": pred.reason,
                "point_error_px": round(point_error, 2),
                "box_center_error_px": round(box_center_error, 2),
                "edge_abs_error_px": edge_errors,
                "max_edge_abs_error_px": max(edge_errors.values()),
                "iou": round(_iou(expected_box, predicted_box), 3),
                "pass_10px": point_error <= 10.0,
                "pass_20px": point_error <= 20.0,
            }
        )
    return rows


def _aggregate(rows: list[dict[str, Any]]) -> dict[str, Any]:
    found = [row for row in rows if row["found"]]
    errors = [float(row["point_error_px"]) for row in found if row["point_error_px"] is not None]
    ious = [float(row["iou"]) for row in found]
    return {
        "target_count": len(rows),
        "found_count": len(found),
        "pass_10px_count": sum(1 for row in rows if row["pass_10px"]),
        "pass_20px_count": sum(1 for row in rows if row["pass_20px"]),
        "mean_point_error_px": round(sum(errors) / len(errors), 2) if errors else None,
        "median_point_error_px": round(sorted(errors)[len(errors) // 2], 2) if errors else None,
        "max_point_error_px": round(max(errors), 2) if errors else None,
        "mean_iou": round(sum(ious) / len(ious), 3) if ious else 0.0,
    }


def _draw_overlay(image_path: Path, targets: list[Target], rows: list[dict[str, Any]], output_path: Path) -> None:
    image = Image.open(image_path).convert("RGB")
    draw = ImageDraw.Draw(image)
    font = _font(16, bold=True)
    row_by_id = {row["target_id"]: row for row in rows}
    for target in targets:
        expected = target.box
        draw.rectangle((expected["x1"], expected["y1"], expected["x2"], expected["y2"]), outline=(0, 155, 60), width=4)
        row = row_by_id[target.target_id]
        if row.get("predicted_box"):
            pred = row["predicted_box"]
            draw.rectangle((pred["x1"], pred["y1"], pred["x2"], pred["y2"]), outline=(230, 0, 0), width=4)
            px = int(row["predicted_center"]["x"])
            py = int(row["predicted_center"]["y"])
            draw.line((px - 8, py, px + 8, py), fill=(230, 0, 0), width=3)
            draw.line((px, py - 8, px, py + 8), fill=(230, 0, 0), width=3)
        draw.text((expected["x1"], max(0, expected["y1"] - 22)), f"{target.target_id} err={row['point_error_px']}", fill=(0, 120, 55), font=font)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    image.save(output_path)


def run_eval(*, output_dir: Path, model: str, detail: str, variants: list[str]) -> dict[str, Any]:
    llm = build_llm(model)
    structured = make_structured_runnable(llm, CoordinateEvalResponse)
    output_dir.mkdir(parents=True, exist_ok=True)

    run_results: list[dict[str, Any]] = []
    for variant in variants:
        case_dir = output_dir / variant
        image_path, targets = create_case_image(case_dir / f"coordinate_case_{variant}.png", variant=variant)
        expected_path = case_dir / "expected.json"
        expected_path.write_text(
            json.dumps(
                [
                    {
                        "target_id": target.target_id,
                        "label": target.label,
                        "center": {"x": target.center[0], "y": target.center[1]},
                        "box": target.box,
                    }
                    for target in targets
                ],
                ensure_ascii=False,
                indent=2,
            ),
            encoding="utf-8",
        )

        target_list = "\n".join(f"- {target.target_id}: {target.label}" for target in targets)
        prompt = f"""
You are evaluating pixel-coordinate localization for a computer-use style screenshot.

Return the center point and tight marker bounding box for every listed target.

Targets:
{target_list}

Rules:
- The image is 1024 x 768 pixels.
- Coordinates must be in the original image coordinate system, origin at the top-left.
- Return x,y as the center of the colored circular marker, not the label text below it.
- Return x1,y1,x2,y2 around the colored circular marker itself. Exclude the label tag below it.
- Do not infer coordinates from this text; inspect the image.
- Use integer pixel coordinates only.
""".strip()
        message = HumanMessage(
            content=[
                {"type": "text", "text": prompt},
                {"type": "image_url", "image_url": {"url": _encode_image_as_data_url(image_path), "detail": detail}},
            ]
        )
        start = time.perf_counter()
        raw_response = structured.invoke([message])
        elapsed_ms = int(round((time.perf_counter() - start) * 1000))
        response = (
            raw_response
            if isinstance(raw_response, CoordinateEvalResponse)
            else CoordinateEvalResponse.model_validate(raw_response)
        )
        prediction_path = case_dir / "prediction.json"
        prediction_path.write_text(json.dumps(response.model_dump(mode="json"), ensure_ascii=False, indent=2), encoding="utf-8")

        rows = _metric_rows(targets, response)
        metrics = _aggregate(rows)
        overlay_path = case_dir / "expected_green_predicted_red.png"
        _draw_overlay(image_path, targets, rows, overlay_path)

        result = {
            "variant": variant,
            "model": model,
            "detail": detail,
            "elapsed_ms": elapsed_ms,
            "image_path": str(image_path),
            "expected_json": str(expected_path),
            "prediction_json": str(prediction_path),
            "overlay_path": str(overlay_path),
            "metrics": metrics,
            "targets": rows,
            "warnings": response.warnings,
        }
        (case_dir / "metrics.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
        run_results.append(result)
        print(
            f"{variant}: found {metrics['found_count']}/{metrics['target_count']}, "
            f"<=10px {metrics['pass_10px_count']}/{metrics['target_count']}, "
            f"mean_error {metrics['mean_point_error_px']} px, max_error {metrics['max_point_error_px']} px"
        )

    summary = {
        "model": model,
        "detail": detail,
        "output_dir": str(output_dir),
        "variants": run_results,
    }
    (output_dir / "summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    return summary


def main() -> None:
    parser = argparse.ArgumentParser(description="Evaluate GPT-5.4 image coordinate precision on controlled targets.")
    parser.add_argument("--output-dir", type=Path, default=Path("data/output/gpt54_coordinate_precision"))
    parser.add_argument("--model", default="gpt-5.4")
    parser.add_argument("--detail", default="original")
    parser.add_argument("--variants", default="plain,ruler", help="Comma-separated variants: plain,ruler")
    args = parser.parse_args()

    variants = [item.strip() for item in args.variants.split(",") if item.strip()]
    invalid = sorted(set(variants) - {"plain", "ruler"})
    if invalid:
        raise ValueError(f"Unknown variants: {', '.join(invalid)}")
    summary = run_eval(output_dir=args.output_dir, model=args.model, detail=args.detail, variants=variants)
    print(f"SUMMARY {args.output_dir / 'summary.json'}")
    print(json.dumps({r["variant"]: r["metrics"] for r in summary["variants"]}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
