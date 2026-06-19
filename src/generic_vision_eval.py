from __future__ import annotations

import argparse
import json
import random
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw, ImageFilter, ImageFont

if __package__ in {None, ""}:
    import sys

    sys.path.append(str(Path(__file__).resolve().parents[1]))

from src.capture_poc import (  # noqa: E402
    _clamp_box,
    _save_image_as_png,
    annotate_image_with_llm_red_boxes,
)
from src.utils import build_llm  # noqa: E402


Box = dict[str, int]


@dataclass
class TargetSpec:
    text: str
    expected: list[Box]
    kind: str


@dataclass
class EvalCase:
    case_id: str
    image_path: Path
    targets: list[TargetSpec]
    notes: str


def _font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    candidates = [
        "C:/Windows/Fonts/meiryob.ttc" if bold else "C:/Windows/Fonts/meiryo.ttc",
        "C:/Windows/Fonts/msgothic.ttc",
        "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf",
    ]
    for path in candidates:
        if Path(path).exists():
            return ImageFont.truetype(path, size=size)
    return ImageFont.load_default()


def _text_bbox(draw: ImageDraw.ImageDraw, xy: tuple[int, int], text: str, font: ImageFont.ImageFont) -> Box:
    x1, y1, x2, y2 = draw.textbbox(xy, text, font=font)
    return {"x1": int(x1), "y1": int(y1), "x2": int(x2), "y2": int(y2)}


def _union(boxes: list[Box]) -> Box:
    return {
        "x1": min(b["x1"] for b in boxes),
        "y1": min(b["y1"] for b in boxes),
        "x2": max(b["x2"] for b in boxes),
        "y2": max(b["y2"] for b in boxes),
    }


def _pad(box: Box, pad: int, width: int, height: int) -> Box:
    return {
        "x1": max(0, box["x1"] - pad),
        "y1": max(0, box["y1"] - pad),
        "x2": min(width - 1, box["x2"] + pad),
        "y2": min(height - 1, box["y2"] + pad),
    }


def _area(box: Box) -> int:
    return max(0, box["x2"] - box["x1"]) * max(0, box["y2"] - box["y1"])


def _intersect(a: Box, b: Box) -> int:
    x1 = max(a["x1"], b["x1"])
    y1 = max(a["y1"], b["y1"])
    x2 = min(a["x2"], b["x2"])
    y2 = min(a["y2"], b["y2"])
    return max(0, x2 - x1) * max(0, y2 - y1)


def _iou(a: Box, b: Box) -> float:
    inter = _intersect(a, b)
    union = _area(a) + _area(b) - inter
    return inter / union if union else 0.0


def _sanitize(name: str) -> str:
    return "".join(c if c.isalnum() else "_" for c in name).strip("_").lower()


def _rotate_boxes_with_mask(image: Image.Image, boxes: list[Box], angle: float) -> tuple[Image.Image, list[Box]]:
    rotated_image = image.rotate(angle, expand=True, fillcolor=(245, 245, 241))
    rotated_boxes: list[Box] = []
    for box in boxes:
        mask = Image.new("L", image.size, 0)
        draw = ImageDraw.Draw(mask)
        draw.rectangle((box["x1"], box["y1"], box["x2"], box["y2"]), fill=255)
        rotated_mask = mask.rotate(angle, expand=True, fillcolor=0)
        bbox = rotated_mask.getbbox()
        if bbox:
            x1, y1, x2, y2 = bbox
            rotated_boxes.append({"x1": x1, "y1": y1, "x2": x2, "y2": y2})
        else:
            rotated_boxes.append(box)
    return rotated_image, rotated_boxes


def _add_scan_noise(image: Image.Image, seed: int = 1) -> Image.Image:
    rng = random.Random(seed)
    image = image.convert("RGB")
    px = image.load()
    width, height = image.size
    for _ in range(width * height // 110):
        x = rng.randrange(width)
        y = rng.randrange(height)
        delta = rng.choice([-18, -12, 10, 16])
        r, g, b = px[x, y]
        px[x, y] = (
            max(0, min(255, r + delta)),
            max(0, min(255, g + delta)),
            max(0, min(255, b + delta)),
        )
    return image.filter(ImageFilter.GaussianBlur(radius=0.25))


def _save_case_image(image: Image.Image, path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    image.convert("RGB").save(path, format="PNG")
    return path


def make_skewed_application_case(root: Path) -> EvalCase:
    w, h = 1200, 1600
    image = Image.new("RGB", (w, h), (255, 255, 252))
    draw = ImageDraw.Draw(image)
    title_font = _font(48, bold=True)
    label_font = _font(26, bold=True)
    text_font = _font(26)
    small_font = _font(22)
    jp_title = "\u7533\u8acb\u66f8"
    applicant = "\u7533\u8acb\u8005\u6c0f\u540d"
    address = "\u7533\u8acb\u8005\u4f4f\u6240"
    approval = "\u627f\u8a8d\u6e08"
    draw.text((70, 60), jp_title, fill=(20, 20, 20), font=title_font)
    draw.text((70, 160), "\u53d7\u4ed8\u756a\u53f7: APP-2026-0421", fill=(20, 20, 20), font=label_font)
    draw.text((70, 245), f"{applicant}: \u5c71\u7530 \u592a\u90ce", fill=(20, 20, 20), font=text_font)
    draw.text((70, 315), f"{address}: \u6771\u4eac\u90fd\u6e0b\u8c37\u533a\u795e\u53571-2-3", fill=(20, 20, 20), font=text_font)
    draw.rectangle((70, 420, 1130, 720), outline=(50, 50, 50), width=2)
    draw.text((95, 445), "\u7533\u8acb\u5185\u5bb9", fill=(20, 20, 20), font=label_font)
    draw.text((95, 505), "\u793e\u5185\u8a2d\u5099\u306e\u5229\u7528\u7533\u8acb\u3002\u5229\u7528\u671f\u9593: 2026/06/01 - 2026/06/30", fill=(20, 20, 20), font=small_font)
    draw.rectangle((70, 800, 1130, 1030), outline=(50, 50, 50), width=2)
    draw.text((95, 825), "\u5be9\u67fb\u6b04", fill=(20, 20, 20), font=label_font)
    draw.text((95, 885), "\u5224\u5b9a: \u53ef", fill=(20, 20, 20), font=text_font)
    draw.text((95, 945), f"{approval}: 2026/05/29  \u62c5\u5f53: Sato", fill=(20, 20, 20), font=text_font)
    draw.line((70, 1130, 1130, 1130), fill=(80, 80, 80), width=2)

    expected = {
        "reception": _pad(_text_bbox(draw, (70, 160), "\u53d7\u4ed8\u756a\u53f7: APP-2026-0421", label_font), 8, w, h),
        "address": _pad(_text_bbox(draw, (70, 315), f"{address}: \u6771\u4eac\u90fd\u6e0b\u8c37\u533a\u795e\u53571-2-3", text_font), 10, w, h),
        "approval_evidence": {"x1": 80, "y1": 820, "x2": 760, "y2": 990},
    }
    rotated, boxes = _rotate_boxes_with_mask(
        _add_scan_noise(image, seed=3),
        [expected["reception"], expected["address"], expected["approval_evidence"]],
        angle=-6.5,
    )
    out = _save_case_image(rotated, root / "skewed_application.png")
    return EvalCase(
        case_id="skewed_application",
        image_path=out,
        notes="Skewed scanned Japanese application form.",
        targets=[
            TargetSpec("\u53d7\u4ed8\u756a\u53f7", [boxes[0]], "literal_label"),
            TargetSpec("\u7533\u8acb\u8005\u306e\u4f4f\u6240", [boxes[1]], "semantic_field"),
            TargetSpec("\u627f\u8a8d\u306e\u6839\u62e0", [boxes[2]], "evidence"),
        ],
    )


def make_complex_table_case(root: Path) -> EvalCase:
    w, h = 1350, 1000
    image = Image.new("RGB", (w, h), (252, 253, 255))
    draw = ImageDraw.Draw(image)
    title_font = _font(38, bold=True)
    head_font = _font(24, bold=True)
    text_font = _font(22)
    draw.text((55, 35), "Quarterly Sales Review", fill=(20, 20, 20), font=title_font)
    draw.text((55, 90), "Region: West / Period: Q2 2026", fill=(55, 55, 55), font=text_font)

    x0, y0 = 55, 155
    cols = [0, 270, 450, 630, 810, 990, 1210]
    rows = [0, 55, 110, 165, 220, 275, 330, 385]
    for x in cols:
        draw.line((x0 + x, y0, x0 + x, y0 + rows[-1]), fill=(80, 80, 80), width=2)
    for y in rows:
        draw.line((x0, y0 + y, x0 + cols[-1], y0 + y), fill=(80, 80, 80), width=2)
    draw.rectangle((x0, y0, x0 + cols[-1], y0 + 55), fill=(232, 238, 248), outline=(80, 80, 80), width=2)

    headers = ["Product", "Qty", "Unit Price", "Discount", "Line Total", "Variance %"]
    for i, header in enumerate(headers):
        draw.text((x0 + cols[i] + 12, y0 + 15), header, fill=(10, 10, 10), font=head_font)
    rows_data = [
        ("Alpha Motor", "12", "$1,200.00", "5%", "$13,680.00", "+4.2%"),
        ("Beta Sensor", "35", "$180.00", "0%", "$6,300.00", "-1.1%"),
        ("Gamma Kit", "18", "$420.00", "10%", "$6,804.00", "+8.9%"),
        ("Delta Service", "6", "$950.00", "0%", "$5,700.00", "+2.4%"),
        ("Total", "71", "", "", "$32,484.00", "+3.8%"),
        ("Audit Adj.", "", "", "", "$-210.00", ""),
    ]
    for row_idx, row in enumerate(rows_data):
        y = y0 + 55 + row_idx * 55 + 15
        for col_idx, value in enumerate(row):
            font = head_font if row_idx == 4 else text_font
            draw.text((x0 + cols[col_idx] + 12, y), value, fill=(15, 15, 15), font=font)
    draw.rectangle((770, 610, 1265, 820), outline=(80, 80, 80), width=2)
    draw.text((800, 640), "Approved Revenue:", fill=(20, 20, 20), font=head_font)
    draw.text((1080, 640), "$32,274.00", fill=(20, 20, 20), font=head_font)
    draw.text((800, 700), "Basis: Total - Audit Adj.", fill=(20, 20, 20), font=text_font)
    draw.text((800, 760), "Reviewed by: Finance Ops", fill=(20, 20, 20), font=text_font)

    unit_price_box = {"x1": x0 + cols[2], "y1": y0, "x2": x0 + cols[3], "y2": y0 + rows[-1]}
    variance_box = {"x1": x0 + cols[5], "y1": y0, "x2": x0 + cols[6], "y2": y0 + 330}
    approved_basis = {"x1": x0, "y1": y0, "x2": 1268, "y2": 820}
    out = _save_case_image(image, root / "complex_table.png")
    return EvalCase(
        case_id="complex_table",
        image_path=out,
        notes="Dense table with derived approved revenue.",
        targets=[
            TargetSpec("Unit Price column", [unit_price_box], "table_column"),
            TargetSpec("Variance %", [variance_box], "table_column"),
            TargetSpec("\u627f\u8a8d\u58f2\u4e0a\u306e\u6839\u62e0", [approved_basis], "evidence"),
        ],
    )


def make_delivery_note_case(root: Path) -> EvalCase:
    w, h = 1200, 900
    image = Image.new("RGB", (w, h), (255, 255, 250))
    draw = ImageDraw.Draw(image)
    title_font = _font(38, bold=True)
    head_font = _font(24, bold=True)
    text_font = _font(22)
    draw.text((60, 40), "Delivery Note", fill=(20, 20, 20), font=title_font)
    draw.text((60, 110), "Destination: Orion Factory B", fill=(20, 20, 20), font=head_font)
    draw.text((60, 155), "Dock: 7 / Carrier: East Logistics", fill=(20, 20, 20), font=text_font)
    draw.rectangle((60, 230, 1140, 620), outline=(50, 50, 50), width=2)
    cols = [60, 430, 620, 805, 980, 1140]
    for x in cols:
        draw.line((x, 230, x, 620), fill=(50, 50, 50), width=2)
    for y in [230, 285, 340, 395, 450, 505, 565, 620]:
        draw.line((60, y, 1140, y), fill=(50, 50, 50), width=2)
    headers = ["Item", "Ordered", "Shipped", "Backorder", "Status"]
    for i, header in enumerate(headers):
        draw.text((cols[i] + 10, 245), header, fill=(20, 20, 20), font=head_font)
    data = [
        ("Valve A-12", "100", "100", "0", "OK"),
        ("Seal Pack", "250", "220", "30", "Partial"),
        ("Pump Core", "40", "40", "0", "OK"),
        ("Filter 7B", "80", "0", "80", "Hold"),
        ("Cable Kit", "60", "60", "0", "OK"),
        ("Total", "530", "420", "110", ""),
    ]
    for r, row in enumerate(data):
        y = 300 + r * 55
        for i, value in enumerate(row):
            fill = (170, 20, 20) if value in {"Partial", "Hold", "30", "80"} else (20, 20, 20)
            draw.text((cols[i] + 10, y), value, fill=fill, font=text_font)
    draw.rectangle((60, 690, 1140, 805), outline=(120, 80, 0), width=2)
    draw.text((85, 720), "Exception reason: Seal Pack short shipment and Filter 7B quality hold.", fill=(20, 20, 20), font=head_font)
    backorder_box = {"x1": cols[3], "y1": 230, "x2": cols[4], "y2": 620}
    exception_evidence = {"x1": 420, "y1": 330, "x2": 1140, "y2": 805}
    destination = _pad(_text_bbox(draw, (60, 110), "Destination: Orion Factory B", head_font), 8, w, h)
    out = _save_case_image(image, root / "delivery_note.png")
    return EvalCase(
        case_id="delivery_note",
        image_path=out,
        notes="Delivery note with partial shipment evidence.",
        targets=[
            TargetSpec("Destination", [destination], "literal_label"),
            TargetSpec("Backorder column", [backorder_box], "table_column"),
            TargetSpec("\u51fa\u8377\u4e0d\u8db3\u306e\u6839\u62e0", [exception_evidence], "evidence"),
        ],
    )


def make_control_panel_case(root: Path) -> EvalCase:
    w, h = 1100, 800
    image = Image.new("RGB", (w, h), (35, 38, 42))
    draw = ImageDraw.Draw(image)
    title_font = _font(32, bold=True)
    label_font = _font(24, bold=True)
    text_font = _font(20)
    draw.rectangle((60, 60, 1040, 720), fill=(70, 74, 80), outline=(180, 180, 180), width=4)
    draw.text((90, 85), "Factory Line Control Panel", fill=(240, 240, 240), font=title_font)
    draw.rectangle((110, 160, 450, 310), fill=(28, 32, 36), outline=(190, 190, 190), width=2)
    draw.text((135, 185), "TEMP", fill=(190, 230, 255), font=label_font)
    draw.text((135, 230), "92 C", fill=(255, 80, 70), font=_font(44, bold=True))
    draw.rectangle((520, 150, 960, 330), fill=(40, 45, 52), outline=(190, 190, 190), width=2)
    draw.ellipse((590, 190, 680, 280), fill=(205, 30, 30), outline=(255, 255, 255), width=4)
    draw.text((705, 220), "EMERGENCY STOP", fill=(255, 230, 230), font=label_font)
    draw.ellipse((165, 410, 245, 490), fill=(30, 170, 70), outline=(220, 255, 220), width=3)
    draw.text((265, 430), "Motor A RUN", fill=(235, 235, 235), font=text_font)
    draw.ellipse((165, 535, 245, 615), fill=(245, 170, 20), outline=(255, 255, 220), width=3)
    draw.text((265, 555), "Pump B WARNING", fill=(255, 235, 180), font=text_font)
    draw.rectangle((620, 420, 940, 610), fill=(25, 28, 32), outline=(150, 150, 150), width=2)
    draw.text((650, 450), "Pressure", fill=(220, 220, 220), font=label_font)
    draw.text((650, 505), "0.82 MPa", fill=(220, 255, 220), font=_font(34, bold=True))
    stop_box = {"x1": 590, "y1": 190, "x2": 680, "y2": 280}
    abnormal_box = _union([
        {"x1": 110, "y1": 160, "x2": 450, "y2": 310},
        {"x1": 160, "y1": 530, "x2": 500, "y2": 620},
    ])
    temp_box = {"x1": 130, "y1": 185, "x2": 255, "y2": 280}
    out = _save_case_image(image, root / "control_panel.png")
    return EvalCase(
        case_id="control_panel",
        image_path=out,
        notes="Non-document control-panel style image.",
        targets=[
            TargetSpec("\u8d64\u3044\u7dca\u6025\u505c\u6b62\u30dc\u30bf\u30f3", [stop_box], "object_semantic"),
            TargetSpec("\u3059\u3079\u3066\u306e\u7570\u5e38\u306e\u6839\u62e0", [abnormal_box], "evidence"),
            TargetSpec("TEMP 92 C", [temp_box], "literal_label"),
        ],
    )


def make_flowchart_case(root: Path) -> EvalCase:
    w, h = 1200, 850
    image = Image.new("RGB", (w, h), (250, 250, 255))
    draw = ImageDraw.Draw(image)
    title_font = _font(34, bold=True)
    label_font = _font(24, bold=True)
    small_font = _font(20)
    draw.text((60, 40), "Contract Approval Flow", fill=(20, 20, 20), font=title_font)
    boxes = {
        "draft": (80, 180, 300, 300),
        "legal": (390, 180, 610, 300),
        "finance": (700, 180, 920, 300),
        "director": (390, 450, 650, 590),
        "archive": (800, 450, 1020, 590),
    }
    for key, (x1, y1, x2, y2) in boxes.items():
        fill = (255, 236, 210) if key == "director" else (230, 242, 255)
        outline = (210, 80, 40) if key == "director" else (60, 100, 160)
        draw.rounded_rectangle((x1, y1, x2, y2), radius=8, fill=fill, outline=outline, width=3)
    draw.text((125, 220), "Draft", fill=(20, 20, 20), font=label_font)
    draw.text((425, 210), "Legal Review", fill=(20, 20, 20), font=label_font)
    draw.text((735, 210), "Finance Check", fill=(20, 20, 20), font=label_font)
    draw.text((420, 485), "Director Approval", fill=(20, 20, 20), font=label_font)
    draw.text((425, 530), "WAIT: 9 days", fill=(190, 30, 30), font=small_font)
    draw.text((850, 485), "Archive", fill=(20, 20, 20), font=label_font)
    arrows = [((300, 240), (390, 240)), ((610, 240), (700, 240)), ((810, 300), (560, 450)), ((650, 520), (800, 520))]
    for start, end in arrows:
        draw.line((start, end), fill=(60, 60, 60), width=4)
        ex, ey = end
        draw.polygon([(ex, ey), (ex - 15, ey - 8), (ex - 15, ey + 8)], fill=(60, 60, 60))
    bottleneck = {"x1": 385, "y1": 445, "x2": 655, "y2": 595}
    finance = {"x1": 695, "y1": 175, "x2": 925, "y2": 305}
    out = _save_case_image(image, root / "flowchart.png")
    return EvalCase(
        case_id="flowchart",
        image_path=out,
        notes="Diagram rather than a document table.",
        targets=[
            TargetSpec("\u30dc\u30c8\u30eb\u30cd\u30c3\u30af\u3068\u306a\u3063\u3066\u3044\u308b\u5de5\u7a0b", [bottleneck], "abstract_semantic"),
            TargetSpec("Finance Check", [finance], "literal_label"),
        ],
    )


def build_cases(root: Path) -> list[EvalCase]:
    root.mkdir(parents=True, exist_ok=True)
    return [
        make_skewed_application_case(root),
        make_complex_table_case(root),
        make_delivery_note_case(root),
        make_control_panel_case(root),
        make_flowchart_case(root),
    ]


def _target_predictions(matches: list[dict[str, Any]], target: str) -> list[Box]:
    normalized = target.strip().lower()
    results: list[Box] = []
    for match in matches:
        phrase = str(match.get("phrase", "")).strip().lower()
        if phrase == normalized or normalized in phrase or phrase in normalized:
            box = match.get("box", {})
            if isinstance(box, dict):
                clamped = _clamp_box(box, 100000, 100000)
                if clamped:
                    results.append(clamped)
    if results:
        return results
    target_words = {word for word in normalized.replace("%", " ").split() if len(word) >= 4}
    for match in matches:
        phrase = str(match.get("phrase", "")).strip().lower()
        reason = str(match.get("reason", "")).strip().lower()
        haystack = f"{phrase} {reason}"
        if target_words and target_words.issubset(set(haystack.replace("%", " ").split())):
            box = match.get("box", {})
            if isinstance(box, dict):
                clamped = _clamp_box(box, 100000, 100000)
                if clamped:
                    results.append(clamped)
    if results:
        return results
    if len(matches) == 1:
        box = matches[0].get("box", {})
        if isinstance(box, dict):
            clamped = _clamp_box(box, 100000, 100000)
            return [clamped] if clamped else []
    return []


def _score_target(expected: list[Box], predicted: list[Box]) -> dict[str, float | bool | int]:
    if not expected or not predicted:
        return {
            "pass": False,
            "coverage": 0.0,
            "precision": 0.0,
            "iou": 0.0,
            "expected_count": len(expected),
            "predicted_count": len(predicted),
        }
    expected_union = _union(expected)
    predicted_union = _union(predicted)
    inter = _intersect(expected_union, predicted_union)
    expected_area = max(1, _area(expected_union))
    predicted_area = max(1, _area(predicted_union))
    coverage = inter / expected_area
    precision = inter / predicted_area
    iou = _iou(expected_union, predicted_union)
    return {
        "pass": coverage >= 0.55 and precision >= 0.20,
        "coverage": round(coverage, 3),
        "precision": round(precision, 3),
        "iou": round(iou, 3),
        "expected_count": len(expected),
        "predicted_count": len(predicted),
    }


def _draw_expected_and_predicted(
    case: EvalCase,
    output_path: Path,
    predicted: dict[str, list[Box]],
) -> None:
    image = Image.open(case.image_path).convert("RGB")
    draw = ImageDraw.Draw(image)
    font = _font(18, bold=True)
    for i, target in enumerate(case.targets):
        for box in target.expected:
            draw.rectangle((box["x1"], box["y1"], box["x2"], box["y2"]), outline=(0, 160, 0), width=4)
        for box in predicted.get(target.text, []):
            draw.rectangle((box["x1"], box["y1"], box["x2"], box["y2"]), outline=(255, 0, 0), width=4)
        label = f"E/P {i}: {target.kind}"
        base = target.expected[0] if target.expected else predicted.get(target.text, [{"x1": 10, "y1": 10}])[0]
        draw.text((base["x1"], max(0, base["y1"] - 24)), label, fill=(0, 90, 0), font=font)
    _save_image_as_png(image, output_path)


def run_eval(output_dir: Path, model: str) -> dict[str, Any]:
    cases_dir = output_dir / "cases"
    result_dir = output_dir / "results"
    result_dir.mkdir(parents=True, exist_ok=True)
    cases = build_cases(cases_dir)
    llm = build_llm(model=model)
    summary: dict[str, Any] = {"model": model, "cases": []}
    total = 0
    passed = 0
    for case in cases:
        case_dir = result_dir / case.case_id
        case_dir.mkdir(parents=True, exist_ok=True)
        targets = [target.text for target in case.targets]
        result = annotate_image_with_llm_red_boxes(
            llm=llm,
            image_path=case.image_path,
            target_phrases=targets,
            output_dir=case_dir,
            embed_text_in_image=False,
            merge_overlapping=False,
        )
        matches = [ann.model_dump() for ann in result.annotations]
        predicted_by_target: dict[str, list[Box]] = {}
        scores = []
        for target in case.targets:
            predicted = _target_predictions(matches, target.text)
            predicted_by_target[target.text] = predicted
            score = _score_target(target.expected, predicted)
            total += 1
            passed += int(bool(score["pass"]))
            scores.append(
                {
                    "target": target.text,
                    "kind": target.kind,
                    "expected": target.expected,
                    "predicted": predicted,
                    **score,
                }
            )
        overlay_path = case_dir / "expected_green_predicted_red.png"
        _draw_expected_and_predicted(case, overlay_path, predicted_by_target)
        raw_path = case_dir / "result.json"
        raw_path.write_text(json.dumps(matches, ensure_ascii=False, indent=2), encoding="utf-8")
        summary["cases"].append(
            {
                "case_id": case.case_id,
                "image_path": str(case.image_path),
                "annotated_path": str(result.image_path),
                "overlay_path": str(overlay_path),
                "notes": case.notes,
                "scores": scores,
            }
        )
        print(f"{case.case_id}: {sum(1 for s in scores if s['pass'])}/{len(scores)} pass")
    summary["passed"] = passed
    summary["total"] = total
    summary["pass_rate"] = round(passed / total, 3) if total else 0.0
    summary_path = output_dir / "summary.json"
    summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"SUMMARY {summary_path}")
    print(f"PASS_RATE {passed}/{total} = {summary['pass_rate']}")
    return summary


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--output-dir", type=Path, default=Path("data/output/generic_vision_eval"))
    parser.add_argument("--model", default="gpt-5.4")
    args = parser.parse_args()
    run_eval(args.output_dir, args.model)


if __name__ == "__main__":
    main()
