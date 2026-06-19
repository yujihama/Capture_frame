from __future__ import annotations

import csv
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data"
OUT = DATA / "output" / "workpaper_samples" / "assets"


def font(size: int, *, bold: bool = False) -> ImageFont.ImageFont:
    candidates = [
        Path("C:/Windows/Fonts/meiryob.ttc") if bold else Path("C:/Windows/Fonts/meiryo.ttc"),
        Path("C:/Windows/Fonts/arialbd.ttf") if bold else Path("C:/Windows/Fonts/arial.ttf"),
    ]
    for path in candidates:
        if path.exists():
            return ImageFont.truetype(str(path), size=size)
    return ImageFont.load_default()


F = {
    "label": font(20, bold=True),
    "body": font(24),
    "small": font(18),
    "tiny": font(15),
}


def ensure() -> None:
    OUT.mkdir(parents=True, exist_ok=True)


def draw_boxes(src: Path, dst: Path, boxes: list[dict], *, crop: tuple[int, int, int, int] | None = None) -> None:
    im = Image.open(src).convert("RGB")
    if crop:
        im = im.crop(crop)
        x0, y0, _, _ = crop
    else:
        x0 = y0 = 0
    draw = ImageDraw.Draw(im, "RGBA")
    for box in boxes:
        coords = tuple(int(v) for v in box["box"])
        x1, y1, x2, y2 = coords
        x1 -= x0
        x2 -= x0
        y1 -= y0
        y2 -= y0
        if x2 < 0 or y2 < 0 or x1 > im.width or y1 > im.height:
            continue
        label = str(box.get("label") or "")
        color = box.get("color", (220, 30, 30))
        outline = (*color, 255)
        fill = (*color, 28)
        draw.rectangle((x1, y1, x2, y2), outline=outline, width=6, fill=fill)
        if label:
            pad = 6
            lb = draw.textbbox((0, 0), label, font=F["label"])
            tw = lb[2] - lb[0]
            th = lb[3] - lb[1]
            tx = max(0, min(x1, im.width - tw - 2 * pad))
            ty = max(0, y1 - th - 2 * pad - 4)
            if ty <= 2:
                ty = min(im.height - th - 2 * pad, y1 + 8)
            draw.rounded_rectangle((tx, ty, tx + tw + 2 * pad, ty + th + 2 * pad), radius=6, fill=(*color, 235))
            draw.text((tx + pad, ty + pad - 2), label, fill=(255, 255, 255, 255), font=F["label"])
    dst.parent.mkdir(parents=True, exist_ok=True)
    im.save(dst)


def image_assets() -> None:
    base = DATA / "input" / "business_capture_samples" / "01_digital_documents"
    invoice = base / "digital_invoice_jp.png"
    po = base / "digital_purchase_order_jp.png"
    dn = base / "digital_delivery_note_jp.png"
    pay = base / "digital_payment_notice_jp.png"
    kpi = DATA / "input" / "mixed_pdf_csv_evidence" / "audit_summary_preview.png"

    draw_boxes(
        invoice,
        OUT / "simple_invoice_full.png",
        [
            {"label": "E-001 請求金額", "box": (75, 330, 690, 430)},
            {"label": "E-002 小計・税・合計", "box": (760, 942, 1082, 1078), "color": (207, 82, 16)},
            {"label": "E-003 承認印", "box": (938, 1188, 1088, 1334), "color": (160, 42, 172)},
        ],
    )
    draw_boxes(
        invoice,
        OUT / "simple_invoice_summary_crop.png",
        [
            {"label": "E-001", "box": (75, 330, 690, 430)},
            {"label": "E-002", "box": (760, 942, 1082, 1078), "color": (207, 82, 16)},
        ],
        crop=(55, 292, 1115, 1110),
    )
    draw_boxes(
        invoice,
        OUT / "simple_invoice_approval_crop.png",
        [{"label": "E-003", "box": (938, 1188, 1088, 1334), "color": (160, 42, 172)}],
        crop=(820, 1115, 1165, 1380),
    )

    draw_boxes(
        kpi,
        OUT / "multi_kpi_full.png",
        [
            {"label": "E-101 KPI行", "box": (90, 457, 1170, 523)},
            {"label": "E-102 結論文", "box": (88, 752, 1050, 787), "color": (207, 82, 16)},
        ],
    )
    draw_boxes(
        kpi,
        OUT / "multi_kpi_crop.png",
        [{"label": "E-101", "box": (90, 457, 1170, 523)}],
        crop=(70, 318, 1188, 665),
    )

    draw_boxes(
        po,
        OUT / "multi_docs_po_full.png",
        [
            {"label": "S-001 発注合計", "box": (730, 815, 1110, 884)},
            {"label": "S-002 検収条件", "box": (68, 925, 1160, 1018), "color": (207, 82, 16)},
            {"label": "S-003 承認印", "box": (868, 1170, 1010, 1314), "color": (160, 42, 172)},
        ],
    )
    draw_boxes(
        po,
        OUT / "multi_docs_po_crop.png",
        [
            {"label": "S-001", "box": (730, 815, 1110, 884)},
            {"label": "S-003", "box": (868, 1170, 1010, 1314), "color": (160, 42, 172)},
        ],
        crop=(650, 775, 1118, 1335),
    )

    draw_boxes(
        dn,
        OUT / "multi_docs_dn_full.png",
        [
            {"label": "S-004 配送情報", "box": (680, 290, 1120, 466)},
            {"label": "S-005 数量明細", "box": (70, 535, 1050, 985), "color": (207, 82, 16)},
            {"label": "S-006 受領欄未記入", "box": (360, 1308, 1120, 1528), "color": (160, 42, 172)},
        ],
    )
    draw_boxes(
        dn,
        OUT / "multi_docs_dn_crop.png",
        [
            {"label": "S-004", "box": (680, 290, 1120, 466)},
            {"label": "S-006", "box": (360, 1308, 1120, 1528), "color": (160, 42, 172)},
        ],
        crop=(620, 245, 1155, 1555),
    )

    draw_boxes(
        pay,
        OUT / "multi_docs_pay_full.png",
        [
            {"label": "S-007 支払対象", "box": (80, 370, 1121, 478)},
            {"label": "S-008 照合事項", "box": (80, 640, 1121, 920), "color": (207, 82, 16)},
            {"label": "S-009 支払済印", "box": (888, 955, 1035, 1101), "color": (160, 42, 172)},
        ],
    )
    draw_boxes(
        pay,
        OUT / "multi_docs_pay_crop.png",
        [
            {"label": "S-007", "box": (80, 370, 1121, 478)},
            {"label": "S-009", "box": (888, 955, 1035, 1101), "color": (160, 42, 172)},
        ],
        crop=(60, 330, 1145, 1135),
    )


def csv_asset() -> None:
    src = DATA / "input" / "mixed_pdf_csv_evidence" / "sales_evidence.csv"
    rows = list(csv.DictReader(src.open(encoding="utf-8-sig")))
    headers = ["Date", "Department", "Status", "Customer", "Revenue", "Units"]
    widths = [160, 170, 140, 170, 150, 90]
    left = 45
    top = 78
    row_h = 46
    header_h = 54
    summary_h = 58
    w = left * 2 + sum(widths)
    h = top + header_h + row_h * len(rows) + summary_h + 80
    im = Image.new("RGB", (w, h), (255, 255, 255))
    draw = ImageDraw.Draw(im, "RGBA")
    draw.text((left, 24), "CSV evidence: Department = Sales / Status = Approved / Revenue total", font=F["body"], fill=(28, 39, 55))
    x = left
    for header, width in zip(headers, widths):
        draw.rectangle((x, top, x + width, top + header_h), fill=(226, 234, 244), outline=(70, 86, 108), width=2)
        draw.text((x + 10, top + 13), header, font=F["small"], fill=(28, 39, 55))
        x += width

    matching_total = 0
    matching_rows: list[int] = []
    for idx, row in enumerate(rows, start=1):
        y = top + header_h + (idx - 1) * row_h
        match = row["Department"] == "Sales" and row["Status"] == "Approved"
        if match:
            matching_total += int(row["Revenue"])
            matching_rows.append(idx)
            draw.rectangle((left, y, left + sum(widths), y + row_h), fill=(255, 245, 231), outline=(207, 82, 16), width=4)
        x = left
        for header, width in zip(headers, widths):
            draw.rectangle((x, y, x + width, y + row_h), outline=(128, 140, 155), width=1)
            value = row[header]
            if header == "Revenue":
                value = f"{int(value):,}"
            draw.text((x + 10, y + 11), value, font=F["tiny"], fill=(30, 30, 30))
            x += width
        if match:
            rev_x = left + sum(widths[:4])
            draw.rectangle((rev_x, y, rev_x + widths[4], y + row_h), outline=(220, 30, 30), width=5)

    sy = top + header_h + row_h * len(rows) + 26
    draw.rounded_rectangle((left + sum(widths) - 430, sy, left + sum(widths), sy + summary_h), radius=8, fill=(239, 247, 242), outline=(28, 112, 70), width=3)
    draw.text((left + sum(widths) - 410, sy + 14), "Filtered Revenue Total", font=F["small"], fill=(28, 95, 61))
    draw.text((left + sum(widths) - 120, sy + 12), f"{matching_total:,}", font=F["small"], fill=(28, 95, 61))
    draw.rectangle((left + sum(widths) - 430, sy, left + sum(widths), sy + summary_h), outline=(220, 30, 30), width=5)
    draw.text((left, sy + 12), f"Matched rows: {', '.join(str(i) for i in matching_rows)}", font=F["small"], fill=(70, 80, 95))
    im.save(OUT / "multi_csv_full.png")
    im.crop((25, 20, w - 25, min(h, 710))).save(OUT / "multi_csv_crop.png")


def main() -> None:
    ensure()
    image_assets()
    csv_asset()


if __name__ == "__main__":
    main()
