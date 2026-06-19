from __future__ import annotations

import csv
import json
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


ROOT = Path(__file__).resolve().parents[1]
CASE_DIR = ROOT / "data" / "input" / "audit_workpaper_samples" / "cross_check_invoice_csv_org"
FONT_REGULAR = Path("C:/Windows/Fonts/meiryo.ttc")
FONT_BOLD = Path("C:/Windows/Fonts/meiryob.ttc")


def font(size: int, *, bold: bool = False) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(str(FONT_BOLD if bold else FONT_REGULAR), size=size)


def draw_text(draw: ImageDraw.ImageDraw, xy: tuple[int, int], text: str, size: int, *, bold: bool = False, fill: str = "#17243A") -> None:
    draw.text(xy, text, font=font(size, bold=bold), fill=fill)


def draw_invoice(path: Path) -> None:
    img = Image.new("RGB", (1500, 1900), "#FFFFFF")
    draw = ImageDraw.Draw(img)
    navy = "#17243A"
    line = "#9AA8BA"
    pale = "#E8EEF6"
    red = "#C9302C"

    draw.rectangle([0, 0, 1500, 150], fill=navy)
    draw_text(draw, (70, 42), "請求書", 52, bold=True, fill="#FFFFFF")
    draw_text(draw, (1120, 44), "INV-2026-0610", 34, bold=True, fill="#FFFFFF")

    draw_text(draw, (80, 210), "請求先: 株式会社サンプルテック", 30, bold=True)
    draw_text(draw, (80, 260), "対象部門: 営業企画部", 28)
    draw_text(draw, (80, 310), "請求日: 2026-06-06", 28)
    draw_text(draw, (930, 210), "発行元: ABCクラウド株式会社", 28)
    draw_text(draw, (930, 260), "支払期限: 2026-06-30", 28)

    draw.rectangle([80, 390, 1420, 520], outline=navy, width=3, fill="#F7FAFC")
    draw_text(draw, (120, 425), "税込合計", 34, bold=True)
    draw_text(draw, (1120, 420), "¥325,600", 42, bold=True, fill=red)

    table_x, table_y = 80, 610
    col_w = [110, 480, 160, 200, 230, 160]
    headers = ["No", "品目", "数量", "単価", "金額", "税率"]
    rows = [
        ["1", "クラウド利用料", "10", "¥12,000", "¥120,000", "10%"],
        ["2", "導入支援", "4", "¥35,000", "¥140,000", "10%"],
        ["3", "保守サポート", "2", "¥18,000", "¥36,000", "10%"],
    ]
    x = table_x
    draw.rectangle([table_x, table_y, table_x + sum(col_w), table_y + 62], fill=pale, outline=navy, width=2)
    for i, header in enumerate(headers):
        draw_text(draw, (x + 14, table_y + 14), header, 24, bold=True)
        x += col_w[i]
        draw.line([x, table_y, x, table_y + 62 + 78 * len(rows)], fill=line, width=2)
    draw.rectangle([table_x, table_y, table_x + sum(col_w), table_y + 62 + 78 * len(rows)], outline=navy, width=2)

    for r, row in enumerate(rows, start=1):
        y = table_y + 62 + 78 * (r - 1)
        draw.line([table_x, y, table_x + sum(col_w), y], fill=line, width=2)
        x = table_x
        for c, value in enumerate(row):
            draw_text(draw, (x + 14, y + 20), value, 24)
            x += col_w[c]

    totals_x, totals_y = 950, 940
    total_rows = [("税抜合計", "¥296,000"), ("消費税 10%", "¥29,600"), ("税込合計", "¥325,600")]
    draw.rectangle([totals_x, totals_y, 1420, totals_y + 210], outline=navy, width=2)
    for idx, (label, value) in enumerate(total_rows):
        y = totals_y + idx * 70
        if idx:
            draw.line([totals_x, y, 1420, y], fill=line, width=2)
        draw_text(draw, (totals_x + 24, y + 18), label, 24, bold=idx == 2)
        draw_text(draw, (1250, y + 18), value, 24, bold=idx == 2, fill=red if idx == 2 else navy)

    approval_x, approval_y = 80, 1220
    draw.rectangle([approval_x, approval_y, 780, approval_y + 270], outline=navy, width=3, fill="#FFFDF7")
    draw_text(draw, (approval_x + 28, approval_y + 26), "承認欄", 30, bold=True)
    draw_text(draw, (approval_x + 28, approval_y + 92), "部門: 営業企画部", 28)
    draw_text(draw, (approval_x + 28, approval_y + 146), "承認者: 佐藤 太郎", 28, bold=True)
    draw_text(draw, (approval_x + 28, approval_y + 200), "役職: 部長", 28, bold=True)
    draw.ellipse([620, approval_y + 70, 740, approval_y + 190], outline=red, width=6)
    draw_text(draw, (643, approval_y + 112), "承認", 28, bold=True, fill=red)

    draw_text(draw, (80, 1620), "備考: 本請求はデータ一覧 TRX-2026-0610 と照合済み。", 24)
    img.save(path, "PNG")


def draw_org_chart(path: Path) -> None:
    img = Image.new("RGB", (1500, 1000), "#FFFFFF")
    draw = ImageDraw.Draw(img)
    navy = "#17243A"
    pale = "#E8EEF6"
    green = "#E7F4EE"
    line = "#708090"

    draw.rectangle([0, 0, 1500, 120], fill=navy)
    draw_text(draw, (70, 32), "組織図（抜粋）", 42, bold=True, fill="#FFFFFF")
    draw_text(draw, (1110, 42), "2026-06-01 現在", 26, fill="#FFFFFF")

    def box(x: int, y: int, w: int, h: int, title: str, body: str, fill: str = pale, outline: str = navy) -> None:
        draw.rounded_rectangle([x, y, x + w, y + h], radius=8, fill=fill, outline=outline, width=3)
        draw_text(draw, (x + 24, y + 20), title, 28, bold=True)
        draw_text(draw, (x + 24, y + 72), body, 25)

    box(540, 180, 420, 140, "営業本部", "本部長: 山田 花子")
    draw.line([750, 320, 750, 390], fill=line, width=4)
    draw.line([260, 390, 1240, 390], fill=line, width=4)
    for x in [260, 750, 1240]:
        draw.line([x, 390, x, 450], fill=line, width=4)

    box(80, 450, 360, 160, "営業一部", "部長: 高橋 健", fill="#F7FAFC")
    box(570, 450, 360, 180, "営業企画部", "部長: 佐藤 太郎", fill=green, outline="#2A7D55")
    box(1060, 450, 360, 160, "営業管理部", "部長: 鈴木 葵", fill="#F7FAFC")

    draw.line([750, 630, 750, 700], fill=line, width=4)
    draw.line([560, 700, 940, 700], fill=line, width=4)
    for x in [560, 940]:
        draw.line([x, 700, x, 750], fill=line, width=4)
    box(380, 750, 360, 140, "企画課", "課長: 中村 亮", fill="#FFFFFF")
    box(760, 750, 360, 140, "販売推進課", "課長: 小林 美咲", fill="#FFFFFF")

    img.save(path, "PNG")


def write_csv(path: Path) -> None:
    rows = [
        {
            "請求書番号": "INV-2026-0610",
            "明細番号": "1",
            "品目": "クラウド利用料",
            "数量": "10",
            "単価": "12000",
            "金額": "120000",
            "税率": "10%",
            "税抜合計": "296000",
            "消費税額": "29600",
            "税込合計": "325600",
            "部門": "営業企画部",
            "承認者": "佐藤 太郎",
            "承認者役職": "部長",
        },
        {
            "請求書番号": "INV-2026-0610",
            "明細番号": "2",
            "品目": "導入支援",
            "数量": "4",
            "単価": "35000",
            "金額": "140000",
            "税率": "10%",
            "税抜合計": "296000",
            "消費税額": "29600",
            "税込合計": "325600",
            "部門": "営業企画部",
            "承認者": "佐藤 太郎",
            "承認者役職": "部長",
        },
        {
            "請求書番号": "INV-2026-0610",
            "明細番号": "3",
            "品目": "保守サポート",
            "数量": "2",
            "単価": "18000",
            "金額": "36000",
            "税率": "10%",
            "税抜合計": "296000",
            "消費税額": "29600",
            "税込合計": "325600",
            "部門": "営業企画部",
            "承認者": "佐藤 太郎",
            "承認者役職": "部長",
        },
        {
            "請求書番号": "INV-2026-0609",
            "明細番号": "1",
            "品目": "月次レポート作成",
            "数量": "1",
            "単価": "80000",
            "金額": "80000",
            "税率": "10%",
            "税抜合計": "80000",
            "消費税額": "8000",
            "税込合計": "88000",
            "部門": "営業管理部",
            "承認者": "鈴木 葵",
            "承認者役職": "部長",
        },
    ]
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0]))
        writer.writeheader()
        writer.writerows(rows)


def write_inputs(input_path: Path, refs_path: Path) -> None:
    result_summary = (
        "評価対象は請求書 INV-2026-0610 の1件である。手続きは、請求書の内訳と金額が"
        "データ一覧CSVの同一請求書番号の明細および集計金額と一致していること、ならびに"
        "請求書の承認者が組織図上の該当部門の部長であることを確認するものである。"
        "確認の結果、請求書の3明細（クラウド利用料、導入支援、保守サポート）は、"
        "データ一覧CSVの INV-2026-0610 の3行と品目、数量、単価、金額が一致していた。"
        "税抜合計296,000円、消費税29,600円、税込合計325,600円も請求書とCSVで一致していた。"
        "請求書の承認者は佐藤太郎であり、組織図では営業企画部の部長として表示されていた。"
        "評価結果は確認済みである。発見事項はない。"
    )
    evidence_detail = (
        "根拠E-INV-DETAILは、請求書 INV-2026-0610 の明細表に、"
        "クラウド利用料 数量10 単価12,000円 金額120,000円、導入支援 数量4 単価35,000円 金額140,000円、"
        "保守サポート 数量2 単価18,000円 金額36,000円が表示されている箇所である。"
        "根拠E-INV-TOTALは、請求書の合計欄に税抜合計296,000円、消費税10% 29,600円、"
        "税込合計325,600円が表示されている箇所である。"
        "根拠E-CSV-DETAILは、データ一覧CSVで請求書番号INV-2026-0610の3行を抽出し、"
        "品目、数量、単価、金額、税抜合計、消費税額、税込合計が請求書と一致していることを示す箇所である。"
        "根拠E-INV-APPROVERは、請求書の承認欄に部門 営業企画部、承認者 佐藤太郎、役職 部長が表示されている箇所である。"
        "根拠E-ORG-DEPTHEADは、組織図に営業企画部 部長 佐藤太郎が表示されている箇所である。"
        "これらを根拠として、明細・金額一致および承認者が部長であることは確認済みとした。発見事項はない。"
    )
    input_payload = {
        "result_summary": result_summary,
        "evidence_detail": evidence_detail,
    }
    refs_payload = {
        "references": [
            {
                "evidence_id": "E-INV-DETAIL",
                "file": "transaction_invoice.png",
                "description": "請求書 INV-2026-0610 の明細表",
                "capture_instruction": "請求書番号 INV-2026-0610 と、明細表の3行（クラウド利用料 数量10 単価12,000円 金額120,000円、導入支援 数量4 単価35,000円 金額140,000円、保守サポート 数量2 単価18,000円 金額36,000円）を示す。",
                "tags": ["明細一致", "請求書"],
                "priority": "high",
            },
            {
                "evidence_id": "E-INV-TOTAL",
                "file": "transaction_invoice.png",
                "description": "請求書 INV-2026-0610 の合計欄",
                "capture_instruction": "請求書の合計欄に表示された税抜合計296,000円、消費税10% 29,600円、税込合計325,600円を示す。",
                "tags": ["金額一致", "請求書"],
                "priority": "high",
            },
            {
                "evidence_id": "E-INV-APPROVER",
                "file": "transaction_invoice.png",
                "description": "請求書の承認欄",
                "capture_instruction": "請求書の承認欄にある部門 営業企画部、承認者 佐藤 太郎、役職 部長の表示を示す。",
                "tags": ["承認者", "請求書"],
                "priority": "high",
            },
            {
                "evidence_id": "E-CSV-DETAIL",
                "file": "transaction_data_list.csv",
                "description": "データ一覧CSVの INV-2026-0610 の明細行",
                "capture_instruction": "請求書番号=INV-2026-0610 の行をフィルターし、品目、数量、単価、金額、税抜合計、消費税額、税込合計、承認者、承認者役職、部門の列を示す。",
                "tags": ["明細一致", "金額一致", "CSV"],
                "priority": "high",
            },
            {
                "evidence_id": "E-ORG-DEPTHEAD",
                "file": "organization_chart.png",
                "description": "組織図上の営業企画部長",
                "capture_instruction": "組織図の営業企画部ボックスにある 部長: 佐藤 太郎 の表示を示す。",
                "tags": ["承認者", "組織図", "部長"],
                "priority": "high",
            },
        ]
    }
    input_path.write_text(json.dumps(input_payload, ensure_ascii=False, indent=2), encoding="utf-8")
    refs_path.write_text(json.dumps(refs_payload, ensure_ascii=False, indent=2), encoding="utf-8")


def main() -> None:
    CASE_DIR.mkdir(parents=True, exist_ok=True)
    draw_invoice(CASE_DIR / "transaction_invoice.png")
    draw_org_chart(CASE_DIR / "organization_chart.png")
    write_csv(CASE_DIR / "transaction_data_list.csv")
    write_inputs(CASE_DIR / "cross_check_input.json", CASE_DIR / "cross_check_references.json")
    print(CASE_DIR)


if __name__ == "__main__":
    main()
