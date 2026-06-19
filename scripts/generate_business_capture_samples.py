# -*- coding: utf-8 -*-
"""Generate synthetic business capture images for vision/OCR testing.

The output intentionally uses fictional companies, addresses, names, IDs, and
amounts. It covers clean digital documents, scan-like degraded images, and
photo-like physical capture scenes.
"""

from __future__ import annotations

import json
import math
import random
from pathlib import Path
from typing import Iterable, Sequence

import numpy as np
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter, ImageFont, ImageOps


ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "data" / "input" / "business_capture_samples"
RNG = random.Random(20260530)
NP_RNG = np.random.default_rng(20260530)

A4 = (1240, 1754)
LANDSCAPE = (1754, 1240)


def font(size: int, bold: bool = False, mono: bool = False, handwriting: bool = False) -> ImageFont.FreeTypeFont:
    candidates: list[Path] = []
    if handwriting:
        candidates += [
            Path(r"C:\Windows\Fonts\segoepr.ttf"),
            Path(r"C:\Windows\Fonts\segoesc.ttf"),
        ]
    if mono:
        candidates += [
            Path(r"C:\Windows\Fonts\consola.ttf"),
            Path(r"C:\Windows\Fonts\cour.ttf"),
        ]
    if bold:
        candidates += [
            Path(r"C:\Windows\Fonts\NotoSansJP-VF.ttf"),
            Path(r"C:\Windows\Fonts\meiryob.ttc"),
            Path(r"C:\Windows\Fonts\arialbd.ttf"),
        ]
    candidates += [
        Path(r"C:\Windows\Fonts\NotoSansJP-VF.ttf"),
        Path(r"C:\Windows\Fonts\meiryo.ttc"),
        Path(r"C:\Windows\Fonts\msgothic.ttc"),
        Path(r"C:\Windows\Fonts\arial.ttf"),
    ]
    for path in candidates:
        if path.exists():
            return ImageFont.truetype(str(path), size=size)
    return ImageFont.load_default()


F = {
    "title": font(58, True),
    "h1": font(38, True),
    "h2": font(28, True),
    "body": font(24),
    "small": font(18),
    "tiny": font(14),
    "mono": font(22, mono=True),
    "hand": font(34, handwriting=True),
    "hand_small": font(24, handwriting=True),
    "hand_jp": font(24),
    "hand_jp_large": font(34),
}


def ensure_dirs() -> dict[str, Path]:
    dirs = {
        "digital": OUT_DIR / "01_digital_documents",
        "scans": OUT_DIR / "02_scanned_images",
        "photos": OUT_DIR / "03_physical_photos",
        "mixed": OUT_DIR / "04_mixed_hard_cases",
    }
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    for p in dirs.values():
        p.mkdir(parents=True, exist_ok=True)
    return dirs


def text_wh(draw: ImageDraw.ImageDraw, text: str, ft: ImageFont.ImageFont) -> tuple[int, int]:
    box = draw.textbbox((0, 0), text, font=ft)
    return box[2] - box[0], box[3] - box[1]


def draw_right(draw: ImageDraw.ImageDraw, xy: tuple[int, int], text: str, ft: ImageFont.ImageFont, fill=(30, 30, 30)) -> None:
    w, _ = text_wh(draw, text, ft)
    draw.text((xy[0] - w, xy[1]), text, font=ft, fill=fill)


def draw_center(draw: ImageDraw.ImageDraw, xy: tuple[int, int], text: str, ft: ImageFont.ImageFont, fill=(30, 30, 30)) -> None:
    w, h = text_wh(draw, text, ft)
    draw.text((xy[0] - w // 2, xy[1] - h // 2), text, font=ft, fill=fill)


def wrap_text(draw: ImageDraw.ImageDraw, text: str, ft: ImageFont.ImageFont, max_width: int) -> list[str]:
    lines: list[str] = []
    for para in text.split("\n"):
        current = ""
        for ch in para:
            candidate = current + ch
            if text_wh(draw, candidate, ft)[0] <= max_width or not current:
                current = candidate
            else:
                lines.append(current)
                current = ch
        lines.append(current)
    return lines


def draw_multiline(
    draw: ImageDraw.ImageDraw,
    xy: tuple[int, int],
    text: str,
    ft: ImageFont.ImageFont,
    max_width: int,
    line_gap: int = 10,
    fill=(35, 35, 35),
) -> int:
    y = xy[1]
    for line in wrap_text(draw, text, ft, max_width):
        draw.text((xy[0], y), line, font=ft, fill=fill)
        y += text_wh(draw, line or " ", ft)[1] + line_gap
    return y


def draw_table(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    widths: Sequence[int],
    row_h: int,
    rows: Sequence[Sequence[str]],
    header: bool = True,
    aligns: Sequence[str] | None = None,
    ft: ImageFont.ImageFont | None = None,
    header_fill=(236, 241, 246),
    line=(90, 100, 110),
) -> int:
    ft = ft or F["small"]
    aligns = aligns or ["left"] * len(widths)
    total_w = sum(widths)
    for r, row in enumerate(rows):
        top = y + r * row_h
        fill = header_fill if r == 0 and header else (255, 255, 255)
        draw.rectangle((x, top, x + total_w, top + row_h), fill=fill, outline=line, width=1)
        cx = x
        for c, width in enumerate(widths):
            if c > 0:
                draw.line((cx, top, cx, top + row_h), fill=line, width=1)
            text = row[c] if c < len(row) else ""
            tw, th = text_wh(draw, text, ft)
            if aligns[c] == "right":
                tx = cx + width - tw - 12
            elif aligns[c] == "center":
                tx = cx + (width - tw) // 2
            else:
                tx = cx + 12
            ty = top + (row_h - th) // 2 - 2
            draw.text((tx, ty), text, font=ft, fill=(25, 25, 25))
            cx += width
    return y + len(rows) * row_h


def draw_stamp(draw: ImageDraw.ImageDraw, center: tuple[int, int], text: str, radius: int = 70, angle: int = -12) -> None:
    del angle
    color = (190, 20, 20)
    x, y = center
    draw.ellipse((x - radius, y - radius, x + radius, y + radius), outline=color, width=5)
    draw.ellipse((x - radius + 14, y - radius + 14, x + radius - 14, y + radius - 14), outline=color, width=2)
    draw_center(draw, center, text, font(30, True), fill=color)


def draw_barcode(draw: ImageDraw.ImageDraw, box: tuple[int, int, int, int], seed: int = 1, label: str | None = None) -> None:
    x0, y0, x1, y1 = box
    rng = random.Random(seed)
    draw.rectangle(box, fill=(255, 255, 255), outline=(20, 20, 20), width=1)
    x = x0 + 12
    while x < x1 - 12:
        width = rng.choice([2, 3, 4, 6, 8])
        gap = rng.choice([2, 3, 4])
        if rng.random() > 0.22:
            draw.rectangle((x, y0 + 8, min(x + width, x1 - 12), y1 - 22), fill=(15, 15, 15))
        x += width + gap
    if label:
        draw_center(draw, ((x0 + x1) // 2, y1 - 10), label, F["tiny"], fill=(30, 30, 30))


def draw_fake_qr(draw: ImageDraw.ImageDraw, box: tuple[int, int, int, int], seed: int = 10) -> None:
    x0, y0, x1, y1 = box
    size = min(x1 - x0, y1 - y0)
    x1 = x0 + size
    y1 = y0 + size
    draw.rectangle((x0, y0, x1, y1), fill=(255, 255, 255), outline=(20, 20, 20), width=1)
    cells = 17
    cell = size / cells
    rng = random.Random(seed)

    def module(cx: int, cy: int, w: int, fill=(20, 20, 20)) -> None:
        draw.rectangle(
            (
                int(x0 + cx * cell),
                int(y0 + cy * cell),
                int(x0 + (cx + w) * cell),
                int(y0 + (cy + w) * cell),
            ),
            fill=fill,
        )

    for ox, oy in [(1, 1), (11, 1), (1, 11)]:
        module(ox, oy, 5)
        module(ox + 1, oy + 1, 3, fill=(255, 255, 255))
        module(ox + 2, oy + 2, 1)
    for cy in range(cells):
        for cx in range(cells):
            if (cx < 7 and cy < 7) or (cx > 9 and cy < 7) or (cx < 7 and cy > 9):
                continue
            if rng.random() > 0.62:
                module(cx, cy, 1)


def add_shadow(base: Image.Image, rect: tuple[int, int, int, int], blur: int = 22, opacity: int = 90) -> None:
    shadow = Image.new("RGBA", base.size, (0, 0, 0, 0))
    sd = ImageDraw.Draw(shadow)
    x0, y0, x1, y1 = rect
    sd.rounded_rectangle((x0 + 14, y0 + 18, x1 + 14, y1 + 18), radius=8, fill=(0, 0, 0, opacity))
    shadow = shadow.filter(ImageFilter.GaussianBlur(blur))
    base.alpha_composite(shadow)


def add_noise(img: Image.Image, sigma: float = 7.0) -> Image.Image:
    arr = np.asarray(img.convert("RGB")).astype(np.int16)
    noise = NP_RNG.normal(0, sigma, arr.shape)
    out = np.clip(arr + noise, 0, 255).astype(np.uint8)
    return Image.fromarray(out, "RGB")


def save_image(img: Image.Image, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.suffix.lower() in {".jpg", ".jpeg"}:
        img.convert("RGB").save(path, quality=92, subsampling=1)
    else:
        img.save(path)


def clean_page(size=A4, tint=(255, 255, 255)) -> tuple[Image.Image, ImageDraw.ImageDraw]:
    img = Image.new("RGB", size, tint)
    draw = ImageDraw.Draw(img)
    draw.ink = 0
    return img, draw


def make_invoice() -> Image.Image:
    img, d = clean_page()
    m = 75
    d.text((m, 70), "請求書", font=F["title"], fill=(25, 45, 70))
    d.line((m, 145, A4[0] - m, 145), fill=(25, 110, 160), width=5)
    d.text((m, 180), "株式会社サンプル商事 御中", font=F["h2"], fill=(20, 20, 20))
    d.text((m, 226), "下記の通りご請求申し上げます。", font=F["body"], fill=(40, 40, 40))
    right_x = A4[0] - m
    fields = [
        ("請求番号", "INV-2026-0524"),
        ("発行日", "2026/05/24"),
        ("支払期限", "2026/06/30"),
        ("登録番号", "T0000000000000"),
    ]
    y = 172
    for key, value in fields:
        draw_right(d, (right_x - 165, y), key, F["small"], fill=(80, 80, 80))
        draw_right(d, (right_x, y), value, F["small"])
        y += 34
    d.text((820, 330), "青山テック合同会社", font=F["h2"], fill=(30, 30, 30))
    seller = "〒000-0000 東京都中央区架空1-2-3\nTEL 000-0000-0000\nbilling@example.test"
    draw_multiline(d, (820, 378), seller, F["small"], 340, 8)
    total_box = (m, 330, 690, 430)
    d.rounded_rectangle(total_box, radius=8, fill=(242, 247, 250), outline=(25, 110, 160), width=2)
    d.text((m + 28, 354), "ご請求金額", font=F["h2"], fill=(25, 45, 70))
    draw_right(d, (total_box[2] - 30, 350), "¥1,507,000", F["h1"], fill=(20, 20, 20))
    rows = [
        ["品目", "数量", "単価", "金額"],
        ["AI-OCR検証ライセンス", "5", "¥120,000", "¥600,000"],
        ["導入支援ワークショップ", "2", "¥180,000", "¥360,000"],
        ["帳票テンプレート調整", "1", "¥175,000", "¥175,000"],
        ["追加OCR辞書登録", "2", "¥45,000", "¥90,000"],
        ["既存帳票互換性確認", "1", "¥65,000", "¥65,000"],
        ["セキュリティレビュー", "1", "¥80,000", "¥80,000"],
        ["クラウド利用料(検証期間)", "1", "¥0", "¥0"],
    ]
    y2 = draw_table(d, m, 500, [455, 120, 210, 220], 52, rows, aligns=["left", "right", "right", "right"], ft=F["small"])
    summary = [
        ("小計", "¥1,370,000"),
        ("消費税 10%", "¥137,000"),
        ("合計", "¥1,507,000"),
    ]
    y = y2 + 25
    for i, (key, value) in enumerate(summary):
        d.rectangle((760, y, 1080, y + 45), fill=(245, 247, 249) if i < 2 else (25, 45, 70))
        d.text((780, y + 9), key, font=F["small"], fill=(20, 20, 20) if i < 2 else (255, 255, 255))
        draw_right(d, (1060, y + 9), value, F["small"], fill=(20, 20, 20) if i < 2 else (255, 255, 255))
        y += 45
    terms = (
        "検収条件: 納品物一式の受領後、5営業日以内に仕様差異の有無をご確認ください。\n"
        "請求対象期間: 2026/05/01 - 2026/05/31  担当案件: Capture Frame PoC Phase 2\n"
        "振込先: サンプル銀行 青山支店 普通 0000000 アオヤマテック(ド\n"
        "備考: 本画像はAI解析テスト用に生成した架空の請求書です。"
    )
    draw_multiline(d, (m, 1020), terms, F["small"], 720, 8, fill=(70, 70, 70))
    draw_stamp(d, (1010, 1260), "経理")
    return img


def make_purchase_order() -> Image.Image:
    img, d = clean_page()
    m = 70
    d.text((m, 72), "発注書", font=F["title"], fill=(35, 60, 35))
    d.text((m, 160), "PO-2026-0198", font=F["h2"], fill=(30, 30, 30))
    d.text((m, 222), "発注日: 2026/05/18    納期: 2026/06/14", font=F["body"])
    d.text((m, 284), "仕入先: 東都テスト部品株式会社", font=F["h2"])
    d.text((720, 178), "発注元: 株式会社サンプル商事\n購買部 検証 太郎\npo@example.test", font=F["small"], fill=(50, 50, 50))
    rows = [
        ["品番", "品名", "数量", "希望単価", "金額"],
        ["PT-AX100", "検査用センサー", "12", "¥18,500", "¥222,000"],
        ["CBL-44A", "専用ケーブル 3m", "24", "¥2,400", "¥57,600"],
        ["LAB-SET", "評価キット梱包材", "8", "¥1,250", "¥10,000"],
        ["SUP-01", "初期サポート", "1", "¥75,000", "¥75,000"],
        ["INS-20", "搬入前検査・動作確認", "1", "¥36,000", "¥36,000"],
        ["TRN-2H", "操作説明 2時間", "1", "¥48,000", "¥48,000"],
    ]
    y = draw_table(d, m, 395, [150, 360, 110, 170, 180], 54, rows, aligns=["left", "left", "right", "right", "right"])
    d.rounded_rectangle((730, y + 40, 1110, y + 110), radius=4, fill=(239, 246, 239), outline=(80, 125, 80), width=2)
    d.text((755, y + 60), "発注合計", font=F["h2"], fill=(35, 80, 35))
    draw_right(d, (1080, y + 58), "¥448,600", F["h2"], fill=(20, 20, 20))
    notes = (
        "納品場所: 東京都中央区架空1-2-3 サンプル商事 検証室\n"
        "検収条件: 納品書同梱、ロット番号を外箱に明記してください。破損・数量差異がある場合は納品当日中に購買部へ連絡してください。\n"
        "支払条件: 月末締め翌月末払い。請求書には本発注番号 PO-2026-0198 と担当者名を必ず記載してください。\n"
        "社内承認: 申請 検証太郎 / 一次承認 鈴木次郎 / 最終承認 山田部長 / 予算科目 R&D-042"
    )
    draw_multiline(d, (m, y + 150), notes, F["small"], 1000, 10)
    draw_stamp(d, (940, 1240), "承認")
    return img


def make_delivery_note() -> Image.Image:
    img, d = clean_page()
    m = 70
    d.text((m, 70), "納品書", font=F["title"], fill=(50, 50, 85))
    d.text((m, 165), "納品番号 DN-2026-0602    出荷日 2026/06/02", font=F["body"])
    d.text((m, 240), "納品先", font=F["h2"])
    d.rectangle((m, 290, 585, 465), outline=(120, 120, 120), width=2)
    d.text(
        (m + 22, 315),
        "株式会社サンプル商事\n開発管理部 検証チーム 様\n東京都中央区架空1-2-3\n搬入口: 北側Bゲート / 内線 2041",
        font=F["small"],
        fill=(35, 35, 35),
    )
    d.text((680, 240), "配送情報", font=F["h2"])
    d.rectangle((680, 290, 1120, 465), outline=(120, 120, 120), width=2)
    d.text(
        (705, 315),
        "配送会社: サンプル便\n追跡番号: TRK-0000-260602\n温度帯: 常温 / 個口: 3個\n出荷元: 青山テック物流センター",
        font=F["small"],
    )
    rows = [
        ["SKU", "商品名", "数量", "検品"],
        ["OCR-KIT-A", "帳票読み取り評価キット", "3", "□"],
        ["LBL-200", "検体ラベルセット", "10", "□"],
        ["MNL-JP", "日本語操作マニュアル", "5", "□"],
        ["BOX-S", "保管用小箱", "12", "□"],
        ["CLN-01", "スキャナ清掃シート", "4", "□"],
        ["USB-64", "評価データ格納USB", "3", "□"],
        ["CARD-ID", "検証用IDカード", "15", "□"],
    ]
    table_bottom = draw_table(d, m, 535, [190, 510, 150, 130], 56, rows, aligns=["left", "left", "right", "center"])
    packing = (
        "梱包確認: □外箱破損なし  □緩衝材あり  □添付資料あり  □温度異常なし\n"
        "同梱資料: 納品書控え、検査成績書、初期設定手順書、返品連絡票\n"
        "備考: 外箱にへこみがある場合は写真を添付してください。受領後の保管場所は3F検証室A棚です。"
    )
    draw_multiline(d, (m, table_bottom + 42), packing, F["small"], 1010, 8, fill=(65, 65, 65))
    d.text((m, 1250), "受領印", font=F["h2"])
    d.rectangle((m, 1305, 300, 1525), outline=(130, 130, 130), width=2)
    d.text((360, 1260), "受領者記入欄", font=F["h2"])
    d.rectangle((360, 1310, 1120, 1525), outline=(130, 130, 130), width=2)
    d.text((385, 1335), "受領日: 2026/06/____    受領者: ____________________", font=F["small"])
    d.text((385, 1395), "不足・破損: □なし  □あり  内容: ____________________", font=F["small"])
    return img


def make_contract() -> Image.Image:
    img, d = clean_page()
    m = 82
    d.text((m, 78), "業務委託基本契約書", font=F["title"], fill=(25, 25, 25))
    d.text((m, 164), "契約番号: CT-2026-014    締結日: 2026/05/20", font=F["small"], fill=(50, 50, 50))
    body = (
        "株式会社サンプル商事(以下「甲」という。)と青山テック合同会社(以下「乙」という。)は、"
        "AI-OCR検証業務の委託に関し、次のとおり契約を締結する。\n"
        "第1条 乙は甲の指定する帳票画像を解析し、抽出結果および検証レポートを提出する。\n"
        "第2条 委託料は個別発注書に定める。支払条件は月末締め翌月末払いとする。\n"
        "第3条 甲および乙は、本契約に関連して知り得た秘密情報を第三者に開示しない。\n"
        "第4条 乙は解析対象データを本業務の目的以外に利用せず、検証完了後30日以内に作業用複製を削除する。\n"
        "第5条 成果物の検収期間は提出日から5営業日とし、甲は不備がある場合その内容を具体的に通知する。\n"
        "第6条 乙は月次で作業状況、処理件数、例外件数、改善提案を記載した報告書を提出する。\n"
        "第7条 甲が提供する帳票に個人情報が含まれる場合、甲は事前にマスキング方針を指定し、乙はその範囲で処理する。\n"
        "第8条 本契約の有効期間は2026年6月1日から2027年5月31日までとする。"
    )
    y = draw_multiline(d, (m, 245), body, F["small"], 1040, 11)
    d.line((m, y + 35, A4[0] - m, y + 35), fill=(180, 180, 180), width=1)
    d.text((m, y + 90), "甲", font=F["h2"])
    d.text((m + 70, y + 88), "株式会社サンプル商事\n東京都中央区架空1-2-3\n代表取締役 田中 一郎", font=F["small"])
    d.text((m, y + 260), "乙", font=F["h2"])
    d.text((m + 70, y + 258), "青山テック合同会社\n東京都港区見本4-5-6\n代表社員 佐藤 花子", font=F["small"])
    draw_stamp(d, (820, y + 160), "甲")
    draw_stamp(d, (820, y + 330), "乙")
    d.line((925, y + 178, 1120, y + 178), fill=(35, 35, 35), width=2)
    d.text((938, y + 133), "Tanaka", font=F["hand"], fill=(40, 40, 80))
    d.line((925, y + 348, 1120, y + 348), fill=(35, 35, 35), width=2)
    d.text((945, y + 304), "Sato", font=F["hand"], fill=(40, 40, 80))
    return img


def make_application_form() -> Image.Image:
    img, d = clean_page()
    m = 80
    d.text((m, 70), "取引先登録申請書", font=F["title"], fill=(42, 55, 75))
    d.text((m, 150), "受付番号: REG-2026-0007", font=F["small"])
    fields = [
        ("会社名", "青山テック合同会社"),
        ("所在地", "東京都港区見本4-5-6 サンプルビル8F"),
        ("代表者", "佐藤 花子"),
        ("法人番号", "0000-00-000000"),
        ("担当者", "佐藤 花子 / ソリューション事業部"),
        ("電話番号", "000-0000-0000"),
        ("取引区分", "☑ 業務委託    □ 物品購入    □ その他"),
        ("業務内容", "AI-OCR検証支援、帳票テンプレート作成、結果レビュー"),
        ("契約開始", "2026/06/01"),
        ("支払条件", "月末締め翌月末払い"),
        ("請求書送付先", "invoice@example.test"),
        ("与信限度額", "1,500,000円 / 初回3か月は都度確認"),
    ]
    y = 270
    for label, value in fields:
        d.rectangle((m, y, 340, y + 46), fill=(241, 244, 248), outline=(120, 130, 140))
        d.rectangle((340, y, 1120, y + 46), fill=(255, 255, 255), outline=(120, 130, 140))
        d.text((m + 18, y + 10), label, font=F["small"])
        d.text((360, y + 10), value, font=F["small"])
        y += 46
    d.text((m, y + 40), "提出書類・確認状況", font=F["h2"])
    checks = ["☑ 登記簿謄本", "☑ 反社チェック結果", "□ 口座確認書", "☑ NDA締結済"]
    for i, item in enumerate(checks):
        d.text((m + (i % 2) * 420, y + 92 + (i // 2) * 42), item, font=F["small"])
    d.text((m, y + 210), "社内メモ", font=F["h2"])
    d.rectangle((m, y + 260, 1120, y + 520), outline=(140, 140, 140), width=2)
    memo = (
        "2026/05/28 購買部確認済。初回与信限度額は1,500,000円。\n"
        "法務確認: NDA締結済、基本契約書ドラフトは第3条の秘密保持範囲を確認中。\n"
        "経理確認: 請求書はPDF添付とし、件名に発注番号を含める運用で合意。\n"
        "リスク評価: 小規模委託先のため月次進捗確認を行う。個人情報を含む帳票はマスキング後に共有する。"
    )
    draw_multiline(d, (m + 24, y + 285), memo, F["small"], 980, 8)
    draw_fake_qr(d, (910, 125, 1100, 315), seed=42)
    return img


def make_expense_report() -> Image.Image:
    img, d = clean_page(LANDSCAPE, (248, 249, 251))
    m = 55
    d.rectangle((0, 0, LANDSCAPE[0], 88), fill=(35, 55, 78))
    d.text((m, 24), "経費精算一覧 2026年5月", font=F["h2"], fill=(255, 255, 255))
    d.text((LANDSCAPE[0] - 380, 30), "部署: 開発管理部 / 申請者: 検証 太郎", font=F["small"], fill=(230, 235, 240))
    rows = [
        ["日付", "区分", "内容", "支払先", "金額", "承認"],
        ["05/07", "交通費", "顧客訪問 往復", "東京メトロ", "¥1,280", "済"],
        ["05/10", "会議費", "OCR検証打合せ", "サンプル会議室", "¥8,800", "済"],
        ["05/16", "消耗品", "スキャナ清掃用品", "架空EC", "¥4,560", "未"],
        ["05/21", "通信費", "検証用SIM", "見本モバイル", "¥3,300", "済"],
        ["05/26", "外注費", "帳票データ整備", "青山テック", "¥88,000", "未"],
    ]
    draw_table(d, m, 130, [140, 150, 430, 300, 150, 100], 58, rows, aligns=["left", "left", "left", "left", "right", "center"])
    d.rounded_rectangle((1210, 130, 1660, 490), radius=8, fill=(255, 255, 255), outline=(210, 215, 220))
    d.text((1240, 160), "月次サマリー", font=F["h2"])
    metrics = [("申請件数", "5件"), ("合計金額", "¥105,940"), ("未承認", "2件")]
    for i, (k, v) in enumerate(metrics):
        y = 220 + i * 78
        d.text((1250, y), k, font=F["small"], fill=(85, 90, 100))
        draw_right(d, (1600, y - 4), v, F["h2"], fill=(25, 25, 25))
    chart_x, chart_y = 190, 620
    d.text((m, chart_y - 55), "区分別金額", font=F["h2"])
    bars = [("交通費", 28), ("会議費", 92), ("消耗品", 48), ("通信費", 34), ("外注費", 360)]
    maxv = 360
    for i, (label, value) in enumerate(bars):
        y = chart_y + i * 70
        d.text((m, y + 8), label, font=F["small"])
        d.rectangle((chart_x, y, chart_x + 620, y + 38), fill=(235, 239, 244))
        d.rectangle((chart_x, y, chart_x + int(620 * value / maxv), y + 38), fill=(62, 124, 172))
        d.text((chart_x + 640, y + 8), f"¥{value * 1000:,}", font=F["small"])
    return img


def make_payment_notice() -> Image.Image:
    img, d = clean_page()
    m = 80
    d.text((m, 70), "支払通知書", font=F["title"], fill=(45, 45, 45))
    d.text((m, 155), "通知番号 PAY-2026-0089", font=F["small"])
    d.text((m, 225), "青山テック合同会社 御中", font=F["h2"])
    d.text((m, 285), "以下の請求について支払処理が完了しました。入金照合時は請求番号と発注番号を確認してください。", font=F["small"])
    rows = [
        ["請求番号", "発注番号", "支払日", "税抜額", "消費税", "支払額"],
        ["INV-2026-0524", "PO-2026-0198", "2026/06/28", "¥1,370,000", "¥137,000", "¥1,507,000"],
        ["CR-2026-0011", "PO-2026-0198", "2026/06/28", "-¥18,000", "-¥1,800", "-¥19,800"],
        ["ADJ-2026-0004", "内部調整", "2026/06/28", "¥18,000", "¥1,800", "¥19,800"],
    ]
    draw_table(d, m, 370, [200, 180, 170, 150, 150, 190], 54, rows, aligns=["left", "left", "left", "right", "right", "right"])
    d.rounded_rectangle((m, 640, 1120, 920), radius=5, fill=(246, 248, 250), outline=(160, 165, 170))
    bank = "振込元口座: サンプル銀行 本店 普通 1234567\n振込名義: カ)サンプルショウジ\n摘要: AI OCR KENSHO 202605"
    detail = (
        bank
        + "\n支払方法: 国内銀行振込  手数料: 当社負担  処理担当: 経理部 支払チーム\n"
        + "照合キー: INV-2026-0524 / PO-2026-0198 / PAY-2026-0089\n"
        + "連絡事項: 金額差異がある場合は支払日から5営業日以内に accounts@example.test へ連絡してください。"
    )
    draw_multiline(d, (m + 30, 670), detail, F["small"], 980, 10)
    d.text((m, 1010), "社内承認: 申請 2026/06/20 / 一次承認 2026/06/22 / 振込データ作成 2026/06/27", font=F["small"], fill=(70, 70, 70))
    draw_barcode(d, (m, 1100, 600, 1215), seed=77, label="PAY20260089")
    draw_stamp(d, (960, 1030), "支払済")
    return img


def make_shipping_label() -> Image.Image:
    img, d = clean_page((1280, 860))
    d.rectangle((28, 28, 1252, 832), outline=(20, 20, 20), width=5)
    d.text((60, 52), "SAMPLE EXPRESS", font=font(46, True), fill=(20, 20, 20))
    d.text((60, 120), "TRACKING: TRK-0000-260602", font=F["h2"])
    draw_barcode(d, (60, 180, 760, 335), seed=260602, label="TRK0000260602")
    draw_fake_qr(d, (1010, 70, 1190, 250), seed=260602)
    d.line((28, 370, 1252, 370), fill=(20, 20, 20), width=4)
    d.text((60, 405), "TO", font=F["h2"])
    d.text((135, 400), "株式会社サンプル商事  開発管理部\n〒000-0000 東京都中央区架空1-2-3\nTEL 000-0000-0000", font=F["body"])
    d.text((60, 590), "FROM", font=F["h2"])
    d.text((165, 585), "青山テック合同会社\n東京都港区見本4-5-6", font=F["body"])
    d.rectangle((870, 405, 1190, 710), outline=(20, 20, 20), width=3)
    draw_center(d, (1030, 492), "60", font(90, True), fill=(20, 20, 20))
    draw_center(d, (1030, 610), "常温", F["h1"], fill=(20, 20, 20))
    d.text((60, 760), "品名: 検証キット / 個数: 3 / 重量: 4.8kg", font=F["small"])
    return img


def make_business_card() -> Image.Image:
    img, d = clean_page((1050, 600), (252, 253, 255))
    d.rounded_rectangle((18, 18, 1032, 582), radius=18, outline=(55, 83, 115), width=4)
    d.rectangle((18, 18, 270, 582), fill=(55, 83, 115))
    d.text((58, 74), "Aoyama\nTech", font=font(42, True), fill=(255, 255, 255))
    d.text((340, 86), "青山テック合同会社", font=F["h2"], fill=(30, 30, 30))
    d.text((340, 178), "ソリューション事業部", font=F["small"], fill=(80, 80, 80))
    d.text((340, 225), "佐藤 花子", font=font(50, True), fill=(20, 20, 20))
    d.text((540, 245), "Hanako Sato", font=F["small"], fill=(100, 100, 100))
    contact = "〒000-0000 東京都港区見本4-5-6\nT 000-0000-0000   M 000-0000-0000\nhanako.sato@example.test\nhttps://example.test/aoyama-tech"
    draw_multiline(d, (340, 345), contact, F["small"], 650, 8)
    draw_fake_qr(d, (835, 70, 985, 220), seed=123)
    return img


def make_receipt() -> Image.Image:
    img, d = clean_page((640, 1640), (254, 254, 249))
    center_x = img.width // 2
    draw_center(d, (center_x, 70), "SAMPLE MART", font(38, True))
    draw_center(d, (center_x, 120), "東京都中央区架空1-2-3", F["small"])
    draw_center(d, (center_x, 152), "TEL 000-0000-0000", F["small"])
    d.line((35, 200, 605, 200), fill=(40, 40, 40), width=2)
    d.text((40, 235), "2026/05/26(火) 18:42  レジ:03", font=F["small"])
    items = [
        ("コピー用紙 A4", 598),
        ("黒ボールペン 0.5", 220),
        ("クリアファイル", 180),
        ("スキャナ清掃シート", 1280),
        ("USBメモリ 64GB", 1480),
        ("会議用コーヒー", 980),
        ("付箋紙 75mm", 320),
        ("梱包テープ", 260),
        ("アルカリ電池 単3", 480),
        ("ノート A5 方眼", 420),
        ("宅配伝票控え", 110),
        ("ゼムクリップ", 150),
    ]
    y = 310
    for name, price in items:
        d.text((45, y), name, font=F["small"])
        draw_right(d, (590, y), f"¥{price:,}", F["small"])
        y += 42
    d.line((35, y + 12, 605, y + 12), fill=(40, 40, 40), width=2)
    y += 55
    subtotal = sum(v for _, v in items)
    for key, value in [("小計", subtotal), ("消費税10%", int(subtotal * 0.1)), ("合計", int(subtotal * 1.1))]:
        d.text((45, y), key, font=F["body"] if key == "合計" else F["small"])
        draw_right(d, (590, y - 4), f"¥{value:,}", F["body"] if key == "合計" else F["small"])
        y += 55
    d.text((45, y + 35), "支払: 会社カード **** 0000", font=F["small"])
    d.text((45, y + 80), "適格請求書発行事業者 T0000000000000", font=F["tiny"])
    draw_barcode(d, (70, y + 145, 570, y + 250), seed=555, label="0526031842")
    draw_center(d, (center_x, y + 315), "領収書", F["h2"])
    draw_center(d, (center_x, y + 365), "AI解析テスト用架空レシート", F["tiny"], fill=(90, 90, 90))
    return img


def make_meeting_minutes() -> Image.Image:
    img, d = clean_page()
    m = 80
    d.text((m, 70), "会議メモ", font=F["title"], fill=(45, 45, 65))
    d.text((m, 155), "件名: キャプチャAI解析テスト計画    日時: 2026/05/30 15:00", font=F["small"])
    d.text((m, 220), "参加者: 検証 太郎 / 佐藤 花子 / 鈴木 次郎", font=F["small"])
    d.line((m, 285, 1140, 285), fill=(170, 170, 170), width=2)
    rows = [
        ["観点", "対象画像", "確認する抽出項目", "担当"],
        ["帳票", "請求書/発注書/納品書", "番号、日付、金額、相手先、明細行", "検証"],
        ["スキャン", "FAX風/低コントラスト/影", "読取可否、誤読箇所、補正要否", "佐藤"],
        ["現物", "箱ラベル/棚札/資産タグ", "ラベル文字、バーコード領域、ロット番号", "鈴木"],
    ]
    y = draw_table(d, m, 325, [160, 280, 430, 130], 48, rows, ft=F["tiny"], aligns=["left", "left", "left", "left"])
    sections = [
        ("決定事項", [
            "請求書・納品書・レシート・現物ラベルを対象にする。デジタル文書だけでなく、スマホ撮影風とスキャン劣化も必ず含める。",
            "抽出項目は番号、日付、金額、相手先、状態を優先し、次段階で明細行・備考欄・承認欄を追加評価する。",
            "評価時は画像単位で成功/失敗だけを記録せず、誤読した語、見落とした領域、推定理由を残す。",
        ]),
        ("TODO", [
            "低照度写真、斜め撮影、グレア、影、折れ目、重なりの失敗率を確認する。",
            "UIアップロードの複数ファイル動作を検証し、manifest.json の期待値と照合する。",
            "誤読しやすい手書きメモ、押印、細い罫線、淡い背景色のパターンを追加する。",
            "抽出結果の信頼度が低い場合に、根拠領域を赤枠で示せるか確認する。",
        ]),
        ("リスク・保留", [
            "押印・罫線・影が文字認識に干渉する可能性がある。特に契約書の署名欄は個別に確認する。",
            "バーコードやQR風パターンは視覚テスト用であり、機械可読コードとしての読取保証はしない。",
            "架空データであっても、実運用の個人情報を混ぜないルールをREADMEに明記する。",
        ]),
    ]
    y += 45
    for title, bullets in sections:
        d.text((m, y), title, font=F["h2"], fill=(40, 65, 90))
        y += 52
        for item in bullets:
            y = draw_multiline(d, (m + 30, y), "・" + item, F["small"], 980, 6)
            y += 10
        y += 18
    d.rectangle((m, 1390, 1120, 1510), outline=(170, 170, 170), width=2)
    d.text((m + 24, 1418), "次回アクション", font=F["h2"], fill=(40, 65, 90))
    d.text((m + 250, 1425), "2026/06/03 10:00 までに初回評価30枚を実行し、失敗ケースを上位5件に整理する。", font=F["small"])
    d.text((m, 1575), "メモ: この資料は架空データです。", font=F["small"], fill=(100, 100, 100))
    return img


def make_dashboard() -> Image.Image:
    img, d = clean_page((1600, 1000), (244, 246, 248))
    d.rectangle((0, 0, 1600, 72), fill=(32, 43, 57))
    d.text((32, 20), "Capture Analysis Console", font=F["body"], fill=(255, 255, 255))
    d.text((1320, 22), "2026-05-30 19:30", font=F["small"], fill=(220, 225, 230))
    cards = [
        ("処理件数", "1,284", (68, 130, 190)),
        ("未確認", "37", (188, 96, 72)),
        ("平均信頼度", "91.6%", (70, 145, 115)),
        ("例外率", "2.8%", (145, 110, 185)),
    ]
    for i, (k, v, col) in enumerate(cards):
        x = 42 + i * 380
        d.rounded_rectangle((x, 110, x + 335, 250), radius=10, fill=(255, 255, 255), outline=(220, 225, 230))
        d.text((x + 28, 136), k, font=F["small"], fill=(80, 90, 100))
        d.text((x + 28, 176), v, font=font(48, True), fill=col)
    d.rounded_rectangle((42, 300, 1010, 905), radius=10, fill=(255, 255, 255), outline=(220, 225, 230))
    d.text((72, 330), "帳票種別別 推移", font=F["h2"])
    base_y = 830
    d.line((100, 390, 100, base_y), fill=(200, 205, 210), width=2)
    d.line((100, base_y, 960, base_y), fill=(200, 205, 210), width=2)
    colors = [(62, 124, 172), (72, 154, 118), (204, 135, 62)]
    for series in range(3):
        pts = []
        for i in range(10):
            x = 120 + i * 90
            val = 110 + 45 * series + 35 * math.sin(i * 0.8 + series)
            y = int(base_y - val * 2.0)
            pts.append((x, y))
        d.line(pts, fill=colors[series], width=5)
        for p in pts:
            d.ellipse((p[0] - 5, p[1] - 5, p[0] + 5, p[1] + 5), fill=colors[series])
    d.rounded_rectangle((1050, 300, 1555, 905), radius=10, fill=(255, 255, 255), outline=(220, 225, 230))
    d.text((1080, 330), "直近エラー", font=F["h2"])
    rows = [
        ["時刻", "ファイル", "理由"],
        ["19:21", "scan_014.jpg", "低コントラスト"],
        ["19:16", "label_033.jpg", "一部欠落"],
        ["19:08", "receipt_088.jpg", "傾き過大"],
        ["18:55", "po_002.png", "対象項目なし"],
    ]
    draw_table(d, 1080, 390, [90, 190, 185], 58, rows, ft=F["tiny"], aligns=["left", "left", "left"])
    return img


def make_handwritten_order_note() -> Image.Image:
    img, d = clean_page((1000, 1350), (255, 253, 224))
    for y in range(90, img.height, 56):
        d.line((50, y, 950, y), fill=(218, 210, 165), width=1)
    d.line((110, 30, 110, 1320), fill=(225, 160, 160), width=2)
    d.text((145, 80), "5/29 追加発注メモ", font=F["hand_jp_large"], fill=(35, 45, 80))
    lines = [
        "・ラベル用紙 30冊",
        "・バーコードリーダー 2台",
        "・納期: 6/7 まで",
        "・見積番号 EST-260529 を参照",
        "・配送先は3F検証室A棚",
        "・請求書にはPO番号を入れる",
        "・初期設定手順書も同梱",
        "・予備ラベルは青箱に保管",
        "・到着後に数量を再確認",
        "・承認: 鈴木",
    ]
    y = 180
    for line in lines:
        d.text((150 + RNG.randint(-6, 8), y + RNG.randint(-3, 4)), line, font=F["hand_jp"], fill=(30, 50, 110))
        y += 74
    d.text((690, 1130), "Suzuki", font=F["hand"], fill=(30, 50, 110))
    return img


def scan_effect(
    doc: Image.Image,
    angle: float = 0,
    grayscale: bool = True,
    noise: float = 6,
    contrast: float = 1.0,
    brightness: float = 1.0,
    blur: float = 0.0,
    fax: bool = False,
    shadow: bool = False,
) -> Image.Image:
    img = doc.convert("RGB")
    if grayscale:
        img = ImageOps.grayscale(img).convert("RGB")
    img = ImageEnhance.Contrast(img).enhance(contrast)
    img = ImageEnhance.Brightness(img).enhance(brightness)
    if fax:
        l = ImageOps.grayscale(img)
        arr = np.asarray(l).astype(np.uint8)
        arr = np.where(arr > 185, 255, np.where(arr < 120, 0, arr))
        for y in range(0, arr.shape[0], 11):
            arr[y : y + 1, :] = np.clip(arr[y : y + 1, :] - 35, 0, 255)
        img = Image.fromarray(arr, "L").convert("RGB")
    if shadow:
        shade = Image.new("L", img.size, 255)
        sd = ImageDraw.Draw(shade)
        sd.rectangle((0, int(img.height * 0.72), img.width, img.height), fill=205)
        shade = shade.filter(ImageFilter.GaussianBlur(90))
        arr = np.asarray(img).astype(np.float32)
        s = np.asarray(shade).astype(np.float32)[:, :, None] / 255.0
        img = Image.fromarray(np.clip(arr * s, 0, 255).astype(np.uint8), "RGB")
    if noise:
        img = add_noise(img, noise)
    if blur:
        img = img.filter(ImageFilter.GaussianBlur(blur))
    if angle:
        img = img.rotate(angle, expand=True, fillcolor=(247, 247, 244), resample=Image.Resampling.BICUBIC)
    out = Image.new("RGB", A4 if doc.height >= doc.width else LANDSCAPE, (247, 247, 244))
    scale = min((out.width - 80) / img.width, (out.height - 80) / img.height, 1.0)
    if scale != 1.0:
        img = img.resize((int(img.width * scale), int(img.height * scale)), Image.Resampling.LANCZOS)
    out.paste(img, ((out.width - img.width) // 2, (out.height - img.height) // 2))
    d = ImageDraw.Draw(out)
    for _ in range(160):
        x = RNG.randrange(0, out.width)
        y = RNG.randrange(0, out.height)
        c = RNG.randrange(145, 225)
        d.ellipse((x, y, x + RNG.randrange(1, 4), y + RNG.randrange(1, 4)), fill=(c, c, c))
    return out


def fax_contract(doc: Image.Image) -> Image.Image:
    img = scan_effect(doc, angle=-0.6, grayscale=True, noise=13, contrast=1.55, brightness=1.08, blur=0.25, fax=True)
    d = ImageDraw.Draw(img)
    for y in range(0, img.height, 38):
        d.line((0, y, img.width, y), fill=(210, 210, 210), width=1)
    return img


def flatbed_multi_scan(invoice: Image.Image, receipt: Image.Image, card: Image.Image) -> Image.Image:
    base = Image.new("RGB", (1600, 1150), (232, 234, 236))
    add_shadow(base.convert("RGBA"), (0, 0, 0, 0))
    inv = invoice.resize((620, 877), Image.Resampling.LANCZOS).rotate(-2.3, expand=True, fillcolor=(255, 255, 255))
    rec = receipt.resize((310, 790), Image.Resampling.LANCZOS).rotate(3.6, expand=True, fillcolor=(254, 254, 249))
    bc = card.resize((470, 269), Image.Resampling.LANCZOS).rotate(1.5, expand=True, fillcolor=(252, 253, 255))
    base.paste(inv, (95, 120))
    base.paste(rec, (880, 80))
    base.paste(bc, (870, 820))
    base = scan_effect(base, angle=0, grayscale=True, noise=5, contrast=1.08, brightness=1.03, blur=0.2)
    return base


def texture(size: tuple[int, int], base_color: tuple[int, int, int], variance: int = 10) -> Image.Image:
    arr = np.zeros((size[1], size[0], 3), dtype=np.int16)
    arr[:, :, :] = np.array(base_color, dtype=np.int16)
    arr += NP_RNG.normal(0, variance, arr.shape).astype(np.int16)
    return Image.fromarray(np.clip(arr, 0, 255).astype(np.uint8), "RGB")


def desk_background(size=(1800, 1300)) -> Image.Image:
    img = texture(size, (154, 131, 100), 8)
    d = ImageDraw.Draw(img)
    for y in range(-40, size[1], 85):
        d.line((0, y, size[0], y + RNG.randint(-15, 18)), fill=(135, 110, 78), width=3)
    for _ in range(65):
        x = RNG.randrange(0, size[0])
        d.line((x, 0, x + RNG.randint(-20, 20), size[1]), fill=(165, 143, 108), width=1)
    return img


def counter_background(size=(1500, 1100)) -> Image.Image:
    img = texture(size, (184, 186, 183), 12)
    d = ImageDraw.Draw(img)
    for _ in range(120):
        x, y = RNG.randrange(size[0]), RNG.randrange(size[1])
        c = RNG.randrange(145, 215)
        d.ellipse((x, y, x + 2, y + 2), fill=(c, c, c))
    return img


def cardboard_background(size=(1800, 1250)) -> Image.Image:
    img = texture(size, (183, 147, 96), 10)
    d = ImageDraw.Draw(img)
    d.line((0, 250, size[0], 230), fill=(150, 112, 70), width=5)
    d.line((900, 0, 880, size[1]), fill=(150, 112, 70), width=5)
    d.rectangle((690, 0, 790, size[1]), fill=(205, 176, 125))
    d.rectangle((690, 0, 790, size[1]), outline=(170, 135, 90), width=2)
    return img


def find_coeffs(pa: Sequence[tuple[float, float]], pb: Sequence[tuple[float, float]]) -> list[float]:
    matrix = []
    for p1, p2 in zip(pa, pb):
        matrix.append([p1[0], p1[1], 1, 0, 0, 0, -p2[0] * p1[0], -p2[0] * p1[1]])
        matrix.append([0, 0, 0, p1[0], p1[1], 1, -p2[1] * p1[0], -p2[1] * p1[1]])
    a = np.matrix(matrix, dtype=float)
    b = np.array(pb).reshape(8)
    res = np.linalg.solve(a, b)
    return np.array(res).reshape(8).tolist()


def perspective_paste(base: Image.Image, overlay: Image.Image, quad: Sequence[tuple[int, int]], shadow: bool = True) -> Image.Image:
    base = base.convert("RGBA")
    overlay_rgba = overlay.convert("RGBA")
    src = [(0, 0), (overlay.width, 0), (overlay.width, overlay.height), (0, overlay.height)]
    coeffs = find_coeffs(quad, src)
    mask = Image.new("L", overlay.size, 255)
    warped_mask = mask.transform(base.size, Image.Transform.PERSPECTIVE, coeffs, Image.Resampling.BICUBIC, fillcolor=0)
    if shadow:
        sh = Image.new("RGBA", base.size, (0, 0, 0, 0))
        sh.putalpha(warped_mask.filter(ImageFilter.GaussianBlur(22)).point(lambda v: int(v * 0.34)))
        sh = ImageChops_offset(sh, 18, 20)
        base.alpha_composite(sh)
    warped = overlay_rgba.transform(base.size, Image.Transform.PERSPECTIVE, coeffs, Image.Resampling.BICUBIC, fillcolor=(0, 0, 0, 0))
    base.alpha_composite(warped)
    return base.convert("RGB")


def ImageChops_offset(img: Image.Image, xoffset: int, yoffset: int) -> Image.Image:
    arr = np.asarray(img)
    out = np.zeros_like(arr)
    h, w = arr.shape[:2]
    src_x0 = max(0, -xoffset)
    src_y0 = max(0, -yoffset)
    dst_x0 = max(0, xoffset)
    dst_y0 = max(0, yoffset)
    copy_w = w - abs(xoffset)
    copy_h = h - abs(yoffset)
    if copy_w > 0 and copy_h > 0:
        out[dst_y0 : dst_y0 + copy_h, dst_x0 : dst_x0 + copy_w] = arr[src_y0 : src_y0 + copy_h, src_x0 : src_x0 + copy_w]
    return Image.fromarray(out, img.mode)


def draw_pen(img: Image.Image, xy: tuple[int, int], angle: float = -24) -> None:
    pen = Image.new("RGBA", (520, 72), (0, 0, 0, 0))
    pd = ImageDraw.Draw(pen)
    pd.rounded_rectangle((20, 22, 430, 48), radius=12, fill=(35, 42, 54), outline=(10, 10, 10))
    pd.rectangle((345, 18, 390, 52), fill=(185, 190, 196))
    pd.polygon([(430, 22), (505, 35), (430, 48)], fill=(55, 55, 55))
    pen = pen.rotate(angle, expand=True, resample=Image.Resampling.BICUBIC)
    img.paste(pen, xy, pen)


def photo_invoice_on_desk(invoice: Image.Image) -> Image.Image:
    bg = desk_background()
    inv = invoice.resize((760, 1075), Image.Resampling.LANCZOS)
    quad = [(480, 95), (1295, 205), (1155, 1235), (335, 1055)]
    img = perspective_paste(bg, inv, quad)
    d = ImageDraw.Draw(img, "RGBA")
    draw_pen(img, (1050, 870), -18)
    d.ellipse((125, 820, 330, 1015), fill=(70, 70, 70, 120))
    d.ellipse((145, 835, 305, 990), fill=(245, 245, 236, 255), outline=(120, 120, 110), width=4)
    d.ellipse((178, 870, 270, 955), fill=(92, 66, 48, 255))
    return add_noise(img, 3.5).filter(ImageFilter.GaussianBlur(0.25))


def photo_receipt_on_counter(receipt: Image.Image) -> Image.Image:
    bg = counter_background()
    rec = receipt.resize((385, 985), Image.Resampling.LANCZOS).convert("RGB")
    rd = ImageDraw.Draw(rec, "RGBA")
    for y in [210, 520, 750]:
        rd.line((15, y, rec.width - 20, y + RNG.randint(-18, 18)), fill=(120, 120, 120, 55), width=5)
    rec = ImageEnhance.Brightness(rec).enhance(0.98)
    quad = [(560, 70), (930, 95), (1020, 1040), (455, 1005)]
    img = perspective_paste(bg, rec, quad)
    d = ImageDraw.Draw(img, "RGBA")
    d.rectangle((0, 0, 1500, 1100), fill=(10, 10, 10, 12))
    d.ellipse((860, 0, 1430, 360), fill=(255, 255, 255, 38))
    return add_noise(img, 7).filter(ImageFilter.GaussianBlur(0.35))


def photo_shipping_box_label(label: Image.Image) -> Image.Image:
    bg = cardboard_background()
    lab = label.resize((790, 530), Image.Resampling.LANCZOS)
    quad = [(575, 330), (1420, 245), (1490, 820), (620, 920)]
    img = perspective_paste(bg, lab, quad)
    d = ImageDraw.Draw(img, "RGBA")
    d.rectangle((0, 232, 1800, 274), fill=(122, 92, 58, 70))
    d.rectangle((685, 0, 800, 1250), fill=(220, 190, 145, 85))
    d.text((120, 920), "FRAGILE", font=font(70, True), fill=(95, 55, 35, 150))
    return add_noise(img, 5).filter(ImageFilter.GaussianBlur(0.22))


def photo_business_card_on_notebook(card: Image.Image) -> Image.Image:
    bg = texture((1500, 1050), (238, 235, 218), 7)
    d = ImageDraw.Draw(bg)
    for y in range(90, 980, 55):
        d.line((80, y, 1420, y), fill=(190, 205, 218), width=2)
    d.line((205, 50, 205, 1010), fill=(225, 170, 170), width=2)
    card_small = card.resize((610, 349), Image.Resampling.LANCZOS)
    quad = [(485, 290), (1155, 240), (1185, 650), (500, 700)]
    img = perspective_paste(bg, card_small, quad)
    d = ImageDraw.Draw(img, "RGBA")
    draw_pen(img, (940, 670), -28)
    return add_noise(img, 4)


def photo_inventory_shelf_tag() -> Image.Image:
    img = texture((1600, 1050), (118, 123, 128), 8)
    d = ImageDraw.Draw(img)
    for y in [255, 600, 880]:
        d.rectangle((0, y, 1600, y + 42), fill=(83, 88, 92))
        d.rectangle((0, y + 42, 1600, y + 64), fill=(55, 58, 62))
    colors = [(208, 190, 150), (192, 166, 118), (215, 198, 160)]
    for i in range(9):
        x = 70 + i * 165
        y = 95 if i < 5 else 430
        d.rectangle((x, y, x + 130, y + 145), fill=colors[i % 3], outline=(115, 92, 60), width=2)
        d.text((x + 14, y + 52), f"BOX-{i+1:02d}", font=F["small"], fill=(90, 65, 40))
    tag = Image.new("RGB", (610, 230), (255, 255, 250))
    td = ImageDraw.Draw(tag)
    td.ink = 0
    td.rectangle((0, 0, 610, 230), outline=(20, 20, 20), width=3)
    td.text((25, 22), "棚札 A-03-12", font=F["h2"])
    td.text((25, 78), "OCR-KIT-A / 在庫 24 / 最終入庫 2026-05-28", font=F["small"])
    draw_barcode(td, (25, 130, 425, 205), seed=312, label="A0312OCRKITA")
    td.text((455, 136), "要補充\n6/10", font=F["body"], fill=(150, 35, 35))
    quad = [(480, 632), (1125, 640), (1120, 850), (470, 840)]
    img = perspective_paste(img, tag, quad, shadow=False)
    return add_noise(img, 6).filter(ImageFilter.GaussianBlur(0.2))


def photo_whiteboard() -> Image.Image:
    img = texture((1650, 1100), (222, 224, 222), 5)
    board = Image.new("RGB", (1350, 790), (248, 250, 248))
    d = ImageDraw.Draw(board)
    d.rectangle((0, 0, 1349, 789), outline=(155, 160, 162), width=12)
    d.text((55, 55), "Capture AI テスト観点", font=font(46, True), fill=(25, 60, 105))
    items = [
        "1. 請求書: 金額/日付/支払先",
        "2. 納品書: SKU/数量/配送番号",
        "3. 写真: 影・傾き・一部欠落",
        "4. 現物: 棚札/箱ラベル/資産タグ",
    ]
    y = 150
    for item in items:
        d.text((90, y), item, font=F["hand_jp"], fill=(35, 55, 95))
        y += 72
    d.rounded_rectangle((900, 170, 1230, 410), radius=7, fill=(255, 245, 140), outline=(215, 205, 100))
    d.text((928, 205), "TODO\n低照度写真を追加\nOCR結果を比較", font=F["hand_jp"], fill=(35, 35, 35))
    d.line((70, 535, 1220, 535), fill=(200, 205, 210), width=2)
    d.text((90, 575), "次回: 2026/06/03 10:00", font=F["hand_jp"], fill=(140, 45, 45))
    quad = [(145, 95), (1510, 60), (1440, 935), (205, 1000)]
    img = perspective_paste(img, board, quad, shadow=True)
    return add_noise(img, 5).filter(ImageFilter.GaussianBlur(0.3))


def photo_control_panel() -> Image.Image:
    img = texture((1500, 1050), (158, 166, 170), 6)
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((190, 130, 1310, 910), radius=18, fill=(182, 190, 194), outline=(95, 100, 105), width=5)
    for i, (label, color) in enumerate([("POWER", (45, 160, 80)), ("WARN", (220, 170, 45)), ("ERROR", (190, 40, 40))]):
        x = 330 + i * 240
        d.ellipse((x, 260, x + 95, 355), fill=color, outline=(60, 60, 60), width=4)
        d.text((x + 4, 380), label, font=F["small"], fill=(40, 40, 40))
    tag = Image.new("RGB", (520, 230), (255, 255, 247))
    td = ImageDraw.Draw(tag)
    td.ink = 0
    td.rectangle((0, 0, 520, 230), outline=(20, 20, 20), width=2)
    td.text((24, 22), "資産管理ラベル", font=F["h2"])
    td.text((24, 76), "ASSET-ID: EQ-2026-0042\n設置場所: 3F検証室\n点検期限: 2026/09/30", font=F["small"])
    draw_barcode(td, (24, 155, 360, 215), seed=42, label="EQ20260042")
    quad = [(760, 565), (1210, 535), (1220, 760), (760, 785)]
    img = perspective_paste(img, tag, quad)
    d = ImageDraw.Draw(img, "RGBA")
    d.ellipse((190, 130, 1310, 530), fill=(255, 255, 255, 22))
    return add_noise(img, 4).filter(ImageFilter.GaussianBlur(0.25))


def photo_product_lot_label() -> Image.Image:
    img = cardboard_background((1600, 1050))
    label = Image.new("RGB", (780, 440), (255, 255, 252))
    d = ImageDraw.Draw(label)
    d.ink = 0
    d.rectangle((0, 0, 780, 440), outline=(20, 20, 20), width=4)
    d.text((35, 30), "LOT / EXPIRY LABEL", font=font(38, True))
    d.text((35, 100), "製品名: OCR検証キット A", font=F["body"])
    d.text((35, 150), "LOT: L260530-A17", font=F["h2"])
    d.text((35, 210), "EXP: 2027-05-31", font=F["h2"])
    d.text((35, 280), "数量: 24 pcs   保管: 室温", font=F["body"])
    draw_fake_qr(d, (590, 45, 735, 190), seed=260530)
    draw_barcode(d, (35, 340, 510, 410), seed=1717, label="L260530A17")
    quad = [(445, 305), (1220, 275), (1250, 730), (465, 790)]
    img = perspective_paste(img, label, quad)
    d = ImageDraw.Draw(img, "RGBA")
    d.text((80, 120), "THIS SIDE UP", font=font(58, True), fill=(105, 62, 35, 130))
    return add_noise(img, 5)


def photo_stack_partial(invoice: Image.Image, delivery: Image.Image, contract: Image.Image) -> Image.Image:
    bg = desk_background((1800, 1300))
    stack = [
        (contract.resize((660, 934), Image.Resampling.LANCZOS), [(530, 95), (1250, 130), (1180, 1005), (450, 930)]),
        (delivery.resize((660, 934), Image.Resampling.LANCZOS), [(465, 150), (1180, 185), (1135, 1080), (390, 1000)]),
        (invoice.resize((680, 962), Image.Resampling.LANCZOS), [(390, 205), (1105, 275), (1035, 1160), (285, 1030)]),
    ]
    img = bg
    for doc, quad in stack:
        img = perspective_paste(img, doc, quad)
    crop = img.crop((190, 80, 1550, 1160))
    return add_noise(crop, 5).filter(ImageFilter.GaussianBlur(0.18))


def photo_glare_contract(contract: Image.Image) -> Image.Image:
    bg = counter_background((1700, 1200))
    doc = contract.resize((760, 1075), Image.Resampling.LANCZOS)
    img = perspective_paste(bg, doc, [(520, 55), (1290, 130), (1230, 1130), (410, 1060)])
    d = ImageDraw.Draw(img, "RGBA")
    d.ellipse((760, 350, 1460, 760), fill=(255, 255, 255, 90))
    d.polygon([(1000, 0), (1250, 0), (680, 1200), (420, 1200)], fill=(255, 255, 255, 45))
    d.rectangle((0, 0, 1700, 1200), fill=(0, 0, 0, 10))
    return add_noise(img, 8).filter(ImageFilter.GaussianBlur(0.45))


def make_contact_sheet(items: Sequence[dict]) -> None:
    thumb_w, thumb_h = 260, 190
    label_h = 52
    cols = 5
    rows = math.ceil(len(items) / cols)
    sheet = Image.new("RGB", (cols * thumb_w, rows * (thumb_h + label_h)), (245, 246, 248))
    d = ImageDraw.Draw(sheet)
    for idx, item in enumerate(items):
        path = OUT_DIR / item["relative_path"]
        img = Image.open(path).convert("RGB")
        img.thumbnail((thumb_w - 16, thumb_h - 16), Image.Resampling.LANCZOS)
        x = (idx % cols) * thumb_w
        y = (idx // cols) * (thumb_h + label_h)
        sheet.paste(img, (x + (thumb_w - img.width) // 2, y + 8))
        d.rectangle((x, y, x + thumb_w - 1, y + thumb_h + label_h - 1), outline=(210, 215, 220))
        d.text((x + 8, y + thumb_h + 4), path.name[:32], font=F["tiny"], fill=(30, 30, 30))
        d.text((x + 8, y + thumb_h + 25), item["category"], font=F["tiny"], fill=(80, 80, 80))
    save_image(sheet, OUT_DIR / "contact_sheet.jpg")


def register(
    items: list[dict],
    path: Path,
    category: str,
    title: str,
    expected_fields: dict,
    difficulty_tags: Iterable[str],
    source: str = "synthetic_generated",
) -> None:
    rel = path.relative_to(OUT_DIR).as_posix()
    items.append(
        {
            "relative_path": rel,
            "category": category,
            "title": title,
            "source": source,
            "difficulty_tags": list(difficulty_tags),
            "expected_fields": expected_fields,
        }
    )


def main() -> None:
    dirs = ensure_dirs()
    items: list[dict] = []

    docs = {
        "invoice": make_invoice(),
        "purchase_order": make_purchase_order(),
        "delivery_note": make_delivery_note(),
        "contract": make_contract(),
        "application": make_application_form(),
        "expense": make_expense_report(),
        "payment": make_payment_notice(),
        "shipping": make_shipping_label(),
        "business_card": make_business_card(),
        "receipt": make_receipt(),
        "meeting": make_meeting_minutes(),
        "dashboard": make_dashboard(),
        "hand_note": make_handwritten_order_note(),
    }

    digital_specs = [
        ("invoice", "digital_invoice_jp.png", "請求書のクリーン画像", {"invoice_no": "INV-2026-0524", "total": "¥1,507,000"}),
        ("purchase_order", "digital_purchase_order_jp.png", "発注書のクリーン画像", {"po_no": "PO-2026-0198", "total": "¥448,600"}),
        ("delivery_note", "digital_delivery_note_jp.png", "納品書のクリーン画像", {"delivery_no": "DN-2026-0602", "tracking_no": "TRK-0000-260602"}),
        ("contract", "digital_contract_signature_jp.png", "署名・押印付き契約書", {"contract_no": "CT-2026-014", "date": "2026/05/20"}),
        ("application", "digital_application_form_jp.png", "取引先登録申請書", {"registration_no": "REG-2026-0007", "company": "青山テック合同会社"}),
        ("expense", "digital_expense_report_table.png", "経費精算表とチャート", {"month": "2026年5月", "total": "¥105,940"}),
        ("payment", "digital_payment_notice_jp.png", "支払通知書", {"notice_no": "PAY-2026-0089", "paid_amount": "¥1,507,000"}),
        ("shipping", "digital_shipping_label_barcode.png", "配送ラベル", {"tracking_no": "TRK-0000-260602", "service": "SAMPLE EXPRESS"}),
        ("business_card", "digital_business_card_jp.png", "名刺", {"name": "佐藤 花子", "email": "hanako.sato@example.test"}),
        ("receipt", "digital_pos_receipt_thermal.png", "POSレシート", {"store": "SAMPLE MART", "total": "¥7,125"}),
        ("meeting", "digital_meeting_minutes.png", "会議メモ", {"date": "2026/05/30", "topic": "キャプチャAI解析テスト計画"}),
        ("dashboard", "digital_dashboard_screenshot.png", "業務ダッシュボード画面", {"metric": "平均信頼度", "value": "91.6%"}),
    ]
    for key, filename, title, fields in digital_specs:
        path = dirs["digital"] / filename
        save_image(docs[key], path)
        register(items, path, "digital_document", title, fields, ["clean", "computer_rendered"])

    scan_specs = [
        ("invoice", "scan_invoice_skew_noise.jpg", "斜めスキャンの請求書", {"invoice_no": "INV-2026-0524"}, dict(angle=-2.4, noise=10, contrast=1.08, brightness=1.02)),
        ("purchase_order", "scan_purchase_order_low_contrast.jpg", "低コントラストの発注書", {"po_no": "PO-2026-0198"}, dict(angle=1.1, noise=8, contrast=0.72, brightness=1.15, blur=0.25)),
        ("contract", "scan_contract_fax_artifacts.jpg", "FAX風ノイズ付き契約書", {"contract_no": "CT-2026-014"}, None),
        ("application", "scan_application_form_shadow.jpg", "下部に影がある申請書スキャン", {"registration_no": "REG-2026-0007"}, dict(angle=0.7, noise=7, contrast=0.9, brightness=0.98, shadow=True)),
        ("receipt", "scan_receipt_faded_thermal.jpg", "退色した感熱紙レシート", {"store": "SAMPLE MART"}, dict(angle=-1.6, noise=15, contrast=0.62, brightness=1.22, blur=0.35)),
        ("hand_note", "scan_handwritten_order_note.jpg", "手書き発注メモのスキャン", {"estimate_no": "EST-260529"}, dict(angle=2.8, noise=9, contrast=0.92, brightness=1.05, blur=0.15)),
        ("delivery_note", "scan_delivery_note_stamp.jpg", "納品書スキャン", {"delivery_no": "DN-2026-0602"}, dict(angle=-0.9, noise=7, contrast=1.02, brightness=1.0)),
    ]
    for key, filename, title, fields, kwargs in scan_specs:
        img = fax_contract(docs[key]) if kwargs is None else scan_effect(docs[key], **kwargs)
        path = dirs["scans"] / filename
        save_image(img, path)
        tags = ["scan_like", "grayscale", "noise"]
        if "faded" in filename or "low_contrast" in filename:
            tags.append("low_contrast")
        if "shadow" in filename:
            tags.append("shadow")
        register(items, path, "scanned_image", title, fields, tags)

    multi_path = dirs["scans"] / "scan_multi_document_flatbed.jpg"
    save_image(flatbed_multi_scan(docs["invoice"], docs["receipt"], docs["business_card"]), multi_path)
    register(
        items,
        multi_path,
        "scanned_image",
        "複数文書を同時に置いたフラットベッドスキャン",
        {"invoice_no": "INV-2026-0524", "store": "SAMPLE MART", "name": "佐藤 花子"},
        ["multi_document", "scan_like", "rotation"],
    )

    photo_outputs = [
        ("photo_invoice_on_desk_perspective.jpg", photo_invoice_on_desk(docs["invoice"]), "机上で斜め撮影した請求書", {"invoice_no": "INV-2026-0524"}, ["perspective", "desk", "shadow"]),
        ("photo_receipt_on_counter_crumpled.jpg", photo_receipt_on_counter(docs["receipt"]), "カウンター上の折れたレシート", {"store": "SAMPLE MART"}, ["perspective", "crease", "glare"]),
        ("photo_shipping_box_label.jpg", photo_shipping_box_label(docs["shipping"]), "段ボール箱に貼られた配送ラベル", {"tracking_no": "TRK-0000-260602"}, ["physical_object", "barcode", "box"]),
        ("photo_business_card_on_notebook.jpg", photo_business_card_on_notebook(docs["business_card"]), "ノート上の名刺", {"name": "佐藤 花子"}, ["physical_object", "perspective", "desk"]),
        ("photo_inventory_shelf_tag.jpg", photo_inventory_shelf_tag(), "倉庫棚札と在庫箱", {"shelf": "A-03-12", "sku": "OCR-KIT-A"}, ["physical_object", "shelf_tag", "warehouse"]),
        ("photo_whiteboard_action_items.jpg", photo_whiteboard(), "会議室ホワイトボード", {"date": "2026/06/03", "topic": "Capture AI テスト観点"}, ["physical_object", "whiteboard", "handwriting"]),
        ("photo_control_panel_asset_tag.jpg", photo_control_panel(), "機器パネルと資産管理ラベル", {"asset_id": "EQ-2026-0042"}, ["physical_object", "asset_tag", "metal_reflection"]),
        ("photo_product_package_lot_label.jpg", photo_product_lot_label(), "製品箱のロットラベル", {"lot": "L260530-A17", "exp": "2027-05-31"}, ["physical_object", "package_label", "qr_like"]),
    ]
    for filename, img, title, fields, tags in photo_outputs:
        path = dirs["photos"] / filename
        save_image(img, path)
        register(items, path, "physical_photo", title, fields, tags)

    hard_outputs = [
        ("photo_stack_of_documents_partial_crop.jpg", photo_stack_partial(docs["invoice"], docs["delivery_note"], docs["contract"]), "複数文書の重なりと一部欠落", {"invoice_no": "INV-2026-0524"}, ["multi_document", "partial_crop", "occlusion"]),
        ("photo_glare_on_signed_contract.jpg", photo_glare_contract(docs["contract"]), "強いグレアがある署名済み契約書", {"contract_no": "CT-2026-014"}, ["glare", "perspective", "low_readability"]),
    ]
    for filename, img, title, fields, tags in hard_outputs:
        path = dirs["mixed"] / filename
        save_image(img, path)
        register(items, path, "mixed_hard_case", title, fields, tags)

    manifest = {
        "dataset": "business_capture_samples",
        "created_by": "scripts/generate_business_capture_samples.py",
        "created_date": "2026-05-30",
        "notes": [
            "All business names, people, addresses, IDs, and amounts are fictional test data.",
            "The set includes clean rendered documents, scan-like degraded images, and photo-like physical scenes.",
            "Barcode and QR patterns are visual test patterns, not guaranteed machine-readable codes.",
        ],
        "count": len(items),
        "items": items,
    }
    (OUT_DIR / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    make_contact_sheet(items)

    readme = """# Business Capture Sample Images

AI画像解析/OCRのテスト用に生成した架空データセットです。実在の会社・個人・取引情報は使っていません。

## 構成

- `01_digital_documents/`: PDFや画面キャプチャ由来に近いクリーンな文書画像
- `02_scanned_images/`: 傾き、ノイズ、低コントラスト、FAX風劣化、影を含むスキャン画像
- `03_physical_photos/`: 机上文書、箱ラベル、棚札、ホワイトボード、資産タグなどの現物撮影風画像
- `04_mixed_hard_cases/`: 重なり、一部欠落、グレアなど解析が難しい画像
- `manifest.json`: 各画像の分類、想定抽出項目、難易度タグ
- `contact_sheet.jpg`: 全画像のサムネイル一覧

再生成する場合:

```powershell
python scripts/generate_business_capture_samples.py
```
"""
    (OUT_DIR / "README.md").write_text(readme, encoding="utf-8")
    print(f"Generated {len(items)} images under {OUT_DIR}")


if __name__ == "__main__":
    main()
