from __future__ import annotations

import textwrap
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "data" / "input" / "employee_expense_concur_sample_prototype" / "S-EXP-002_improved"
PREVIEW = OUT / "preview"

PAGE_W = 1700
PAGE_H = 2200
MARGIN = 110


def font(size: int, *, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = [
        Path("C:/Windows/Fonts/segoeuib.ttf") if bold else Path("C:/Windows/Fonts/segoeui.ttf"),
        Path("C:/Windows/Fonts/arialbd.ttf") if bold else Path("C:/Windows/Fonts/arial.ttf"),
    ]
    for path in candidates:
        if path.exists():
            return ImageFont.truetype(str(path), size=size)
    return ImageFont.load_default()


F = {
    "tiny": font(20),
    "small": font(24),
    "body": font(28),
    "body_b": font(28, bold=True),
    "sub": font(32, bold=True),
    "h2": font(36, bold=True),
    "h1": font(46, bold=True),
    "title": font(54, bold=True),
}


def new_page(title: str, subtitle: str = "") -> Image.Image:
    img = Image.new("RGB", (PAGE_W, PAGE_H), "#FFFFFF")
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, PAGE_W, 92], fill="#F3F6FA")
    d.rectangle([0, 92, PAGE_W, 96], fill="#2D6FB7")
    d.text((MARGIN, 22), "Concur Expense", fill="#24476B", font=F["h2"])
    d.text((PAGE_W - 510, 30), "Print / Email > Detailed Report", fill="#5B6775", font=F["small"])
    d.text((MARGIN, 132), title, fill="#172B4D", font=F["title"])
    if subtitle:
        d.text((MARGIN, 198), subtitle, fill="#5B6775", font=F["body"])
    return img


def rounded_rect(d: ImageDraw.ImageDraw, box: tuple[int, int, int, int], *, fill: str, outline: str = "#D5DCE6") -> None:
    d.rounded_rectangle(box, radius=14, fill=fill, outline=outline, width=2)


def section_header(d: ImageDraw.ImageDraw, x: int, y: int, w: int, label: str) -> int:
    d.rectangle([x, y, x + w, y + 46], fill="#E8EEF5", outline="#C8D2E0")
    d.text((x + 18, y + 9), label, fill="#17324D", font=F["sub"])
    return y + 62


def kv_grid(
    d: ImageDraw.ImageDraw,
    x: int,
    y: int,
    cols: list[tuple[str, str]],
    *,
    col_w: int,
    row_h: int = 74,
) -> int:
    for i, (label, value) in enumerate(cols):
        left = x + i * col_w
        d.text((left, y), label.upper(), fill="#6B778C", font=F["tiny"])
        d.text((left, y + 28), value, fill="#172B4D", font=F["body_b"])
    return y + row_h


def draw_table(
    d: ImageDraw.ImageDraw,
    x: int,
    y: int,
    widths: list[int],
    headers: list[str],
    rows: list[list[str]],
    *,
    font_size: str = "small",
    row_h: int = 58,
    header_fill: str = "#17324D",
) -> int:
    total_w = sum(widths)
    d.rectangle([x, y, x + total_w, y + row_h], fill=header_fill)
    cx = x
    for width, header in zip(widths, headers):
        d.text((cx + 12, y + 16), header, fill="#FFFFFF", font=F["small"])
        cx += width
    y += row_h
    for r, row in enumerate(rows):
        fill = "#FFFFFF" if r % 2 == 0 else "#F8FAFC"
        d.rectangle([x, y, x + total_w, y + row_h], fill=fill, outline="#D5DCE6")
        cx = x
        for width, value in zip(widths, row):
            d.line([cx, y, cx, y + row_h], fill="#D5DCE6", width=1)
            wrapped = textwrap.wrap(str(value), width=max(8, width // 18))
            text = "\n".join(wrapped[:2])
            d.multiline_text((cx + 12, y + 11), text, fill="#172B4D", font=F[font_size], spacing=2)
            cx += width
        d.line([x + total_w, y, x + total_w, y + row_h], fill="#D5DCE6", width=1)
        y += row_h
    return y


def draw_footer(d: ImageDraw.ImageDraw, page: int, total: int) -> None:
    d.line([MARGIN, PAGE_H - 92, PAGE_W - MARGIN, PAGE_H - 92], fill="#D5DCE6", width=2)
    d.text((MARGIN, PAGE_H - 68), "Prototype based on public SAP Concur report concepts; synthetic data only.", fill="#6B778C", font=F["tiny"])
    d.text((PAGE_W - 250, PAGE_H - 68), f"Page {page} of {total}", fill="#6B778C", font=F["tiny"])


def wrapped_text(
    d: ImageDraw.ImageDraw,
    xy: tuple[int, int],
    text: str,
    *,
    width_chars: int,
    fill: str,
    font_obj: ImageFont.ImageFont,
    spacing: int = 6,
) -> None:
    d.multiline_text(xy, "\n".join(textwrap.wrap(text, width=width_chars)), fill=fill, font=font_obj, spacing=spacing)


def build_concur_summary() -> Image.Image:
    img = new_page("Expense Report - Detailed Report", "Q2 Planning Lodging | RPT-7802")
    d = ImageDraw.Draw(img)

    y = 278
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 230), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Report Header")
    y = kv_grid(
        d,
        MARGIN + 24,
        y,
        [
            ("Report Name", "Q2 planning lodging"),
            ("Report ID", "RPT-7802"),
            ("Report Number", "ER-2026-000782"),
        ],
        col_w=470,
    )
    y = kv_grid(
        d,
        MARGIN + 24,
        y + 6,
        [
            ("Employee", "Noah Patel"),
            ("Employee ID", "E0188"),
            ("Department", "Operations / CC-220"),
        ],
        col_w=470,
    )

    y = 560
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 280), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Status and Totals")
    y = kv_grid(
        d,
        MARGIN + 24,
        y,
        [
            ("Report Status", "Approved"),
            ("Payment Status", "Paid"),
            ("Receipt Status", "Received"),
        ],
        col_w=470,
    )
    y = kv_grid(
        d,
        MARGIN + 24,
        y + 6,
        [
            ("Report Total", "USD 690.00"),
            ("Amount Approved", "USD 690.00"),
            ("Company Card", "USD 690.00"),
        ],
        col_w=470,
    )
    y = kv_grid(
        d,
        MARGIN + 24,
        y + 6,
        [
            ("Submit Date", "2026-04-12"),
            ("Approved Date", "2026-04-14"),
            ("Payment Date", "2026-04-17"),
        ],
        col_w=470,
    )

    y = 890
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 250), fill="#FFF8E8", outline="#E0B84F")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Exceptions")
    draw_table(
        d,
        MARGIN + 24,
        y,
        [150, 120, 260, 900],
        ["Code", "Level", "Expense Type", "Message"],
        [
            ["HOTELCAP", "1", "Hotel/Lodging", "Room rate exceeds configured lodging limit."],
            ["RECEIPT", "0", "Hotel/Lodging", "Receipt image attached."],
        ],
        row_h=54,
        header_fill="#9A6A00",
    )

    y = 1210
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 340), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Business Purpose and Accounting")
    d.text((MARGIN + 24, y), "Business Purpose", fill="#6B778C", font=F["tiny"])
    d.multiline_text(
        (MARGIN + 24, y + 30),
        "Q2 planning workshop with Northeast operations leaders.",
        fill="#172B4D",
        font=F["body_b"],
        spacing=4,
    )
    y += 104
    y = kv_grid(
        d,
        MARGIN + 24,
        y,
        [
            ("Legal Entity", "US01"),
            ("Project", "PRJ-Q2-OPS"),
            ("Allocation", "100%"),
        ],
        col_w=470,
    )
    y = kv_grid(
        d,
        MARGIN + 24,
        y + 8,
        [
            ("Manager", "Grace Morgan"),
            ("Processor", "Finance Ops"),
            ("Has Exceptions", "Yes"),
        ],
        col_w=470,
    )

    draw_footer(d, 1, 4)
    return img


def build_concur_expenses() -> Image.Image:
    img = new_page("Expense Entries and Itemizations", "Q2 Planning Lodging | RPT-7802")
    d = ImageDraw.Draw(img)
    y = 280
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 330), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Expenses")
    draw_table(
        d,
        MARGIN + 24,
        y,
        [150, 250, 300, 170, 230, 150, 120, 210],
        ["Date", "Expense Type", "Vendor", "City", "Payment", "Amount", "Receipt", "Exception"],
        [["2026-04-08", "Hotel/Lodging", "Grand Harbor Hotel", "Boston", "Company Card", "690.00", "Yes", "HOTELCAP"]],
        row_h=72,
    )

    y = 680
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 410), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Selected Expense Detail")
    details = [
        ("Transaction Date", "2026-04-08"),
        ("Vendor", "Grand Harbor Hotel"),
        ("Location", "Boston, MA, United States"),
        ("Payment Type", "Company Card"),
        ("Expense Type", "Hotel/Lodging"),
        ("Receipt Required", "Yes"),
        ("Business Purpose", "Q2 planning workshop with Northeast operations leaders"),
        ("Comment", "Conference hotel unavailable; booked nearby hotel."),
    ]
    for idx, (label, value) in enumerate(details):
        row = idx // 2
        col = idx % 2
        x = MARGIN + 24 + col * 720
        yy = y + row * 76
        d.text((x, yy), label.upper(), fill="#6B778C", font=F["tiny"])
        d.text((x, yy + 28), value, fill="#172B4D", font=F["body_b"] if len(value) < 46 else F["small"])

    y = 1160
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 360), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Lodging Itemizations")
    draw_table(
        d,
        MARGIN + 24,
        y,
        [220, 460, 260, 280, 260],
        ["Date", "Itemization Type", "Amount", "Reimbursable", "Personal"],
        [
            ["2026-04-07", "Room Rate", "310.00", "310.00", "0.00"],
            ["2026-04-07", "Hotel Tax", "35.00", "35.00", "0.00"],
            ["2026-04-08", "Room Rate", "310.00", "310.00", "0.00"],
            ["2026-04-08", "Hotel Tax", "35.00", "35.00", "0.00"],
        ],
        row_h=54,
    )

    y = 1600
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 230), fill="#F8FAFC")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Report Totals")
    y = kv_grid(
        d,
        MARGIN + 24,
        y,
        [
            ("Report Total", "USD 690.00"),
            ("Less Personal", "USD 0.00"),
            ("Amount Claimed", "USD 690.00"),
        ],
        col_w=470,
    )
    kv_grid(
        d,
        MARGIN + 24,
        y + 6,
        [
            ("Amount Rejected", "USD 0.00"),
            ("Amount Approved", "USD 690.00"),
            ("Amount Due Employee", "USD 0.00"),
        ],
        col_w=470,
    )
    draw_footer(d, 2, 4)
    return img


def build_concur_approval() -> Image.Image:
    img = new_page("Approval Flow and Audit Trail", "Q2 Planning Lodging | RPT-7802")
    d = ImageDraw.Draw(img)
    y = 280
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 450), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Approval Flow")
    draw_table(
        d,
        MARGIN + 24,
        y,
        [110, 300, 330, 220, 300, 220],
        ["Step", "Role", "Name", "Action", "Date/Time", "Status"],
        [
            ["1", "Employee", "Noah Patel", "Submitted", "2026-04-12 09:14", "Complete"],
            ["2", "Manager", "Grace Morgan", "Approved", "2026-04-14 16:42", "Complete"],
            ["3", "Processor / AP", "Finance Ops", "Reviewed", "2026-04-16 10:08", "Complete"],
            ["4", "Payment Processor", "AP Payments", "Paid", "2026-04-17 13:20", "Complete"],
        ],
        row_h=58,
    )

    y = 820
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 480), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Audit Trail")
    draw_table(
        d,
        MARGIN + 24,
        y,
        [320, 320, 840],
        ["Date/Time", "User", "Activity"],
        [
            ["2026-04-12 09:14", "Noah Patel", "Expense report submitted."],
            ["2026-04-14 16:42", "Grace Morgan", "Manager approved report."],
            ["2026-04-16 10:08", "Finance Ops", "Processor reviewed lodging cap exception."],
            ["2026-04-17 13:20", "AP Payments", "Payment extracted and marked paid."],
        ],
        row_h=64,
    )

    y = 1390
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 360), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Receipts")
    draw_table(
        d,
        MARGIN + 24,
        y,
        [250, 420, 260, 260, 290],
        ["Expense", "Attachment Name", "Attached By", "Attached Date", "Status"],
        [["Hotel/Lodging", "Grand_Harbor_Hotel_Folio.pdf", "Noah Patel", "2026-04-12", "Received"]],
        row_h=72,
    )
    wrapped_text(
        d,
        (MARGIN + 24, y + 150),
        "Receipt image follows as a separate attachment in this prototype. In a Concur-generated PDF, attached receipts may also be appended after report pages depending on company configuration.",
        width_chars=118,
        fill="#5B6775",
        font_obj=F["small"],
        spacing=6,
    )
    draw_footer(d, 3, 4)
    return img


def build_hotel_folio() -> Image.Image:
    img = Image.new("RGB", (PAGE_W, PAGE_H), "#FDFDFB")
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, PAGE_W, 160], fill="#223B53")
    d.text((MARGIN, 42), "GRAND HARBOR HOTEL", fill="#FFFFFF", font=F["title"])
    d.text((MARGIN, 112), "1 Harbor Plaza, Boston, MA 02110 | +1 617 555 0148", fill="#DDE7F0", font=F["small"])
    d.text((PAGE_W - 420, 54), "HOTEL FOLIO", fill="#FFFFFF", font=F["h1"])
    d.text((PAGE_W - 420, 112), "Invoice No. GH-948273", fill="#DDE7F0", font=F["small"])

    y = 220
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 275), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Guest and Stay Information")
    y = kv_grid(
        d,
        MARGIN + 24,
        y,
        [
            ("Guest", "Noah Patel"),
            ("Company", "Example Corporation"),
            ("Room", "1208"),
        ],
        col_w=470,
    )
    y = kv_grid(
        d,
        MARGIN + 24,
        y + 8,
        [
            ("Arrival", "2026-04-07"),
            ("Departure", "2026-04-09"),
            ("Folio Date", "2026-04-09"),
        ],
        col_w=470,
    )
    y = kv_grid(
        d,
        MARGIN + 24,
        y + 8,
        [
            ("Payment", "Visa **** 4482"),
            ("Booking", "Direct corporate rate"),
            ("Cashier", "M. Rivera"),
        ],
        col_w=470,
    )

    y = 570
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 620), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Charges")
    y = draw_table(
        d,
        MARGIN + 24,
        y,
        [190, 560, 220, 250, 260],
        ["Date", "Description", "Ref", "Debit", "Credit"],
        [
            ["2026-04-07", "Room Charge", "1208", "310.00", ""],
            ["2026-04-07", "Occupancy Tax", "1208", "20.00", ""],
            ["2026-04-07", "City Tourism Fee", "1208", "15.00", ""],
            ["2026-04-08", "Room Charge", "1208", "310.00", ""],
            ["2026-04-08", "Occupancy Tax", "1208", "20.00", ""],
            ["2026-04-08", "City Tourism Fee", "1208", "15.00", ""],
            ["2026-04-09", "Visa **** 4482", "AUTH 778421", "", "690.00"],
        ],
        row_h=54,
    )

    y = 1260
    rounded_rect(d, (PAGE_W - 660, y, PAGE_W - MARGIN, y + 315), fill="#FFFFFF")
    d.text((PAGE_W - 630, y + 30), "Summary", fill="#172B4D", font=F["h2"])
    totals = [
        ("Room Charges", "620.00"),
        ("Taxes and Fees", "70.00"),
        ("Total Charges", "690.00"),
        ("Payments", "(690.00)"),
        ("Balance Due", "0.00"),
    ]
    yy = y + 90
    for label, value in totals:
        d.text((PAGE_W - 630, yy), label, fill="#5B6775", font=F["body"])
        d.text((PAGE_W - 260, yy), f"USD {value}", fill="#172B4D", font=F["body_b"])
        yy += 42

    rounded_rect(d, (MARGIN, y, PAGE_W - 720, y + 315), fill="#FFFDF4", outline="#D9B44A")
    d.text((MARGIN + 24, y + 30), "Hotel Notes", fill="#172B4D", font=F["h2"])
    wrapped_text(
        d,
        (MARGIN + 24, y + 92),
        "Thank you for staying with Grand Harbor Hotel. This folio itemizes room rate, occupancy tax, and city tourism fee for each night. No minibar, spa, parking, or personal charges are included.",
        width_chars=58,
        fill="#172B4D",
        font_obj=F["body"],
        spacing=8,
    )

    d.line([MARGIN, PAGE_H - 230, PAGE_W - MARGIN, PAGE_H - 230], fill="#C8D2E0", width=2)
    d.text((MARGIN, PAGE_H - 190), "Guest Signature", fill="#5B6775", font=F["small"])
    d.line([MARGIN + 210, PAGE_H - 178, MARGIN + 650, PAGE_H - 178], fill="#5B6775", width=2)
    d.text((MARGIN, PAGE_H - 120), "This is a synthetic hotel folio created for audit AI-agent testing.", fill="#6B778C", font=F["tiny"])
    return img


def save_pdf(pages: list[Image.Image], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    pages[0].save(path, "PDF", resolution=200.0, save_all=True, append_images=pages[1:])


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    PREVIEW.mkdir(parents=True, exist_ok=True)

    report_pages = [build_concur_summary(), build_concur_expenses(), build_concur_approval()]
    folio_page = build_hotel_folio()

    save_pdf(report_pages, OUT / "S-EXP-002_RPT-7802_concur_report_prototype.pdf")
    save_pdf([folio_page], OUT / "S-EXP-002_grand_harbor_hotel_folio_prototype.pdf")
    save_pdf(report_pages + [folio_page], OUT / "S-EXP-002_combined_concur_report_with_receipt_prototype.pdf")

    report_pages[0].save(PREVIEW / "01_concur_report_summary.png")
    report_pages[1].save(PREVIEW / "02_concur_expense_detail.png")
    report_pages[2].save(PREVIEW / "03_concur_approval_flow.png")
    folio_page.save(PREVIEW / "04_hotel_folio.png")

    print(OUT)


if __name__ == "__main__":
    main()
