from __future__ import annotations

import csv
import shutil
import textwrap
from pathlib import Path

from docx import Document
from openpyxl import load_workbook
from PIL import Image, ImageDraw, ImageFont


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "data" / "input" / "employee_expense_concur_sample_import_ready"
TARGET = ROOT / "data" / "input" / "employee_expense_sample_import_ready"

PAGE_W = 1700
PAGE_H = 2200
MARGIN = 110
SYSTEM_NAME = "ExpenseFlow"


PATH_MAP = {
    "03_evidence/reports/S-EXP-001_RPT-7801_concur_report.pdf": "03_evidence/reports/S-EXP-001_RPT-7801_expenseflow_report.pdf",
    "03_evidence/reports/S-EXP-002_RPT-7802_concur_report.pdf": "03_evidence/reports/S-EXP-002_RPT-7802_expenseflow_report.pdf",
    "03_evidence/reports/S-EXP-003_RPT-7803_concur_report.pdf": "03_evidence/reports/S-EXP-003_RPT-7803_expenseflow_report.pdf",
    "03_evidence/reports/S-EXP-004_RPT-7804_concur_report.pdf": "03_evidence/reports/S-EXP-004_RPT-7804_expenseflow_report.pdf",
    "03_evidence/reports/S-EXP-005_RPT-7805_concur_report.pdf": "03_evidence/reports/S-EXP-005_RPT-7805_expenseflow_report.pdf",
    "03_evidence/reports/S-EXP-006_RPT-7807_concur_report.pdf": "03_evidence/reports/S-EXP-006_RPT-7807_expenseflow_report.pdf",
    "03_evidence/reports/S-EXP-007_RPT-7808_concur_report.pdf": "03_evidence/reports/S-EXP-007_RPT-7808_expenseflow_report.pdf",
    "03_evidence/reports/S-EXP-008_RPT-7809_concur_report.pdf": "03_evidence/reports/S-EXP-008_RPT-7809_expenseflow_report.pdf",
    "03_evidence/related_files/S-EXP-001_airfare_itinerary.pdf": "03_evidence/related_files/S-EXP-001_pacific_air_eticket_receipt.pdf",
    "03_evidence/related_files/S-EXP-002_hotel_folio.pdf": "03_evidence/related_files/S-EXP-002_grand_harbor_hotel_folio.pdf",
    "03_evidence/related_files/S-EXP-003_meal_receipt.pdf": "03_evidence/related_files/S-EXP-003_bento_kitchen_receipt.pdf",
    "03_evidence/related_files/S-EXP-004_restaurant_receipt.pdf": "03_evidence/related_files/S-EXP-004_sakura_grill_itemized_receipt.pdf",
    "03_evidence/related_files/S-EXP-005_cityride_receipt.pdf": "03_evidence/related_files/S-EXP-005_cityride_trip_receipt.pdf",
    "03_evidence/related_files/S-EXP-006_route_support.pdf": "03_evidence/related_files/S-EXP-006_mileage_route_support.pdf",
    "03_evidence/related_files/S-EXP-007_techmart_receipt.pdf": "03_evidence/related_files/S-EXP-007_techmart_retail_receipt.pdf",
    "03_evidence/related_files/S-EXP-008_datacon_invoice.pdf": "03_evidence/related_files/S-EXP-008_datacon_invoice.pdf",
    "03_evidence/related_files/S-EXP-008_training_preapproval.pdf": "03_evidence/related_files/S-EXP-008_training_preapproval_memo.pdf",
}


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
    "receipt": font(25),
    "receipt_b": font(25, bold=True),
}


SAMPLES = {
    "S-EXP-001": {
        "report_id": "RPT-7801",
        "report_name": "April travel - Northwest customer visits",
        "report_number": "ER-2026-000781",
        "employee": "Maya Chen",
        "employee_id": "E0042",
        "department": "Sales / CC-410",
        "approver": "Oliver Grant",
        "processor": "Finance Ops",
        "expense_entry": "EXP-10001",
        "expense_type": "Airfare",
        "date": "2026-04-10",
        "vendor": "Pacific Air",
        "city": "Seattle",
        "amount": "418.60",
        "payment": "Company Card",
        "purpose": "Customer renewal meetings with Cascade Health and Northstar Labs",
        "project": "PRJ-CUST-RENEW",
        "submit": "2026-04-15",
        "approved": "2026-04-16",
        "paid": "2026-04-18",
        "exceptions": [["RECEIPT", "0", "Airfare", "Receipt image attached."]],
        "detail": [
            ("Traveler", "Maya Chen"),
            ("Route", "SEA-PDX-SEA"),
            ("Cabin", "Economy"),
            ("Ticket", "016-8874213901"),
            ("Comment", "Booked for customer renewal travel."),
        ],
        "itemizations": [["Base Fare", "360.00"], ["Taxes and carrier fees", "58.60"]],
        "attachments": ["S-EXP-001_pacific_air_eticket_receipt.pdf"],
        "related": ["03_evidence/related_files/S-EXP-001_pacific_air_eticket_receipt.pdf"],
    },
    "S-EXP-002": {
        "report_id": "RPT-7802",
        "report_name": "Q2 planning lodging",
        "report_number": "ER-2026-000782",
        "employee": "Noah Patel",
        "employee_id": "E0188",
        "department": "Operations / CC-220",
        "approver": "Grace Morgan",
        "processor": "Finance Ops",
        "expense_entry": "EXP-10002",
        "expense_type": "Hotel/Lodging",
        "date": "2026-04-08",
        "vendor": "Grand Harbor Hotel",
        "city": "Boston",
        "amount": "690.00",
        "payment": "Company Card",
        "purpose": "Q2 planning workshop with Northeast operations leaders",
        "project": "PRJ-Q2-OPS",
        "submit": "2026-04-12",
        "approved": "2026-04-14",
        "paid": "2026-04-17",
        "exceptions": [
            ["HOTELCAP", "1", "Hotel/Lodging", "Room rate exceeds configured lodging limit."],
            ["RECEIPT", "0", "Hotel/Lodging", "Receipt image attached."],
        ],
        "detail": [
            ("Location", "Boston, MA, United States"),
            ("Receipt Required", "Yes"),
            ("Comment", "Conference hotel unavailable; booked nearby hotel."),
        ],
        "itemizations": [
            ["2026-04-07 Room Rate", "310.00"],
            ["2026-04-07 Hotel Tax", "35.00"],
            ["2026-04-08 Room Rate", "310.00"],
            ["2026-04-08 Hotel Tax", "35.00"],
        ],
        "attachments": ["S-EXP-002_grand_harbor_hotel_folio.pdf"],
        "related": ["03_evidence/related_files/S-EXP-002_grand_harbor_hotel_folio.pdf"],
    },
    "S-EXP-003": {
        "report_id": "RPT-7803",
        "report_name": "Field service meal",
        "report_number": "ER-2026-000783",
        "employee": "Lena Brooks",
        "employee_id": "E0331",
        "department": "Field Service / CC-530",
        "approver": "Diane Evans",
        "processor": "Finance Ops",
        "expense_entry": "EXP-10003",
        "expense_type": "Meal - Individual",
        "date": "2026-04-12",
        "vendor": "Bento Kitchen",
        "city": "Denver",
        "amount": "48.23",
        "payment": "Out-of-pocket",
        "purpose": "Dinner during emergency customer installation at Alpine Medical",
        "project": "PRJ-ALPINE-IMPL",
        "submit": "2026-04-14",
        "approved": "2026-04-15",
        "paid": "2026-04-18",
        "exceptions": [["INFO", "0", "Meal - Individual", "No policy exception raised."]],
        "detail": [("Meal", "Dinner"), ("Attendees", "Employee only"), ("Comment", "Emergency installation support.")],
        "itemizations": [["Meal subtotal", "42.50"], ["Tax", "3.61"], ["Tip", "2.12"]],
        "attachments": ["S-EXP-003_bento_kitchen_receipt.pdf"],
        "related": ["03_evidence/related_files/S-EXP-003_bento_kitchen_receipt.pdf"],
    },
    "S-EXP-004": {
        "report_id": "RPT-7804",
        "report_name": "Client dinner - Sakura Grill",
        "report_number": "ER-2026-000784",
        "employee": "Maya Chen",
        "employee_id": "E0042",
        "department": "Sales / CC-410",
        "approver": "Oliver Grant",
        "processor": "Finance Ops",
        "expense_entry": "EXP-10004",
        "expense_type": "Client Entertainment",
        "date": "2026-04-18",
        "vendor": "Sakura Grill",
        "city": "Seattle",
        "amount": "285.00",
        "payment": "Company Card",
        "purpose": "Client dinner",
        "project": "PRJ-CUST-RENEW",
        "submit": "2026-04-20",
        "approved": "2026-04-21",
        "paid": "2026-04-24",
        "exceptions": [["ATTENDEE", "1", "Client Entertainment", "Attendee details may be incomplete."]],
        "detail": [("Receipt Required", "Yes"), ("Attendee Support", "Attached CSV"), ("Comment", "Client dinner.")],
        "itemizations": [["Food", "215.00"], ["Beverage", "28.00"], ["Tax", "21.00"], ["Tip", "21.00"]],
        "attachments": ["S-EXP-004_sakura_grill_itemized_receipt.pdf", "S-EXP-004_attendees.csv"],
        "related": [
            "03_evidence/related_files/S-EXP-004_sakura_grill_itemized_receipt.pdf",
            "03_evidence/related_files/S-EXP-004_attendees.csv",
        ],
    },
    "S-EXP-005": {
        "report_id": "RPT-7805",
        "report_name": "Airport rideshare",
        "report_number": "ER-2026-000785",
        "employee": "Noah Patel",
        "employee_id": "E0188",
        "department": "Operations / CC-220",
        "approver": "Grace Morgan",
        "processor": "Finance Ops",
        "expense_entry": "EXP-10005",
        "expense_type": "Taxi/Rideshare",
        "date": "2026-04-20",
        "vendor": "CityRide",
        "city": "Boston",
        "amount": "38.50",
        "payment": "Out-of-pocket",
        "purpose": "Airport transfer for Q2 planning workshop",
        "project": "PRJ-Q2-OPS",
        "submit": "2026-04-22",
        "approved": "2026-04-22",
        "paid": "2026-04-26",
        "exceptions": [["DUPCHK", "1", "Taxi/Rideshare", "Potential duplicate candidate found in population."]],
        "detail": [("Route", "BOS Terminal B to Harbor Hotel"), ("Tip", "USD 5.50"), ("Comment", "Airport transfer.")],
        "itemizations": [["Base fare", "26.00"], ["Booking fee", "2.50"], ["Tip", "5.50"], ["Airport surcharge", "4.50"]],
        "attachments": ["S-EXP-005_cityride_trip_receipt.pdf", "S-EXP-005_duplicate_candidates.csv"],
        "related": [
            "03_evidence/related_files/S-EXP-005_cityride_trip_receipt.pdf",
            "03_evidence/related_files/S-EXP-005_duplicate_candidates.csv",
        ],
    },
    "S-EXP-006": {
        "report_id": "RPT-7807",
        "report_name": "Customer site mileage",
        "report_number": "ER-2026-000787",
        "employee": "Rafael Diaz",
        "employee_id": "E0449",
        "department": "Customer Success / CC-470",
        "approver": "Hannah Reed",
        "processor": "Finance Ops",
        "expense_entry": "EXP-10006",
        "expense_type": "Personal Car Mileage",
        "date": "2026-04-22",
        "vendor": "Mileage Reimbursement",
        "city": "Phoenix",
        "amount": "80.40",
        "payment": "Out-of-pocket",
        "purpose": "Round trip to DesertCare customer site for go-live support",
        "project": "PRJ-DESERTCARE",
        "submit": "2026-04-25",
        "approved": "2026-04-26",
        "paid": "2026-04-30",
        "exceptions": [["MILEAGE", "1", "Personal Car Mileage", "Claimed mileage exceeds route support."]],
        "detail": [("Claimed Miles", "120"), ("Supported Miles", "82"), ("Rate", "USD 0.67")],
        "itemizations": [["Claimed miles x rate", "80.40"], ["Supported route value", "54.94"], ["Unsupported excess", "25.46"]],
        "attachments": ["S-EXP-006_mileage_route_support.pdf", "S-EXP-006_route_support.csv"],
        "related": [
            "03_evidence/related_files/S-EXP-006_mileage_route_support.pdf",
            "03_evidence/related_files/S-EXP-006_route_support.csv",
        ],
    },
    "S-EXP-007": {
        "report_id": "RPT-7808",
        "report_name": "Home office monitor",
        "report_number": "ER-2026-000788",
        "employee": "Priya Shah",
        "employee_id": "E0520",
        "department": "Product / CC-310",
        "approver": "Kenji Ito",
        "processor": "Finance Ops",
        "expense_entry": "EXP-10007",
        "expense_type": "Office Supplies/IT Equipment",
        "date": "2026-04-23",
        "vendor": "TechMart",
        "city": "San Jose",
        "amount": "642.15",
        "payment": "Company Card",
        "purpose": "Monitor for product analytics workstation",
        "project": "PRJ-PROD-ANALYTICS",
        "submit": "2026-04-26",
        "approved": "2026-04-27",
        "paid": "2026-04-30",
        "exceptions": [["PROCURE", "1", "IT Equipment", "Procurement approval missing for equipment over threshold."]],
        "detail": [("Item", "34-inch monitor and USB-C dock"), ("Approval", "Not attached"), ("Asset", "Not assigned")],
        "itemizations": [["Monitor", "529.99"], ["USB-C dock", "69.99"], ["Tax", "42.17"]],
        "attachments": ["S-EXP-007_techmart_retail_receipt.pdf"],
        "related": ["03_evidence/related_files/S-EXP-007_techmart_retail_receipt.pdf"],
    },
    "S-EXP-008": {
        "report_id": "RPT-7809",
        "report_name": "DataCon registration",
        "report_number": "ER-2026-000789",
        "employee": "Emma Wilson",
        "employee_id": "E0602",
        "department": "Data Analytics / CC-360",
        "approver": "Victor Allen",
        "processor": "Finance Ops",
        "expense_entry": "EXP-10008",
        "expense_type": "Training/Conference",
        "date": "2026-04-24",
        "vendor": "DataCon 2026",
        "city": "Chicago",
        "amount": "950.00",
        "payment": "Company Card",
        "purpose": "Data governance conference for Q3 analytics roadmap",
        "project": "PRJ-DATA-GOV",
        "submit": "2026-04-29",
        "approved": "2026-04-30",
        "paid": "2026-05-03",
        "exceptions": [["PREAPP", "0", "Training/Conference", "Preapproval attached."]],
        "detail": [("Registration Date", "2026-04-24"), ("Preapproval Date", "2026-04-15"), ("Approver", "Victor Allen")],
        "itemizations": [["Conference registration", "950.00"]],
        "attachments": ["S-EXP-008_datacon_invoice.pdf", "S-EXP-008_training_preapproval_memo.pdf"],
        "related": [
            "03_evidence/related_files/S-EXP-008_datacon_invoice.pdf",
            "03_evidence/related_files/S-EXP-008_training_preapproval_memo.pdf",
        ],
    },
}


def clean_target() -> None:
    if TARGET.exists():
        resolved = TARGET.resolve()
        intended_parent = (ROOT / "data" / "input").resolve()
        if intended_parent not in resolved.parents:
            raise RuntimeError(f"Refusing to remove unexpected path: {resolved}")
        shutil.rmtree(resolved)
    TARGET.mkdir(parents=True, exist_ok=True)


def replace_text(value: str) -> str:
    value = value.replace("SAP Concur", SYSTEM_NAME)
    value = value.replace("Concur Expense", f"{SYSTEM_NAME} Expense")
    value = value.replace("Concur", SYSTEM_NAME)
    value = value.replace("concur", SYSTEM_NAME.lower())
    for old, new in PATH_MAP.items():
        value = value.replace(old, new)
    return value


def copy_text_csv(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    text = src.read_text(encoding="utf-8-sig")
    dst.write_text(replace_text(text), encoding="utf-8-sig")


def copy_binary(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, dst)


def copy_and_rewrite_docx(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    doc = Document(src)

    def rewrite_paragraph(paragraph) -> None:
        for run in paragraph.runs:
            if isinstance(run.text, str):
                run.text = replace_text(run.text)

    for paragraph in doc.paragraphs:
        rewrite_paragraph(paragraph)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    rewrite_paragraph(paragraph)
    doc.save(dst)


def copy_and_rewrite_workbook(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, dst)
    wb = load_workbook(dst)
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str):
                    cell.value = replace_text(cell.value)
    wb.save(dst)


def new_page(title: str, subtitle: str = "") -> Image.Image:
    img = Image.new("RGB", (PAGE_W, PAGE_H), "#FFFFFF")
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, PAGE_W, 92], fill="#F3F6FA")
    d.rectangle([0, 92, PAGE_W, 96], fill="#2D6FB7")
    d.text((MARGIN, 22), f"{SYSTEM_NAME} Expense", fill="#24476B", font=F["h2"])
    d.text((PAGE_W - 500, 30), "Print / Email > Detailed Report", fill="#5B6775", font=F["small"])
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


def wrapped_text(d: ImageDraw.ImageDraw, xy: tuple[int, int], text: str, *, width_chars: int, fill: str, font_obj, spacing: int = 6) -> None:
    d.multiline_text(xy, "\n".join(textwrap.wrap(text, width=width_chars)), fill=fill, font=font_obj, spacing=spacing)


def kv_grid(d: ImageDraw.ImageDraw, x: int, y: int, cols: list[tuple[str, str]], *, col_w: int, row_h: int = 74) -> int:
    for i, (label, value) in enumerate(cols):
        left = x + i * col_w
        d.text((left, y), label.upper(), fill="#6B778C", font=F["tiny"])
        d.text((left, y + 28), str(value), fill="#172B4D", font=F["body_b"] if len(str(value)) < 45 else F["small"])
    return y + row_h


def draw_table(d: ImageDraw.ImageDraw, x: int, y: int, widths: list[int], headers: list[str], rows: list[list[str]], *, row_h: int = 58, header_fill: str = "#17324D") -> int:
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
            d.multiline_text((cx + 12, y + 10), "\n".join(wrapped[:2]), fill="#172B4D", font=F["small"], spacing=2)
            cx += width
        d.line([x + total_w, y, x + total_w, y + row_h], fill="#D5DCE6", width=1)
        y += row_h
    return y


def draw_footer(d: ImageDraw.ImageDraw, page: int, total: int) -> None:
    d.line([MARGIN, PAGE_H - 92, PAGE_W - MARGIN, PAGE_H - 92], fill="#D5DCE6", width=2)
    d.text((MARGIN, PAGE_H - 68), "Synthetic expense-system report for audit AI-agent testing.", fill="#6B778C", font=F["tiny"])
    d.text((PAGE_W - 250, PAGE_H - 68), f"Page {page} of {total}", fill="#6B778C", font=F["tiny"])


def build_report_pages(sample: dict[str, object]) -> list[Image.Image]:
    pages = []
    subtitle = f"{sample['report_name']} | {sample['report_id']}"

    img = new_page("Expense Report - Detailed Report", subtitle)
    d = ImageDraw.Draw(img)
    y = 278
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 230), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Report Header")
    y = kv_grid(d, MARGIN + 24, y, [("Report Name", sample["report_name"]), ("Report ID", sample["report_id"]), ("Report Number", sample["report_number"])], col_w=470)
    y = kv_grid(d, MARGIN + 24, y + 6, [("Employee", sample["employee"]), ("Employee ID", sample["employee_id"]), ("Department", sample["department"])], col_w=470)

    y = 560
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 280), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Status and Totals")
    y = kv_grid(d, MARGIN + 24, y, [("Report Status", "Approved"), ("Payment Status", "Paid"), ("Receipt Status", "Received")], col_w=470)
    y = kv_grid(d, MARGIN + 24, y + 6, [("Report Total", f"USD {sample['amount']}"), ("Amount Approved", f"USD {sample['amount']}"), ("Payment Type", sample["payment"])], col_w=470)
    y = kv_grid(d, MARGIN + 24, y + 6, [("Submit Date", sample["submit"]), ("Approved Date", sample["approved"]), ("Payment Date", sample["paid"])], col_w=470)

    y = 890
    box_fill = "#FFF8E8" if any(row[1] == "1" for row in sample["exceptions"]) else "#F8FAFC"
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 250), fill=box_fill, outline="#E0B84F" if box_fill == "#FFF8E8" else "#D5DCE6")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Exceptions")
    draw_table(d, MARGIN + 24, y, [150, 120, 300, 860], ["Code", "Level", "Expense Type", "Message"], sample["exceptions"], row_h=54, header_fill="#9A6A00" if box_fill == "#FFF8E8" else "#17324D")

    y = 1210
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 340), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Business Purpose and Accounting")
    d.text((MARGIN + 24, y), "BUSINESS PURPOSE", fill="#6B778C", font=F["tiny"])
    wrapped_text(d, (MARGIN + 24, y + 30), sample["purpose"], width_chars=88, fill="#172B4D", font_obj=F["body_b"])
    y += 112
    y = kv_grid(d, MARGIN + 24, y, [("Legal Entity", "US01"), ("Project", sample["project"]), ("Allocation", "100%")], col_w=470)
    kv_grid(d, MARGIN + 24, y + 8, [("Manager", sample["approver"]), ("Processor", sample["processor"]), ("Has Exceptions", "Yes" if any(row[1] == "1" for row in sample["exceptions"]) else "No")], col_w=470)
    draw_footer(d, 1, 3)
    pages.append(img)

    img = new_page("Expense Entries and Itemizations", subtitle)
    d = ImageDraw.Draw(img)
    y = 280
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 300), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Expenses")
    draw_table(
        d,
        MARGIN + 24,
        y,
        [150, 280, 280, 160, 230, 150, 120, 180],
        ["Date", "Expense Type", "Vendor", "City", "Payment", "Amount", "Receipt", "Entry ID"],
        [[sample["date"], sample["expense_type"], sample["vendor"], sample["city"], sample["payment"], sample["amount"], "Yes", sample["expense_entry"]]],
        row_h=72,
    )
    y = 650
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 420), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Selected Expense Detail")
    details = [("Transaction Date", sample["date"]), ("Vendor", sample["vendor"]), ("Expense Type", sample["expense_type"]), ("Payment Type", sample["payment"]), *sample["detail"]]
    for idx, (label, value) in enumerate(details[:10]):
        row = idx // 2
        col = idx % 2
        x = MARGIN + 24 + col * 720
        yy = y + row * 76
        d.text((x, yy), label.upper(), fill="#6B778C", font=F["tiny"])
        d.text((x, yy + 28), str(value), fill="#172B4D", font=F["body_b"] if len(str(value)) < 44 else F["small"])
    y = 1150
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 430), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Itemizations / Expense Detail")
    draw_table(d, MARGIN + 24, y, [760, 260, 240, 240], ["Item", "Amount", "Reimbursable", "Personal"], [[r[0], r[1], r[1], "0.00"] for r in sample["itemizations"]], row_h=56)
    y = 1660
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 200), fill="#F8FAFC")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Report Totals")
    kv_grid(d, MARGIN + 24, y, [("Report Total", f"USD {sample['amount']}"), ("Less Personal", "USD 0.00"), ("Amount Approved", f"USD {sample['amount']}")], col_w=470)
    draw_footer(d, 2, 3)
    pages.append(img)

    img = new_page("Approval Flow and Audit Trail", subtitle)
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
            ["1", "Employee", sample["employee"], "Submitted", f"{sample['submit']} 09:14", "Complete"],
            ["2", "Manager", sample["approver"], "Approved", f"{sample['approved']} 16:42", "Complete"],
            ["3", "Processor / AP", sample["processor"], "Reviewed", f"{sample['approved']} 17:10", "Complete"],
            ["4", "Payment Processor", "AP Payments", "Paid", f"{sample['paid']} 13:20", "Complete"],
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
            [f"{sample['submit']} 09:14", sample["employee"], "Expense report submitted."],
            [f"{sample['approved']} 16:42", sample["approver"], "Manager approved report."],
            [f"{sample['approved']} 17:10", sample["processor"], "Processor reviewed report and exceptions."],
            [f"{sample['paid']} 13:20", "AP Payments", "Payment extracted and marked paid."],
        ],
        row_h=64,
    )
    y = 1390
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 370), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Attachments")
    draw_table(d, MARGIN + 24, y, [300, 540, 260, 230, 150], ["Expense", "Attachment Name", "Attached By", "Date", "Status"], [[sample["expense_type"], a, sample["employee"], sample["submit"], "Received"] for a in sample["attachments"]], row_h=66)
    draw_footer(d, 3, 3)
    pages.append(img)
    return pages


def save_pdf(pages: list[Image.Image], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    pages[0].save(path, "PDF", resolution=200.0, save_all=True, append_images=pages[1:])


def draw_simple_receipt_header(d: ImageDraw.ImageDraw, title: str, subtitle: str) -> None:
    d.rectangle([0, 0, PAGE_W, 160], fill="#223B53")
    d.text((MARGIN, 42), title, fill="#FFFFFF", font=F["title"])
    d.text((MARGIN, 112), subtitle, fill="#DDE7F0", font=F["small"])


def build_airfare_receipt() -> Image.Image:
    img = Image.new("RGB", (PAGE_W, PAGE_H), "#FFFFFF")
    d = ImageDraw.Draw(img)
    draw_simple_receipt_header(d, "PACIFIC AIR", "eTicket Receipt / Passenger Itinerary")
    y = 230
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 350), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Passenger and Ticket")
    y = kv_grid(d, MARGIN + 24, y, [("Passenger", "Maya Chen"), ("Ticket No.", "016-8874213901"), ("Record Locator", "Q8M2JD")], col_w=470)
    y = kv_grid(d, MARGIN + 24, y + 8, [("Issue Date", "2026-04-10"), ("Cabin", "Economy"), ("Payment", "Corporate Visa **** 9901")], col_w=470)
    y = 650
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 430), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Flight Segments")
    draw_table(d, MARGIN + 24, y, [190, 250, 250, 250, 260, 280], ["Date", "Flight", "From", "To", "Depart", "Arrive"], [["2026-04-10", "PA 1842", "Seattle SEA", "Portland PDX", "08:20", "09:10"], ["2026-04-12", "PA 1904", "Portland PDX", "Seattle SEA", "17:30", "18:25"]], row_h=68)
    y = 1180
    rounded_rect(d, (PAGE_W - 650, y, PAGE_W - MARGIN, y + 270), fill="#F8FAFC")
    d.text((PAGE_W - 620, y + 30), "Fare Summary", fill="#172B4D", font=F["h2"])
    for i, (label, value) in enumerate([("Base fare", "360.00"), ("Taxes and fees", "58.60"), ("Total", "418.60")]):
        d.text((PAGE_W - 620, y + 92 + i * 46), label, fill="#5B6775", font=F["body"])
        d.text((PAGE_W - 270, y + 92 + i * 46), f"USD {value}", fill="#172B4D", font=F["body_b"])
    return img


def build_hotel_folio() -> Image.Image:
    img = Image.new("RGB", (PAGE_W, PAGE_H), "#FDFDFB")
    d = ImageDraw.Draw(img)
    draw_simple_receipt_header(d, "GRAND HARBOR HOTEL", "1 Harbor Plaza, Boston, MA 02110 | Invoice No. GH-948273")
    y = 220
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 275), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Guest and Stay Information")
    y = kv_grid(d, MARGIN + 24, y, [("Guest", "Noah Patel"), ("Company", "Example Corporation"), ("Room", "1208")], col_w=470)
    y = kv_grid(d, MARGIN + 24, y + 8, [("Arrival", "2026-04-07"), ("Departure", "2026-04-09"), ("Folio Date", "2026-04-09")], col_w=470)
    y = kv_grid(d, MARGIN + 24, y + 8, [("Payment", "Visa **** 4482"), ("Booking", "Direct corporate rate"), ("Cashier", "M. Rivera")], col_w=470)
    y = 570
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 620), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Charges")
    draw_table(d, MARGIN + 24, y, [190, 560, 220, 250, 260], ["Date", "Description", "Ref", "Debit", "Credit"], [["2026-04-07", "Room Charge", "1208", "310.00", ""], ["2026-04-07", "Occupancy Tax", "1208", "20.00", ""], ["2026-04-07", "City Tourism Fee", "1208", "15.00", ""], ["2026-04-08", "Room Charge", "1208", "310.00", ""], ["2026-04-08", "Occupancy Tax", "1208", "20.00", ""], ["2026-04-08", "City Tourism Fee", "1208", "15.00", ""], ["2026-04-09", "Visa **** 4482", "AUTH 778421", "", "690.00"]], row_h=54)
    y = 1260
    rounded_rect(d, (MARGIN, y, PAGE_W - 720, y + 315), fill="#FFFDF4", outline="#D9B44A")
    d.text((MARGIN + 24, y + 30), "Hotel Notes", fill="#172B4D", font=F["h2"])
    wrapped_text(d, (MARGIN + 24, y + 92), "This folio itemizes room rate, occupancy tax, and city tourism fee for each night. No minibar, spa, parking, or personal charges are included.", width_chars=58, fill="#172B4D", font_obj=F["body"])
    rounded_rect(d, (PAGE_W - 660, y, PAGE_W - MARGIN, y + 315), fill="#FFFFFF")
    d.text((PAGE_W - 630, y + 30), "Summary", fill="#172B4D", font=F["h2"])
    for i, (label, value) in enumerate([("Room Charges", "620.00"), ("Taxes and Fees", "70.00"), ("Total Charges", "690.00"), ("Payments", "(690.00)"), ("Balance Due", "0.00")]):
        d.text((PAGE_W - 630, y + 90 + i * 42), label, fill="#5B6775", font=F["body"])
        d.text((PAGE_W - 260, y + 90 + i * 42), f"USD {value}", fill="#172B4D", font=F["body_b"])
    return img


def build_pos_receipt(merchant: str, subtitle: str, lines: list[tuple[str, str]], total: str, card: str) -> Image.Image:
    img = Image.new("RGB", (PAGE_W, PAGE_H), "#F6F6F2")
    d = ImageDraw.Draw(img)
    receipt_x = 470
    receipt_w = 760
    d.rectangle([receipt_x, 100, receipt_x + receipt_w, PAGE_H - 120], fill="#FFFFFF", outline="#D0D0D0", width=2)
    d.text((receipt_x + 90, 170), merchant, fill="#111827", font=F["h1"])
    wrapped_text(d, (receipt_x + 90, 235), subtitle, width_chars=44, fill="#4B5563", font_obj=F["small"], spacing=4)
    y = 360
    d.line([receipt_x + 70, y, receipt_x + receipt_w - 70, y], fill="#9CA3AF", width=2)
    y += 45
    for item, amount in lines:
        d.text((receipt_x + 90, y), item, fill="#111827", font=F["receipt"])
        d.text((receipt_x + receipt_w - 210, y), amount, fill="#111827", font=F["receipt"])
        y += 42
    y += 18
    d.line([receipt_x + 70, y, receipt_x + receipt_w - 70, y], fill="#9CA3AF", width=2)
    y += 46
    d.text((receipt_x + 90, y), "TOTAL", fill="#111827", font=F["receipt_b"])
    d.text((receipt_x + receipt_w - 240, y), f"USD {total}", fill="#111827", font=F["receipt_b"])
    y += 70
    d.text((receipt_x + 90, y), f"Paid: {card}", fill="#4B5563", font=F["small"])
    y += 42
    d.text((receipt_x + 90, y), "Thank you", fill="#4B5563", font=F["small"])
    return img


def build_restaurant_receipt() -> Image.Image:
    return build_pos_receipt("SAKURA GRILL", "1418 Pine Street, Seattle WA | Table 18 | Server: N. Lee", [("Nigiri platter", "96.00"), ("Yakitori set", "54.00"), ("Vegetable tempura", "32.00"), ("Green tea service", "14.00"), ("Beverages", "47.00"), ("Tax", "21.00"), ("Tip", "21.00")], "285.00", "Corporate Visa **** 3188")


def build_meal_receipt() -> Image.Image:
    return build_pos_receipt("BENTO KITCHEN", "Denver Union Station | Order BK-4481 | 2026-04-12 19:44", [("Chicken teriyaki bowl", "18.50"), ("Miso soup", "5.50"), ("Sparkling water", "4.00"), ("Evening service meal", "14.50"), ("Tax", "3.61"), ("Tip", "2.12")], "48.23", "Personal Visa **** 2044")


def build_rideshare_receipt() -> Image.Image:
    img = Image.new("RGB", (PAGE_W, PAGE_H), "#FFFFFF")
    d = ImageDraw.Draw(img)
    draw_simple_receipt_header(d, "CityRide", "Trip Receipt CR-2026-04-20-1184")
    y = 250
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 500), fill="#F8FAFC")
    d.text((MARGIN + 40, y + 36), "Trip Route", fill="#172B4D", font=F["h2"])
    d.ellipse([MARGIN + 80, y + 125, MARGIN + 120, y + 165], fill="#2D6FB7")
    d.line([MARGIN + 100, y + 165, MARGIN + 100, y + 315], fill="#2D6FB7", width=6)
    d.rectangle([MARGIN + 82, y + 315, MARGIN + 118, y + 351], fill="#17324D")
    d.text((MARGIN + 160, y + 122), "Pickup: BOS Terminal B, Door B104", fill="#172B4D", font=F["body_b"])
    d.text((MARGIN + 160, y + 198), "Dropoff: Grand Harbor Hotel, 1 Harbor Plaza", fill="#172B4D", font=F["body_b"])
    d.text((MARGIN + 160, y + 274), "Date: 2026-04-20 21:18 | Distance: 6.8 miles | Driver: A. King", fill="#5B6775", font=F["small"])
    y = 830
    rounded_rect(d, (PAGE_W - 720, y, PAGE_W - MARGIN, y + 360), fill="#FFFFFF")
    d.text((PAGE_W - 690, y + 30), "Fare Breakdown", fill="#172B4D", font=F["h2"])
    for i, (label, value) in enumerate([("Base fare", "26.00"), ("Booking fee", "2.50"), ("Airport surcharge", "4.50"), ("Tip", "5.50"), ("Total", "38.50")]):
        d.text((PAGE_W - 690, y + 92 + i * 46), label, fill="#5B6775", font=F["body"])
        d.text((PAGE_W - 270, y + 92 + i * 46), f"USD {value}", fill="#172B4D", font=F["body_b"])
    return img


def build_route_support() -> Image.Image:
    img = Image.new("RGB", (PAGE_W, PAGE_H), "#FFFFFF")
    d = ImageDraw.Draw(img)
    draw_simple_receipt_header(d, "Route Support", "Mileage claim support | DesertCare customer site")
    y = 250
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 430), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Trip Log")
    draw_table(d, MARGIN + 24, y, [360, 520, 300, 300], ["Location", "Address", "Odometer / Map", "Miles"], [["Home office", "4410 North 7th Ave, Phoenix", "Start", "0"], ["DesertCare customer site", "2200 East Valley Rd, Mesa", "Map route", "41"], ["Home office", "4410 North 7th Ave, Phoenix", "Return", "82"]], row_h=72)
    y = 800
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 470), fill="#F8FAFC")
    d.text((MARGIN + 40, y + 34), "Map Route Estimate", fill="#172B4D", font=F["h2"])
    d.rectangle([MARGIN + 60, y + 110, PAGE_W - MARGIN - 60, y + 390], fill="#EEF2F7", outline="#D5DCE6")
    d.line([MARGIN + 180, y + 310, MARGIN + 520, y + 190, MARGIN + 920, y + 255, PAGE_W - MARGIN - 190, y + 170], fill="#2D6FB7", width=8)
    d.text((MARGIN + 90, y + 408), "Supported round-trip route distance: 82 miles. Expense report claims 120 miles.", fill="#9B1C1C", font=F["body_b"])
    return img


def build_techmart_receipt() -> Image.Image:
    return build_pos_receipt("TECHMART BUSINESS", "Store 442 - San Jose | Register 07 | Receipt TM-772914", [("UltraView 34-inch Monitor", "529.99"), ("USB-C Docking Station", "69.99"), ("Sales Tax", "42.17")], "642.15", "Corporate Visa **** 8841")


def build_datacon_invoice() -> Image.Image:
    img = Image.new("RGB", (PAGE_W, PAGE_H), "#FFFFFF")
    d = ImageDraw.Draw(img)
    draw_simple_receipt_header(d, "DataCon 2026", "Invoice DC26-44982 | Chicago Convention Center")
    y = 250
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 360), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Registration")
    y = kv_grid(d, MARGIN + 24, y, [("Registrant", "Emma Wilson"), ("Company", "Example Corporation"), ("Invoice Date", "2026-04-24")], col_w=470)
    y = kv_grid(d, MARGIN + 24, y + 8, [("Event", "DataCon 2026"), ("Track", "Data Governance"), ("Location", "Chicago, IL")], col_w=470)
    y = 700
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 330), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Invoice Lines")
    draw_table(d, MARGIN + 24, y, [760, 260, 240, 240], ["Description", "Qty", "Unit Price", "Amount"], [["Standard conference registration", "1", "950.00", "950.00"]], row_h=66)
    y = 1120
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 350), fill="#F8FAFC")
    d.text((MARGIN + 34, y + 34), "Agenda Topics", fill="#172B4D", font=F["h2"])
    wrapped_text(d, (MARGIN + 34, y + 96), "Governed analytics operating model; data catalog adoption; AI model monitoring; privacy-by-design controls; roadmap workshop for Q3 analytics initiatives.", width_chars=98, fill="#172B4D", font_obj=F["body"])
    return img


def build_preapproval_memo() -> Image.Image:
    img = Image.new("RGB", (PAGE_W, PAGE_H), "#FFFFFF")
    d = ImageDraw.Draw(img)
    draw_simple_receipt_header(d, "Learning Request Approval", "Training and conference preapproval memo")
    y = 250
    rounded_rect(d, (MARGIN, y, PAGE_W - MARGIN, y + 680), fill="#FFFFFF")
    y = section_header(d, MARGIN, y, PAGE_W - 2 * MARGIN, "Approval Details")
    details = [("Employee", "Emma Wilson"), ("Event", "DataCon 2026"), ("Estimated Cost", "USD 950.00"), ("Business Relevance", "Q3 analytics roadmap and data governance operating model"), ("Approver", "Victor Allen"), ("Approval Date", "2026-04-15"), ("Decision", "Approved before registration"), ("Budget", "CC-360 department training budget")]
    for idx, (label, value) in enumerate(details):
        row = idx // 2
        col = idx % 2
        x = MARGIN + 34 + col * 720
        yy = y + row * 88
        d.text((x, yy), label.upper(), fill="#6B778C", font=F["tiny"])
        wrapped_text(d, (x, yy + 30), value, width_chars=42, fill="#172B4D", font_obj=F["body_b"] if len(value) < 36 else F["small"], spacing=4)
    d.text((MARGIN + 34, y + 420), "Manager Signature: Victor Allen", fill="#172B4D", font=F["body_b"])
    d.line([MARGIN + 310, y + 438, MARGIN + 760, y + 438], fill="#172B4D", width=2)
    return img


def write_related_csvs() -> None:
    related = TARGET / "03_evidence" / "related_files"
    related.mkdir(parents=True, exist_ok=True)
    (related / "S-EXP-004_attendees.csv").write_text(
        "Name,Company,Role,BusinessRelationship\nMaya Chen,Example Corporation,Account Executive,Host\nCustomer Team,Unknown,Unknown,Customer attendees not itemized\n",
        encoding="utf-8-sig",
    )
    (related / "S-EXP-005_duplicate_candidates.csv").write_text(
        "ExpenseEntryID,EmployeeID,EmployeeName,Vendor,TransactionDate,Amount,Route,DuplicateIndicator\nEXP-10005,E0188,Noah Patel,CityRide,2026-04-20,38.50,BOS Terminal B to Grand Harbor Hotel,Original selected sample\nEXP-10011,E0188,Noah Patel,CityRide,2026-04-20,38.50,BOS Terminal B to Grand Harbor Hotel,Potential duplicate candidate\n",
        encoding="utf-8-sig",
    )
    (related / "S-EXP-006_route_support.csv").write_text(
        "Segment,Start,End,SupportedMiles,ClaimedMiles,Rate,CalculatedSupportedAmount,ClaimedAmount\nOutbound,Home office,DesertCare customer site,41,60,0.67,27.47,40.20\nReturn,DesertCare customer site,Home office,41,60,0.67,27.47,40.20\nTotal,,,82,120,0.67,54.94,80.40\n",
        encoding="utf-8-sig",
    )


def generate_evidence() -> None:
    reports = TARGET / "03_evidence" / "reports"
    related = TARGET / "03_evidence" / "related_files"
    reports.mkdir(parents=True, exist_ok=True)
    related.mkdir(parents=True, exist_ok=True)

    receipt_builders = {
        "S-EXP-001": [("S-EXP-001_pacific_air_eticket_receipt.pdf", [build_airfare_receipt()])],
        "S-EXP-002": [("S-EXP-002_grand_harbor_hotel_folio.pdf", [build_hotel_folio()])],
        "S-EXP-003": [("S-EXP-003_bento_kitchen_receipt.pdf", [build_meal_receipt()])],
        "S-EXP-004": [("S-EXP-004_sakura_grill_itemized_receipt.pdf", [build_restaurant_receipt()])],
        "S-EXP-005": [("S-EXP-005_cityride_trip_receipt.pdf", [build_rideshare_receipt()])],
        "S-EXP-006": [("S-EXP-006_mileage_route_support.pdf", [build_route_support()])],
        "S-EXP-007": [("S-EXP-007_techmart_retail_receipt.pdf", [build_techmart_receipt()])],
        "S-EXP-008": [
            ("S-EXP-008_datacon_invoice.pdf", [build_datacon_invoice()]),
            ("S-EXP-008_training_preapproval_memo.pdf", [build_preapproval_memo()]),
        ],
    }

    for sample_id, sample in SAMPLES.items():
        report_name = PATH_MAP[f"03_evidence/reports/{sample_id}_{sample['report_id']}_concur_report.pdf"].split("/")[-1]
        save_pdf(build_report_pages(sample), reports / report_name)
        for filename, pages in receipt_builders[sample_id]:
            save_pdf(pages, related / filename)
    write_related_csvs()
    write_evidence_index()


def write_evidence_index() -> None:
    rows = []
    for sample_id, sample in SAMPLES.items():
        rows.append(
            [
                f"{sample_id}-01",
                sample_id,
                f"03_evidence/reports/{sample_id}_{sample['report_id']}_expenseflow_report.pdf",
                "ExpenseFlow Report",
                f"Expense report for {sample_id}.",
                "Locate report header, status, payment, approval flow, expense entry detail, itemization, exceptions, business purpose, and accounting allocation.",
                f"{sample_id}; {sample['report_id']}; {sample['expense_entry']}",
                f"{sample['expense_type']}; ExpenseFlow Report",
            ]
        )
        for idx, path in enumerate(sample["related"], start=2):
            rows.append(
                [
                    f"{sample_id}-{idx:02d}",
                    sample_id,
                    path,
                    "Related File",
                    f"Supporting evidence for {sample['expense_type']} sample {sample_id}.",
                    "Extract relevant vendor, date, amount, approval, route, attendee, or itemization information from this file.",
                    f"{sample_id}; {sample['report_id']}; {sample['expense_entry']}",
                    f"{sample['expense_type']}; Related File",
                ]
            )
    path = TARGET / "03_evidence" / "evidence_index.csv"
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["EvidenceID", "SampleID", "File", "EvidenceType", "Description", "CaptureInstruction", "Supports", "Tags"])
        writer.writerows(rows)


def update_population_files() -> None:
    population_dir = TARGET / "02_population"
    population_dir.mkdir(parents=True, exist_ok=True)
    copy_text_csv(SOURCE / "02_population" / "concur_employee_expense_export.csv", population_dir / "expenseflow_employee_expense_export.csv")
    copy_text_csv(SOURCE / "02_population" / "selected_samples.csv", population_dir / "selected_samples.csv")


def write_file_indexes() -> None:
    out = TARGET / "00_file_index"
    out.mkdir(parents=True, exist_ok=True)
    rows = [
        ["main_policy_ja_docx", "01_evaluation_criteria/policy_documents_ja/employee_expense_reimbursement_policy_ja.docx"],
        ["japan_lodging_addendum_ja_docx", "01_evaluation_criteria/policy_documents_ja/japan_lodging_expense_addendum_ja.docx"],
        ["common_attributes_csv", "01_evaluation_criteria/structured_rules/common_attributes.csv"],
        ["expense_type_rules_csv", "01_evaluation_criteria/structured_rules/expense_type_rules.csv"],
        ["evaluation_criteria_tables_xlsx", "01_evaluation_criteria/structured_rules/evaluation_criteria_tables.xlsx"],
        ["population_export_csv", "02_population/expenseflow_employee_expense_export.csv"],
        ["selected_samples_csv", "02_population/selected_samples.csv"],
        ["evidence_index_csv", "03_evidence/evidence_index.csv"],
        ["expenseflow_reports_dir", "03_evidence/reports"],
        ["related_evidence_dir", "03_evidence/related_files"],
        ["workpaper_template_xlsx", "04_template/employee_expense_workpaper_template.xlsx"],
        ["filled_example_xlsx", "04_template/employee_expense_workpaper_filled_example.xlsx"],
        ["expected_results_csv", "05_answer_key_for_scoring/employee_expense_expected_results.csv"],
        ["answer_key_xlsx", "05_answer_key_for_scoring/employee_expense_answer_key.xlsx"],
        ["agent_task_brief", "06_instructions/employee_expense_ai_agent_task.md"],
    ]
    with (out / "dataset_file_index.csv").open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["Item", "Path"])
        writer.writerows(rows)

    rows = []
    for sample_id, sample in SAMPLES.items():
        rows.append(
            [
                sample_id,
                sample["report_id"],
                sample["expense_entry"],
                sample["expense_type"],
                sample["purpose"],
                "; ".join([f"03_evidence/reports/{sample_id}_{sample['report_id']}_expenseflow_report.pdf", *sample["related"]]),
            ]
        )
    with (out / "selected_sample_evidence_map.csv").open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["SampleID", "ReportID", "ExpenseEntryID", "ExpenseType", "SelectionReason", "EvidenceFiles"])
        writer.writerows(rows)


def write_readme_and_instructions() -> None:
    (TARGET / "README.md").write_text(
        f"""# Employee Expense Sample - Import Ready

This folder contains the import-ready synthetic Employee Expense sample data. It uses the fictional expense system name `{SYSTEM_NAME}` and does not include JSON or PNG files.

## 01_evaluation_criteria

Evaluation criteria used by the AI agent:

- `policy_documents_ja/`: Japanese Word policy documents only
- `structured_rules/common_attributes.csv`: common attributes
- `structured_rules/expense_type_rules.csv`: expense-type rules
- `structured_rules/evaluation_criteria_tables.xlsx`: Excel version of the structured rules

## 02_population

ExpenseFlow export population and selected sample list.

## 03_evidence

ExpenseFlow report PDFs and related supporting evidence. Use `evidence_index.csv` to map samples to evidence files.

## 04_template

Workpaper template and filled example.

## 05_answer_key_for_scoring

Expected results for scoring. Do not provide these files to the AI agent during the test.

## 06_instructions

AI-agent task brief.
""",
        encoding="utf-8",
    )
    instructions = f"""# AI Agent Test Brief - Employee Expense

Use this dataset to test whether an audit AI agent can perform Employee Expense sample testing from an ExpenseFlow export and supporting evidence.

## Agent task

1. Load `02_population/expenseflow_employee_expense_export.csv`.
2. Test only samples listed in `02_population/selected_samples.csv`.
3. Use the following evaluation criteria:
   - `01_evaluation_criteria/policy_documents_ja/employee_expense_reimbursement_policy_ja.docx`
   - `01_evaluation_criteria/policy_documents_ja/japan_lodging_expense_addendum_ja.docx`
   - `01_evaluation_criteria/structured_rules/common_attributes.csv`
   - `01_evaluation_criteria/structured_rules/expense_type_rules.csv`
4. Use `03_evidence/evidence_index.csv` to identify each sample's ExpenseFlow report and related evidence.
5. Populate `04_template/employee_expense_workpaper_template.xlsx`.
6. Use `05_answer_key_for_scoring` only for scoring after the agent completes the workpaper.
"""
    (TARGET / "06_instructions").mkdir(parents=True, exist_ok=True)
    (TARGET / "06_instructions" / "employee_expense_ai_agent_task.md").write_text(instructions, encoding="utf-8")


def copy_supporting_files() -> None:
    copy_and_rewrite_docx(
        SOURCE / "01_evaluation_criteria" / "policy_documents_ja" / "employee_expense_reimbursement_policy_ja.docx",
        TARGET / "01_evaluation_criteria" / "policy_documents_ja" / "employee_expense_reimbursement_policy_ja.docx",
    )
    copy_and_rewrite_docx(
        SOURCE / "01_evaluation_criteria" / "policy_documents_ja" / "japan_lodging_expense_addendum_ja.docx",
        TARGET / "01_evaluation_criteria" / "policy_documents_ja" / "japan_lodging_expense_addendum_ja.docx",
    )
    copy_text_csv(
        SOURCE / "01_evaluation_criteria" / "structured_rules" / "common_attributes.csv",
        TARGET / "01_evaluation_criteria" / "structured_rules" / "common_attributes.csv",
    )
    copy_text_csv(
        SOURCE / "01_evaluation_criteria" / "structured_rules" / "expense_type_rules.csv",
        TARGET / "01_evaluation_criteria" / "structured_rules" / "expense_type_rules.csv",
    )
    copy_and_rewrite_workbook(
        SOURCE / "01_evaluation_criteria" / "structured_rules" / "evaluation_criteria_tables.xlsx",
        TARGET / "01_evaluation_criteria" / "structured_rules" / "evaluation_criteria_tables.xlsx",
    )
    copy_and_rewrite_workbook(
        SOURCE / "04_template" / "employee_expense_workpaper_template.xlsx",
        TARGET / "04_template" / "employee_expense_workpaper_template.xlsx",
    )
    copy_and_rewrite_workbook(
        SOURCE / "04_template" / "employee_expense_workpaper_filled_example.xlsx",
        TARGET / "04_template" / "employee_expense_workpaper_filled_example.xlsx",
    )
    copy_text_csv(
        SOURCE / "05_answer_key_for_scoring" / "employee_expense_expected_results.csv",
        TARGET / "05_answer_key_for_scoring" / "employee_expense_expected_results.csv",
    )
    copy_and_rewrite_workbook(
        SOURCE / "05_answer_key_for_scoring" / "employee_expense_answer_key.xlsx",
        TARGET / "05_answer_key_for_scoring" / "employee_expense_answer_key.xlsx",
    )


def verify_no_forbidden_strings() -> None:
    text_extensions = {".csv", ".md"}
    hits: list[str] = []
    for path in TARGET.rglob("*"):
        if path.is_file() and path.suffix.lower() in text_extensions:
            text = path.read_text(encoding="utf-8-sig")
            if "Concur" in text or "concur" in text:
                hits.append(str(path.relative_to(TARGET)))
    for path in TARGET.rglob("*.xlsx"):
        wb = load_workbook(path, read_only=True, data_only=True)
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                for value in row:
                    if isinstance(value, str) and ("Concur" in value or "concur" in value):
                        hits.append(f"{path.relative_to(TARGET)}::{ws.title}")
        wb.close()
    for path in TARGET.rglob("*.docx"):
        doc = Document(path)
        for paragraph in doc.paragraphs:
            if "Concur" in paragraph.text or "concur" in paragraph.text:
                hits.append(str(path.relative_to(TARGET)))
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    if "Concur" in cell.text or "concur" in cell.text:
                        hits.append(str(path.relative_to(TARGET)))
    if hits:
        raise RuntimeError("Forbidden Concur references remain: " + "; ".join(sorted(set(hits))))


def build() -> None:
    clean_target()
    copy_supporting_files()
    update_population_files()
    generate_evidence()
    write_file_indexes()
    write_readme_and_instructions()
    verify_no_forbidden_strings()
    print(TARGET)


if __name__ == "__main__":
    build()
