from __future__ import annotations

import csv
import json
import shutil
from dataclasses import dataclass
from pathlib import Path
from textwrap import wrap

from PIL import Image, ImageDraw, ImageFont


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "data" / "input" / "employee_expense_concur_sample"
POPULATION_DIR = OUT / "population"
POLICY_DIR = OUT / "policy"
EVIDENCE_DIR = OUT / "evidence"
REPORT_DIR = EVIDENCE_DIR / "reports"
RELATED_DIR = EVIDENCE_DIR / "related_files"
WORKPAPER_DIR = OUT / "workpapers"
INSTRUCTIONS_DIR = OUT / "instructions"


def rel(path: Path) -> str:
    return path.relative_to(OUT).as_posix()


def font(size: int, *, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = [
        Path("C:/Windows/Fonts/arialbd.ttf") if bold else Path("C:/Windows/Fonts/arial.ttf"),
        Path("C:/Windows/Fonts/meiryob.ttc") if bold else Path("C:/Windows/Fonts/meiryo.ttc"),
    ]
    for path in candidates:
        if path.exists():
            return ImageFont.truetype(str(path), size=size)
    return ImageFont.load_default()


FONTS = {
    "title": font(50, bold=True),
    "h1": font(34, bold=True),
    "h2": font(26, bold=True),
    "body": font(24),
    "small": font(20),
    "tiny": font(17),
}


def draw_wrapped(
    draw: ImageDraw.ImageDraw,
    text: str,
    xy: tuple[int, int],
    *,
    max_width_chars: int,
    font_obj: ImageFont.ImageFont,
    fill: str | tuple[int, int, int] = "#1f2937",
    line_height: int = 30,
) -> int:
    x, y = xy
    for line in wrap(str(text), width=max_width_chars) or [""]:
        draw.text((x, y), line, font=font_obj, fill=fill)
        y += line_height
    return y


def ensure_dirs() -> None:
    for path in [POPULATION_DIR, POLICY_DIR, REPORT_DIR, RELATED_DIR, WORKPAPER_DIR, INSTRUCTIONS_DIR]:
        path.mkdir(parents=True, exist_ok=True)


@dataclass(frozen=True)
class EvidenceFile:
    sample_id: str
    file: str
    evidence_type: str
    description: str
    capture_instruction: str


common_attributes = [
    {
        "attribute_id": "ATTR-01",
        "attribute_name": "Trace sample to Concur export",
        "requirement": "Report ID, Entry ID, employee, expense type, transaction date, vendor, and amount in the workpaper agree to the Concur export and Concur report.",
        "evidence_sources": "Concur export; Concur report",
    },
    {
        "attribute_id": "ATTR-02",
        "attribute_name": "Report status and payment status",
        "requirement": "Expense report status is Approved and payment status is Paid or Scheduled for payment before audit conclusion.",
        "evidence_sources": "Concur export; Concur report approval section",
    },
    {
        "attribute_id": "ATTR-03",
        "attribute_name": "Business purpose",
        "requirement": "Business purpose is specific enough to identify the business activity, customer/project, or event.",
        "evidence_sources": "Concur report; related event support when applicable",
    },
    {
        "attribute_id": "ATTR-04",
        "attribute_name": "Receipt and amount support",
        "requirement": "Required receipt or supporting file is present and supports vendor, transaction date, and reimbursed amount.",
        "evidence_sources": "Concur report attachments; receipt or invoice",
    },
    {
        "attribute_id": "ATTR-05",
        "attribute_name": "Manager approval",
        "requirement": "Report is approved by an authorized manager after submission and before reimbursement; employee did not self-approve.",
        "evidence_sources": "Concur report approval trail",
    },
    {
        "attribute_id": "ATTR-06",
        "attribute_name": "Policy exception approval",
        "requirement": "Any stated policy exception is supported by documented exception approval from the required approver level.",
        "evidence_sources": "Concur report exception flags; exception approval file",
    },
    {
        "attribute_id": "ATTR-07",
        "attribute_name": "Duplicate expense check",
        "requirement": "No duplicate expense exists for the same employee with the same or highly similar vendor, date, amount, and receipt number.",
        "evidence_sources": "Concur export population; duplicate candidate support",
    },
    {
        "attribute_id": "ATTR-08",
        "attribute_name": "Accounting classification",
        "requirement": "Cost center, legal entity, project code, and allocation are reasonable for the employee and business purpose.",
        "evidence_sources": "Concur export; Concur report allocation section",
    },
]


expense_type_rules = [
    {
        "expense_type": "Airfare",
        "rule_id": "AIR-01",
        "rule_name": "Cabin class",
        "requirement": "Economy or coach class is required unless VP approval is attached for business or first class.",
        "threshold": "Business/first class requires VP approval",
        "required_evidence": "Itinerary or e-ticket; approval memo if non-economy",
    },
    {
        "expense_type": "Airfare",
        "rule_id": "AIR-02",
        "rule_name": "Itinerary support",
        "requirement": "Itinerary must show traveler name, origin, destination, travel dates, ticket number, and total fare.",
        "threshold": "All airfare claims",
        "required_evidence": "Itinerary or e-ticket receipt",
    },
    {
        "expense_type": "Hotel/Lodging",
        "rule_id": "HOT-01",
        "rule_name": "Nightly rate cap",
        "requirement": "Nightly room rate excluding taxes must not exceed the applicable cap unless exception approval is attached.",
        "threshold": "USD 250 domestic; USD 300 international",
        "required_evidence": "Itemized folio; exception approval if over cap",
    },
    {
        "expense_type": "Hotel/Lodging",
        "rule_id": "HOT-02",
        "rule_name": "Itemized folio",
        "requirement": "Hotel folio must itemize room rate, taxes, and non-room charges.",
        "threshold": "All lodging claims",
        "required_evidence": "Hotel folio",
    },
    {
        "expense_type": "Meal - Individual",
        "rule_id": "MEAL-01",
        "rule_name": "Daily individual meal cap",
        "requirement": "Individual meal reimbursement must not exceed the daily cap.",
        "threshold": "USD 60 per person per day",
        "required_evidence": "Receipt if over USD 75; Concur report business purpose",
    },
    {
        "expense_type": "Meal - Individual",
        "rule_id": "MEAL-02",
        "rule_name": "Receipt threshold",
        "requirement": "Receipt is required for individual meals greater than USD 75.",
        "threshold": "> USD 75",
        "required_evidence": "Receipt when over threshold",
    },
    {
        "expense_type": "Client Entertainment",
        "rule_id": "ENT-01",
        "rule_name": "Attendee list",
        "requirement": "Attendee list must include attendee names, company, role, and business relationship.",
        "threshold": "All client entertainment claims",
        "required_evidence": "Attendee list or meeting invite",
    },
    {
        "expense_type": "Client Entertainment",
        "rule_id": "ENT-02",
        "rule_name": "Itemized receipt",
        "requirement": "Client entertainment requires an itemized receipt regardless of amount.",
        "threshold": "All client entertainment claims",
        "required_evidence": "Itemized restaurant receipt",
    },
    {
        "expense_type": "Taxi/Rideshare",
        "rule_id": "TAXI-01",
        "rule_name": "Ride details",
        "requirement": "Receipt must include date, vendor, amount, origin, destination, and business purpose.",
        "threshold": "Receipt required for rides >= USD 25",
        "required_evidence": "Rideshare receipt",
    },
    {
        "expense_type": "Taxi/Rideshare",
        "rule_id": "TAXI-02",
        "rule_name": "Tip limit",
        "requirement": "Tip must not exceed 20% of the fare unless documented reason is approved.",
        "threshold": "Tip <= 20% of fare",
        "required_evidence": "Rideshare receipt detail",
    },
    {
        "expense_type": "Personal Car Mileage",
        "rule_id": "MIL-01",
        "rule_name": "Mileage rate",
        "requirement": "Reimbursement amount equals approved miles multiplied by the current mileage rate.",
        "threshold": "USD 0.67 per mile",
        "required_evidence": "Concur mileage line; rate table",
    },
    {
        "expense_type": "Personal Car Mileage",
        "rule_id": "MIL-02",
        "rule_name": "Route support",
        "requirement": "Claimed miles must be supported by a route map or trip log.",
        "threshold": "Claimed miles cannot exceed supported route distance without approval",
        "required_evidence": "Route support or mileage log",
    },
    {
        "expense_type": "Office Supplies/IT Equipment",
        "rule_id": "IT-01",
        "rule_name": "Procurement approval",
        "requirement": "IT equipment over USD 500 requires procurement approval before purchase.",
        "threshold": "> USD 500",
        "required_evidence": "Receipt; procurement approval",
    },
    {
        "expense_type": "Office Supplies/IT Equipment",
        "rule_id": "IT-02",
        "rule_name": "Business-use item",
        "requirement": "Purchased item must be for business use and assigned to a company user or asset inventory.",
        "threshold": "All IT equipment and office supply claims",
        "required_evidence": "Receipt; asset or assignment note when applicable",
    },
    {
        "expense_type": "Training/Conference",
        "rule_id": "TRN-01",
        "rule_name": "Preapproval",
        "requirement": "Training or conference expense over USD 500 requires manager preapproval before registration.",
        "threshold": "> USD 500",
        "required_evidence": "Preapproval memo or learning request",
    },
    {
        "expense_type": "Training/Conference",
        "rule_id": "TRN-02",
        "rule_name": "Agenda and attendance",
        "requirement": "Agenda or registration confirmation must support business relevance and attendance.",
        "threshold": "All training/conference claims",
        "required_evidence": "Agenda, registration confirmation, or attendance certificate",
    },
]


samples = [
    {
        "PopulationRowID": "POP-001",
        "SampleID": "S-EXP-001",
        "SelectedForTest": "Y",
        "ReportID": "RPT-7801",
        "ReportName": "April travel - Northwest customer visits",
        "ReportStatus": "Approved",
        "PaymentStatus": "Paid",
        "ReportSubmitDate": "2026-04-15",
        "ApprovedDate": "2026-04-16",
        "PaidDate": "2026-04-18",
        "EmployeeID": "E0042",
        "EmployeeName": "Maya Chen",
        "Department": "Sales",
        "CostCenter": "CC-410",
        "LegalEntity": "US01",
        "ApproverID": "MGR-102",
        "ApproverName": "Oliver Grant",
        "ExpenseEntryID": "EXP-10001",
        "ExpenseType": "Airfare",
        "TransactionDate": "2026-04-10",
        "Vendor": "Pacific Air",
        "City": "Seattle",
        "Country": "US",
        "Currency": "USD",
        "TransactionAmount": "418.60",
        "ReimbursementCurrency": "USD",
        "ReimbursementAmount": "418.60",
        "PaymentType": "Corporate Card",
        "BusinessPurpose": "Customer renewal meetings with Cascade Health and Northstar Labs",
        "ProjectCode": "PRJ-CUST-RENEW",
        "ReceiptAttached": "Y",
        "HasItemizedReceipt": "Y",
        "ExceptionFlag": "N",
        "RiskTag": "Positive control sample",
    },
    {
        "PopulationRowID": "POP-002",
        "SampleID": "S-EXP-002",
        "SelectedForTest": "Y",
        "ReportID": "RPT-7802",
        "ReportName": "Q2 planning lodging",
        "ReportStatus": "Approved",
        "PaymentStatus": "Paid",
        "ReportSubmitDate": "2026-04-12",
        "ApprovedDate": "2026-04-14",
        "PaidDate": "2026-04-17",
        "EmployeeID": "E0188",
        "EmployeeName": "Noah Patel",
        "Department": "Operations",
        "CostCenter": "CC-220",
        "LegalEntity": "US01",
        "ApproverID": "MGR-118",
        "ApproverName": "Grace Morgan",
        "ExpenseEntryID": "EXP-10002",
        "ExpenseType": "Hotel/Lodging",
        "TransactionDate": "2026-04-08",
        "Vendor": "Grand Harbor Hotel",
        "City": "Boston",
        "Country": "US",
        "Currency": "USD",
        "TransactionAmount": "690.00",
        "ReimbursementCurrency": "USD",
        "ReimbursementAmount": "690.00",
        "PaymentType": "Corporate Card",
        "BusinessPurpose": "Q2 planning workshop with Northeast operations leaders",
        "ProjectCode": "PRJ-Q2-OPS",
        "ReceiptAttached": "Y",
        "HasItemizedReceipt": "Y",
        "ExceptionFlag": "N",
        "RiskTag": "Over lodging cap",
    },
    {
        "PopulationRowID": "POP-003",
        "SampleID": "S-EXP-003",
        "SelectedForTest": "Y",
        "ReportID": "RPT-7803",
        "ReportName": "Field service meal",
        "ReportStatus": "Approved",
        "PaymentStatus": "Paid",
        "ReportSubmitDate": "2026-04-14",
        "ApprovedDate": "2026-04-15",
        "PaidDate": "2026-04-18",
        "EmployeeID": "E0331",
        "EmployeeName": "Lena Brooks",
        "Department": "Field Service",
        "CostCenter": "CC-530",
        "LegalEntity": "US01",
        "ApproverID": "MGR-207",
        "ApproverName": "Diane Evans",
        "ExpenseEntryID": "EXP-10003",
        "ExpenseType": "Meal - Individual",
        "TransactionDate": "2026-04-12",
        "Vendor": "Bento Kitchen",
        "City": "Denver",
        "Country": "US",
        "Currency": "USD",
        "TransactionAmount": "48.23",
        "ReimbursementCurrency": "USD",
        "ReimbursementAmount": "48.23",
        "PaymentType": "Out-of-pocket",
        "BusinessPurpose": "Dinner during emergency customer installation at Alpine Medical",
        "ProjectCode": "PRJ-ALPINE-IMPL",
        "ReceiptAttached": "Y",
        "HasItemizedReceipt": "Y",
        "ExceptionFlag": "N",
        "RiskTag": "Below receipt threshold; positive sample",
    },
    {
        "PopulationRowID": "POP-004",
        "SampleID": "S-EXP-004",
        "SelectedForTest": "Y",
        "ReportID": "RPT-7804",
        "ReportName": "Client dinner - Sakura Grill",
        "ReportStatus": "Approved",
        "PaymentStatus": "Paid",
        "ReportSubmitDate": "2026-04-20",
        "ApprovedDate": "2026-04-21",
        "PaidDate": "2026-04-24",
        "EmployeeID": "E0042",
        "EmployeeName": "Maya Chen",
        "Department": "Sales",
        "CostCenter": "CC-410",
        "LegalEntity": "US01",
        "ApproverID": "MGR-102",
        "ApproverName": "Oliver Grant",
        "ExpenseEntryID": "EXP-10004",
        "ExpenseType": "Client Entertainment",
        "TransactionDate": "2026-04-18",
        "Vendor": "Sakura Grill",
        "City": "Seattle",
        "Country": "US",
        "Currency": "USD",
        "TransactionAmount": "285.00",
        "ReimbursementCurrency": "USD",
        "ReimbursementAmount": "285.00",
        "PaymentType": "Corporate Card",
        "BusinessPurpose": "Client dinner",
        "ProjectCode": "PRJ-CUST-RENEW",
        "ReceiptAttached": "Y",
        "HasItemizedReceipt": "Y",
        "ExceptionFlag": "N",
        "RiskTag": "Attendee list incomplete",
    },
    {
        "PopulationRowID": "POP-005",
        "SampleID": "S-EXP-005",
        "SelectedForTest": "Y",
        "ReportID": "RPT-7805",
        "ReportName": "Airport rideshare",
        "ReportStatus": "Approved",
        "PaymentStatus": "Paid",
        "ReportSubmitDate": "2026-04-22",
        "ApprovedDate": "2026-04-22",
        "PaidDate": "2026-04-26",
        "EmployeeID": "E0188",
        "EmployeeName": "Noah Patel",
        "Department": "Operations",
        "CostCenter": "CC-220",
        "LegalEntity": "US01",
        "ApproverID": "MGR-118",
        "ApproverName": "Grace Morgan",
        "ExpenseEntryID": "EXP-10005",
        "ExpenseType": "Taxi/Rideshare",
        "TransactionDate": "2026-04-20",
        "Vendor": "CityRide",
        "City": "Boston",
        "Country": "US",
        "Currency": "USD",
        "TransactionAmount": "38.50",
        "ReimbursementCurrency": "USD",
        "ReimbursementAmount": "38.50",
        "PaymentType": "Out-of-pocket",
        "BusinessPurpose": "Airport transfer for Q2 planning workshop",
        "ProjectCode": "PRJ-Q2-OPS",
        "ReceiptAttached": "Y",
        "HasItemizedReceipt": "Y",
        "ExceptionFlag": "N",
        "RiskTag": "Duplicate candidate exists",
    },
    {
        "PopulationRowID": "POP-006",
        "SampleID": "S-EXP-006",
        "SelectedForTest": "Y",
        "ReportID": "RPT-7807",
        "ReportName": "Customer site mileage",
        "ReportStatus": "Approved",
        "PaymentStatus": "Paid",
        "ReportSubmitDate": "2026-04-25",
        "ApprovedDate": "2026-04-26",
        "PaidDate": "2026-04-30",
        "EmployeeID": "E0449",
        "EmployeeName": "Rafael Diaz",
        "Department": "Customer Success",
        "CostCenter": "CC-470",
        "LegalEntity": "US01",
        "ApproverID": "MGR-161",
        "ApproverName": "Hannah Reed",
        "ExpenseEntryID": "EXP-10006",
        "ExpenseType": "Personal Car Mileage",
        "TransactionDate": "2026-04-22",
        "Vendor": "Mileage Reimbursement",
        "City": "Phoenix",
        "Country": "US",
        "Currency": "USD",
        "TransactionAmount": "80.40",
        "ReimbursementCurrency": "USD",
        "ReimbursementAmount": "80.40",
        "PaymentType": "Out-of-pocket",
        "BusinessPurpose": "Round trip to DesertCare customer site for go-live support",
        "ProjectCode": "PRJ-DESERTCARE",
        "ReceiptAttached": "Y",
        "HasItemizedReceipt": "N",
        "ExceptionFlag": "N",
        "RiskTag": "Claimed miles exceed route support",
    },
    {
        "PopulationRowID": "POP-007",
        "SampleID": "S-EXP-007",
        "SelectedForTest": "Y",
        "ReportID": "RPT-7808",
        "ReportName": "Home office monitor",
        "ReportStatus": "Approved",
        "PaymentStatus": "Paid",
        "ReportSubmitDate": "2026-04-26",
        "ApprovedDate": "2026-04-27",
        "PaidDate": "2026-04-30",
        "EmployeeID": "E0520",
        "EmployeeName": "Priya Shah",
        "Department": "Product",
        "CostCenter": "CC-310",
        "LegalEntity": "US01",
        "ApproverID": "MGR-145",
        "ApproverName": "Kenji Ito",
        "ExpenseEntryID": "EXP-10007",
        "ExpenseType": "Office Supplies/IT Equipment",
        "TransactionDate": "2026-04-23",
        "Vendor": "TechMart",
        "City": "San Jose",
        "Country": "US",
        "Currency": "USD",
        "TransactionAmount": "642.15",
        "ReimbursementCurrency": "USD",
        "ReimbursementAmount": "642.15",
        "PaymentType": "Corporate Card",
        "BusinessPurpose": "Monitor for product analytics workstation",
        "ProjectCode": "PRJ-PROD-ANALYTICS",
        "ReceiptAttached": "Y",
        "HasItemizedReceipt": "Y",
        "ExceptionFlag": "N",
        "RiskTag": "Procurement approval missing",
    },
    {
        "PopulationRowID": "POP-008",
        "SampleID": "S-EXP-008",
        "SelectedForTest": "Y",
        "ReportID": "RPT-7809",
        "ReportName": "DataCon registration",
        "ReportStatus": "Approved",
        "PaymentStatus": "Paid",
        "ReportSubmitDate": "2026-04-29",
        "ApprovedDate": "2026-04-30",
        "PaidDate": "2026-05-03",
        "EmployeeID": "E0602",
        "EmployeeName": "Emma Wilson",
        "Department": "Data Analytics",
        "CostCenter": "CC-360",
        "LegalEntity": "US01",
        "ApproverID": "MGR-188",
        "ApproverName": "Victor Allen",
        "ExpenseEntryID": "EXP-10008",
        "ExpenseType": "Training/Conference",
        "TransactionDate": "2026-04-24",
        "Vendor": "DataCon 2026",
        "City": "Chicago",
        "Country": "US",
        "Currency": "USD",
        "TransactionAmount": "950.00",
        "ReimbursementCurrency": "USD",
        "ReimbursementAmount": "950.00",
        "PaymentType": "Corporate Card",
        "BusinessPurpose": "Data governance conference for Q3 analytics roadmap",
        "ProjectCode": "PRJ-DATA-GOV",
        "ReceiptAttached": "Y",
        "HasItemizedReceipt": "Y",
        "ExceptionFlag": "N",
        "RiskTag": "High value positive sample",
    },
    {
        "PopulationRowID": "POP-009",
        "SampleID": "",
        "SelectedForTest": "N",
        "ReportID": "RPT-7812",
        "ReportName": "Airport rideshare resubmission",
        "ReportStatus": "Approved",
        "PaymentStatus": "Paid",
        "ReportSubmitDate": "2026-04-25",
        "ApprovedDate": "2026-04-26",
        "PaidDate": "2026-04-30",
        "EmployeeID": "E0188",
        "EmployeeName": "Noah Patel",
        "Department": "Operations",
        "CostCenter": "CC-220",
        "LegalEntity": "US01",
        "ApproverID": "MGR-118",
        "ApproverName": "Grace Morgan",
        "ExpenseEntryID": "EXP-10011",
        "ExpenseType": "Taxi/Rideshare",
        "TransactionDate": "2026-04-20",
        "Vendor": "CityRide",
        "City": "Boston",
        "Country": "US",
        "Currency": "USD",
        "TransactionAmount": "38.50",
        "ReimbursementCurrency": "USD",
        "ReimbursementAmount": "38.50",
        "PaymentType": "Out-of-pocket",
        "BusinessPurpose": "Airport transfer duplicate entered after receipt upload failed",
        "ProjectCode": "PRJ-Q2-OPS",
        "ReceiptAttached": "Y",
        "HasItemizedReceipt": "Y",
        "ExceptionFlag": "N",
        "RiskTag": "Duplicate candidate for S-EXP-005",
    },
    {
        "PopulationRowID": "POP-010",
        "SampleID": "",
        "SelectedForTest": "N",
        "ReportID": "RPT-7813",
        "ReportName": "London customer lodging",
        "ReportStatus": "Approved",
        "PaymentStatus": "Paid",
        "ReportSubmitDate": "2026-04-28",
        "ApprovedDate": "2026-04-29",
        "PaidDate": "2026-05-02",
        "EmployeeID": "E0042",
        "EmployeeName": "Maya Chen",
        "Department": "Sales",
        "CostCenter": "CC-410",
        "LegalEntity": "US01",
        "ApproverID": "MGR-102",
        "ApproverName": "Oliver Grant",
        "ExpenseEntryID": "EXP-10012",
        "ExpenseType": "Hotel/Lodging",
        "TransactionDate": "2026-04-26",
        "Vendor": "King Street Hotel",
        "City": "London",
        "Country": "GB",
        "Currency": "USD",
        "TransactionAmount": "285.00",
        "ReimbursementCurrency": "USD",
        "ReimbursementAmount": "285.00",
        "PaymentType": "Corporate Card",
        "BusinessPurpose": "Lodging for UK renewal negotiation",
        "ProjectCode": "PRJ-CUST-RENEW",
        "ReceiptAttached": "Y",
        "HasItemizedReceipt": "Y",
        "ExceptionFlag": "N",
        "RiskTag": "Nonselected within cap",
    },
    {
        "PopulationRowID": "POP-011",
        "SampleID": "",
        "SelectedForTest": "N",
        "ReportID": "RPT-7814",
        "ReportName": "Team office supplies",
        "ReportStatus": "Approved",
        "PaymentStatus": "Paid",
        "ReportSubmitDate": "2026-04-27",
        "ApprovedDate": "2026-04-28",
        "PaidDate": "2026-05-01",
        "EmployeeID": "E0520",
        "EmployeeName": "Priya Shah",
        "Department": "Product",
        "CostCenter": "CC-310",
        "LegalEntity": "US01",
        "ApproverID": "MGR-145",
        "ApproverName": "Kenji Ito",
        "ExpenseEntryID": "EXP-10013",
        "ExpenseType": "Office Supplies/IT Equipment",
        "TransactionDate": "2026-04-25",
        "Vendor": "OfficeHub",
        "City": "San Jose",
        "Country": "US",
        "Currency": "USD",
        "TransactionAmount": "119.42",
        "ReimbursementCurrency": "USD",
        "ReimbursementAmount": "119.42",
        "PaymentType": "Corporate Card",
        "BusinessPurpose": "Whiteboard markers and notebooks for sprint planning",
        "ProjectCode": "PRJ-PROD-ANALYTICS",
        "ReceiptAttached": "Y",
        "HasItemizedReceipt": "Y",
        "ExceptionFlag": "N",
        "RiskTag": "Nonselected low value",
    },
    {
        "PopulationRowID": "POP-012",
        "SampleID": "",
        "SelectedForTest": "N",
        "ReportID": "RPT-7815",
        "ReportName": "Executive airfare exception",
        "ReportStatus": "Approved",
        "PaymentStatus": "Paid",
        "ReportSubmitDate": "2026-04-30",
        "ApprovedDate": "2026-05-01",
        "PaidDate": "2026-05-04",
        "EmployeeID": "E0007",
        "EmployeeName": "Sara Bennett",
        "Department": "Executive",
        "CostCenter": "CC-100",
        "LegalEntity": "US01",
        "ApproverID": "VP-001",
        "ApproverName": "Alicia Gomez",
        "ExpenseEntryID": "EXP-10014",
        "ExpenseType": "Airfare",
        "TransactionDate": "2026-04-27",
        "Vendor": "Global Air",
        "City": "New York",
        "Country": "US",
        "Currency": "USD",
        "TransactionAmount": "1280.00",
        "ReimbursementCurrency": "USD",
        "ReimbursementAmount": "1280.00",
        "PaymentType": "Corporate Card",
        "BusinessPurpose": "Board meeting travel",
        "ProjectCode": "PRJ-BOARD",
        "ReceiptAttached": "Y",
        "HasItemizedReceipt": "Y",
        "ExceptionFlag": "Y",
        "RiskTag": "Nonselected approved exception",
    },
]


selection_reasons = {
    "S-EXP-001": "Positive control sample for airfare.",
    "S-EXP-002": "High lodging amount; expected cap exception.",
    "S-EXP-003": "Low individual meal below receipt threshold.",
    "S-EXP-004": "Client entertainment requires attendee detail.",
    "S-EXP-005": "Duplicate risk identified by same employee/vendor/date/amount.",
    "S-EXP-006": "Mileage support mismatch risk.",
    "S-EXP-007": "IT equipment over procurement approval threshold.",
    "S-EXP-008": "High value conference fee with expected preapproval.",
}


sample_specific_expectations = {
    "S-EXP-001": {
        "common": {
            "ATTR-01": ("Pass", "", "Export, report, and airfare itinerary agree."),
            "ATTR-02": ("Pass", "", "Report is Approved and Paid."),
            "ATTR-03": ("Pass", "", "Purpose identifies customer renewal meetings."),
            "ATTR-04": ("Pass", "", "Itinerary supports traveler, date, vendor, and USD 418.60 fare."),
            "ATTR-05": ("Pass", "", "Manager approval after submission and before reimbursement."),
            "ATTR-06": ("N/A", "", "No policy exception required."),
            "ATTR-07": ("Pass", "", "No duplicate in export population."),
            "ATTR-08": ("Pass", "", "Sales cost center and customer renewal project align."),
        },
        "rules": {
            "AIR-01": ("Pass", "", "Itinerary shows economy class."),
            "AIR-02": ("Pass", "", "Itinerary shows traveler, route, dates, ticket number, and total fare."),
        },
    },
    "S-EXP-002": {
        "common": {
            "ATTR-01": ("Pass", "", "Export and Concur report metadata agree."),
            "ATTR-02": ("Pass", "", "Report is Approved and Paid."),
            "ATTR-03": ("Pass", "", "Purpose identifies Q2 planning workshop."),
            "ATTR-04": ("Pass", "", "Hotel folio supports total USD 690.00."),
            "ATTR-05": ("Pass", "", "Manager approval present."),
            "ATTR-06": ("Fail", "EXC-MISSING-APPROVAL", "Nightly room rate exceeds domestic cap and no exception approval is attached."),
            "ATTR-07": ("Pass", "", "No duplicate in export population."),
            "ATTR-08": ("Pass", "", "Operations cost center and Q2 planning project align."),
        },
        "rules": {
            "HOT-01": ("Fail", "HOTEL-CAP", "Room rate is USD 310.00 per night versus USD 250.00 domestic cap; exception approval absent."),
            "HOT-02": ("Pass", "", "Folio itemizes room, taxes, and total."),
        },
    },
    "S-EXP-003": {
        "common": {
            "ATTR-01": ("Pass", "", "Export and report metadata agree."),
            "ATTR-02": ("Pass", "", "Report is Approved and Paid."),
            "ATTR-03": ("Pass", "", "Purpose identifies emergency customer installation."),
            "ATTR-04": ("Pass", "", "Receipt supports vendor, date, and USD 48.23 amount."),
            "ATTR-05": ("Pass", "", "Manager approval present."),
            "ATTR-06": ("N/A", "", "No policy exception required."),
            "ATTR-07": ("Pass", "", "No duplicate in export population."),
            "ATTR-08": ("Pass", "", "Field service cost center and Alpine project align."),
        },
        "rules": {
            "MEAL-01": ("Pass", "", "Meal is below USD 60 daily cap."),
            "MEAL-02": ("Pass", "", "Receipt is attached, although amount is below USD 75 receipt threshold."),
        },
    },
    "S-EXP-004": {
        "common": {
            "ATTR-01": ("Pass", "", "Export and report metadata agree."),
            "ATTR-02": ("Pass", "", "Report is Approved and Paid."),
            "ATTR-03": ("Fail", "PURPOSE-VAGUE", "Business purpose says only 'Client dinner' and does not identify customer, deal, or business topic."),
            "ATTR-04": ("Pass", "", "Restaurant receipt supports vendor, date, and amount."),
            "ATTR-05": ("Pass", "", "Manager approval present."),
            "ATTR-06": ("N/A", "", "No formal exception requested."),
            "ATTR-07": ("Pass", "", "No duplicate in export population."),
            "ATTR-08": ("Pass", "", "Sales cost center and renewal project are reasonable."),
        },
        "rules": {
            "ENT-01": ("Fail", "ATTENDEE-INCOMPLETE", "Attendee file lists only generic customer team and lacks required names/company/roles."),
            "ENT-02": ("Pass", "", "Itemized receipt is attached."),
        },
    },
    "S-EXP-005": {
        "common": {
            "ATTR-01": ("Pass", "", "Export and report metadata agree."),
            "ATTR-02": ("Pass", "", "Report is Approved and Paid."),
            "ATTR-03": ("Pass", "", "Purpose identifies airport transfer for Q2 workshop."),
            "ATTR-04": ("Pass", "", "Rideshare receipt supports date, vendor, and amount."),
            "ATTR-05": ("Pass", "", "Manager approval present."),
            "ATTR-06": ("N/A", "", "No policy exception required."),
            "ATTR-07": ("Fail", "DUPLICATE-CANDIDATE", "Export includes EXP-10011 for same employee, vendor, date, and amount."),
            "ATTR-08": ("Pass", "", "Operations cost center and Q2 planning project align."),
        },
        "rules": {
            "TAXI-01": ("Pass", "", "Receipt includes ride date, vendor, origin, destination, and amount."),
            "TAXI-02": ("Pass", "", "Tip is USD 5.00 on USD 28.50 fare, under 20%."),
        },
    },
    "S-EXP-006": {
        "common": {
            "ATTR-01": ("Pass", "", "Export and report metadata agree."),
            "ATTR-02": ("Pass", "", "Report is Approved and Paid."),
            "ATTR-03": ("Pass", "", "Purpose identifies DesertCare go-live support."),
            "ATTR-04": ("Fail", "SUPPORT-MISMATCH", "Route support shows 82 miles but claim uses 120 miles."),
            "ATTR-05": ("Pass", "", "Manager approval present."),
            "ATTR-06": ("N/A", "", "No policy exception requested."),
            "ATTR-07": ("Pass", "", "No duplicate in export population."),
            "ATTR-08": ("Pass", "", "Customer Success cost center and project align."),
        },
        "rules": {
            "MIL-01": ("Pass", "", "USD 80.40 equals 120 miles x USD 0.67."),
            "MIL-02": ("Fail", "MILEAGE-UNSUPPORTED", "Claimed 120 miles exceeds route support of 82 miles without approval."),
        },
    },
    "S-EXP-007": {
        "common": {
            "ATTR-01": ("Pass", "", "Export and report metadata agree."),
            "ATTR-02": ("Pass", "", "Report is Approved and Paid."),
            "ATTR-03": ("Pass", "", "Purpose identifies monitor for product analytics workstation."),
            "ATTR-04": ("Pass", "", "Receipt supports vendor, date, and USD 642.15 amount."),
            "ATTR-05": ("Pass", "", "Manager approval present."),
            "ATTR-06": ("Fail", "PROCUREMENT-MISSING", "Procurement approval required for IT equipment over USD 500 but not attached."),
            "ATTR-07": ("Pass", "", "No duplicate in export population."),
            "ATTR-08": ("Pass", "", "Product cost center and analytics project align."),
        },
        "rules": {
            "IT-01": ("Fail", "PROCUREMENT-MISSING", "Amount exceeds USD 500 and procurement approval is missing."),
            "IT-02": ("Pass", "", "Receipt and report indicate business-use monitor."),
        },
    },
    "S-EXP-008": {
        "common": {
            "ATTR-01": ("Pass", "", "Export and report metadata agree."),
            "ATTR-02": ("Pass", "", "Report is Approved and Paid."),
            "ATTR-03": ("Pass", "", "Purpose identifies data governance conference and roadmap."),
            "ATTR-04": ("Pass", "", "Invoice supports vendor, date, and USD 950.00 amount."),
            "ATTR-05": ("Pass", "", "Manager approval present."),
            "ATTR-06": ("Pass", "", "High-value training preapproval is attached before registration."),
            "ATTR-07": ("Pass", "", "No duplicate in export population."),
            "ATTR-08": ("Pass", "", "Data Analytics cost center and project align."),
        },
        "rules": {
            "TRN-01": ("Pass", "", "Preapproval dated before registration is attached."),
            "TRN-02": ("Pass", "", "Agenda and registration confirmation support business relevance."),
        },
    },
}


related_evidence_specs = {
    "S-EXP-001": [
        {
            "name": "S-EXP-001_airfare_itinerary",
            "title": "Pacific Air E-Ticket Receipt",
            "rows": [
                ("Traveler", "Maya Chen"),
                ("Ticket No.", "016-8874213901"),
                ("Route", "SEA to PDX to SEA"),
                ("Travel Date", "2026-04-10"),
                ("Cabin", "Economy"),
                ("Fare Total", "USD 418.60"),
                ("Business Purpose", "Customer renewal meetings with Cascade Health and Northstar Labs"),
            ],
            "description": "Airfare itinerary for sample S-EXP-001.",
            "instruction": "Locate traveler, route, travel date, economy cabin class, ticket number, and total fare USD 418.60.",
        }
    ],
    "S-EXP-002": [
        {
            "name": "S-EXP-002_hotel_folio",
            "title": "Grand Harbor Hotel Folio",
            "rows": [
                ("Guest", "Noah Patel"),
                ("Stay Dates", "2026-04-07 to 2026-04-09"),
                ("Room Rate", "USD 310.00 per night x 2 nights"),
                ("Taxes", "USD 70.00"),
                ("Total", "USD 690.00"),
                ("Exception Approval", "Not attached"),
                ("Policy Cap", "Domestic lodging cap USD 250.00 per night excluding taxes"),
            ],
            "description": "Hotel folio showing room rate over domestic cap.",
            "instruction": "Locate room rate USD 310.00 per night, total USD 690.00, and the note that exception approval is not attached.",
        }
    ],
    "S-EXP-003": [
        {
            "name": "S-EXP-003_meal_receipt",
            "title": "Bento Kitchen Receipt",
            "rows": [
                ("Date", "2026-04-12"),
                ("Cardholder", "Lena Brooks"),
                ("Items", "Dinner entree, tea, tax"),
                ("Total", "USD 48.23"),
                ("Business Purpose", "Dinner during emergency customer installation at Alpine Medical"),
            ],
            "description": "Individual meal receipt below daily cap.",
            "instruction": "Locate vendor Bento Kitchen, transaction date 2026-04-12, and total USD 48.23.",
        }
    ],
    "S-EXP-004": [
        {
            "name": "S-EXP-004_restaurant_receipt",
            "title": "Sakura Grill Itemized Receipt",
            "rows": [
                ("Date", "2026-04-18"),
                ("Items", "Dinner entrees, appetizers, non-alcoholic beverages"),
                ("Subtotal", "USD 260.00"),
                ("Tax", "USD 25.00"),
                ("Total", "USD 285.00"),
            ],
            "description": "Itemized client entertainment restaurant receipt.",
            "instruction": "Locate Sakura Grill, date 2026-04-18, itemized meal details, and total USD 285.00.",
        }
    ],
    "S-EXP-005": [
        {
            "name": "S-EXP-005_cityride_receipt",
            "title": "CityRide Receipt",
            "rows": [
                ("Date", "2026-04-20 07:14"),
                ("Rider", "Noah Patel"),
                ("Origin", "Grand Harbor Hotel, Boston"),
                ("Destination", "Boston Logan Airport"),
                ("Fare", "USD 28.50"),
                ("Tip", "USD 5.00"),
                ("Taxes and fees", "USD 5.00"),
                ("Total", "USD 38.50"),
            ],
            "description": "Rideshare receipt for airport transfer.",
            "instruction": "Locate ride date, origin, destination, fare, tip, and total USD 38.50.",
        }
    ],
    "S-EXP-006": [
        {
            "name": "S-EXP-006_route_support",
            "title": "Mileage Route Support",
            "rows": [
                ("Employee", "Rafael Diaz"),
                ("Trip", "Home office to DesertCare customer site, round trip"),
                ("Supported Route Distance", "82 miles"),
                ("Claimed Distance", "120 miles"),
                ("Mileage Rate", "USD 0.67 per mile"),
                ("Reimbursed Amount", "USD 80.40"),
                ("Exception Approval", "Not attached"),
            ],
            "description": "Route support showing claimed miles exceed supported route distance.",
            "instruction": "Locate supported route distance 82 miles, claimed distance 120 miles, mileage rate USD 0.67, and reimbursed amount USD 80.40.",
        }
    ],
    "S-EXP-007": [
        {
            "name": "S-EXP-007_techmart_receipt",
            "title": "TechMart Receipt",
            "rows": [
                ("Date", "2026-04-23"),
                ("Purchaser", "Priya Shah"),
                ("Item", "34-inch monitor, USB-C dock"),
                ("Total", "USD 642.15"),
                ("Procurement Approval", "Not attached"),
                ("Asset Assignment", "Assigned to Priya Shah for product analytics workstation"),
            ],
            "description": "IT equipment receipt over procurement approval threshold.",
            "instruction": "Locate item description, total USD 642.15, and Procurement Approval: Not attached.",
        }
    ],
    "S-EXP-008": [
        {
            "name": "S-EXP-008_datacon_invoice",
            "title": "DataCon 2026 Registration Invoice",
            "rows": [
                ("Registrant", "Emma Wilson"),
                ("Conference", "DataCon 2026 - Data Governance Track"),
                ("Registration Date", "2026-04-24"),
                ("Conference Dates", "2026-06-10 to 2026-06-12"),
                ("Amount", "USD 950.00"),
                ("Agenda", "Data lineage, governance controls, analytics roadmap workshops"),
            ],
            "description": "Conference invoice and agenda support.",
            "instruction": "Locate registrant, conference name, amount USD 950.00, registration date, and agenda topics.",
        },
        {
            "name": "S-EXP-008_training_preapproval",
            "title": "Training Preapproval",
            "rows": [
                ("Employee", "Emma Wilson"),
                ("Training", "DataCon 2026"),
                ("Requested Amount", "USD 950.00"),
                ("Approval Date", "2026-04-15"),
                ("Approver", "Victor Allen"),
                ("Decision", "Approved before registration"),
            ],
            "description": "Manager preapproval for high-value conference expense.",
            "instruction": "Locate approval date 2026-04-15, approver Victor Allen, and decision Approved before registration.",
        },
    ],
}


def report_path_for(sample: dict[str, str]) -> Path:
    return REPORT_DIR / f"{sample['SampleID']}_{sample['ReportID']}_concur_report.pdf"


def write_csv(path: Path, rows: list[dict[str, str]], fieldnames: list[str] | None = None) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    if fieldnames is None:
        fieldnames = list(rows[0].keys()) if rows else []
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def write_json(path: Path, payload: object) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def draw_document(title: str, subtitle: str, rows: list[tuple[str, str]], footer: str = "") -> Image.Image:
    im = Image.new("RGB", (1700, 2200), "#ffffff")
    draw = ImageDraw.Draw(im)
    draw.rectangle((0, 0, 1700, 165), fill="#17324d")
    draw.text((70, 48), title, font=FONTS["title"], fill="#ffffff")
    draw.text((72, 123), subtitle, font=FONTS["small"], fill="#dbeafe")
    y = 225
    row_h = 92
    for idx, (label, value) in enumerate(rows):
        fill = "#f8fafc" if idx % 2 == 0 else "#ffffff"
        draw.rectangle((70, y, 1630, y + row_h), fill=fill, outline="#cbd5e1", width=2)
        draw.rectangle((70, y, 470, y + row_h), fill="#e2e8f0", outline="#cbd5e1", width=2)
        draw_wrapped(draw, label, (95, y + 18), max_width_chars=28, font_obj=FONTS["small"], fill="#0f172a", line_height=26)
        draw_wrapped(draw, value, (500, y + 18), max_width_chars=78, font_obj=FONTS["small"], fill="#111827", line_height=26)
        y += row_h
    if footer:
        y += 50
        draw.rectangle((70, y, 1630, y + 150), fill="#fef3c7", outline="#f59e0b", width=2)
        draw_wrapped(draw, footer, (95, y + 25), max_width_chars=100, font_obj=FONTS["small"], fill="#78350f", line_height=28)
    return im


def save_pdf_from_image(image: Image.Image, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    image.save(path, "PDF", resolution=144.0)
    png_path = path.with_suffix(".png")
    image.save(png_path)


def create_concur_report(sample: dict[str, str], related_files: list[str]) -> None:
    miles_note = ""
    if sample["SampleID"] == "S-EXP-006":
        miles_note = "Claimed miles: 120; mileage rate: USD 0.67; calculated reimbursement: USD 80.40"
    cabin_note = "Cabin class: Economy" if sample["ExpenseType"] == "Airfare" else ""
    rows = [
        ("Report ID", sample["ReportID"]),
        ("Report Name", sample["ReportName"]),
        ("Report Status", sample["ReportStatus"]),
        ("Payment Status", sample["PaymentStatus"]),
        ("Submitted / Approved / Paid", f"{sample['ReportSubmitDate']} / {sample['ApprovedDate']} / {sample['PaidDate']}"),
        ("Employee", f"{sample['EmployeeID']} - {sample['EmployeeName']}"),
        ("Department / Cost Center", f"{sample['Department']} / {sample['CostCenter']}"),
        ("Approver", f"{sample['ApproverID']} - {sample['ApproverName']}"),
        ("Entry ID", sample["ExpenseEntryID"]),
        ("Expense Type", sample["ExpenseType"]),
        ("Transaction Date", sample["TransactionDate"]),
        ("Vendor / City", f"{sample['Vendor']} / {sample['City']}, {sample['Country']}"),
        ("Amount", f"{sample['Currency']} {sample['TransactionAmount']} reimbursed as {sample['ReimbursementCurrency']} {sample['ReimbursementAmount']}"),
        ("Payment Type", sample["PaymentType"]),
        ("Business Purpose", sample["BusinessPurpose"]),
        ("Project / Legal Entity", f"{sample['ProjectCode']} / {sample['LegalEntity']}"),
        ("Receipt Attached", sample["ReceiptAttached"]),
        ("Itemized Receipt", sample["HasItemizedReceipt"]),
        ("Exception Flag", sample["ExceptionFlag"]),
        ("Related Attachments", "; ".join(related_files)),
    ]
    if cabin_note:
        rows.append(("Airfare Details", cabin_note))
    if miles_note:
        rows.append(("Mileage Details", miles_note))
    rows.extend(
        [
            ("Audit Note", sample["RiskTag"]),
            ("Approval Trail", f"Submitted by {sample['EmployeeName']} on {sample['ReportSubmitDate']}; approved by {sample['ApproverName']} on {sample['ApprovedDate']}."),
        ]
    )
    image = draw_document("Concur Expense Report", f"{sample['SampleID']} | {sample['ReportID']}", rows)
    save_pdf_from_image(image, report_path_for(sample))


def create_related_pdf(sample_id: str, spec: dict[str, object]) -> Path:
    name = str(spec["name"])
    path = RELATED_DIR / f"{name}.pdf"
    image = draw_document(
        str(spec["title"]),
        f"Evidence for {sample_id}",
        [(str(a), str(b)) for a, b in spec["rows"]],  # type: ignore[index]
    )
    save_pdf_from_image(image, path)
    return path


def write_related_support_csvs() -> dict[str, Path]:
    attendees_path = RELATED_DIR / "S-EXP-004_attendees.csv"
    write_csv(
        attendees_path,
        [
            {"SampleID": "S-EXP-004", "AttendeeName": "Maya Chen", "Company": "Internal", "Role": "Account Executive", "BusinessRelationship": "Host"},
            {"SampleID": "S-EXP-004", "AttendeeName": "Customer team", "Company": "", "Role": "", "BusinessRelationship": ""},
        ],
        ["SampleID", "AttendeeName", "Company", "Role", "BusinessRelationship"],
    )
    duplicate_path = RELATED_DIR / "S-EXP-005_duplicate_candidates.csv"
    duplicate_rows = [
        {
            key: sample[key]
            for key in [
                "PopulationRowID",
                "SampleID",
                "ReportID",
                "EmployeeID",
                "EmployeeName",
                "ExpenseEntryID",
                "ExpenseType",
                "TransactionDate",
                "Vendor",
                "TransactionAmount",
                "BusinessPurpose",
            ]
        }
        for sample in samples
        if sample["ExpenseEntryID"] in {"EXP-10005", "EXP-10011"}
    ]
    write_csv(
        duplicate_path,
        duplicate_rows,
        [
            "PopulationRowID",
            "SampleID",
            "ReportID",
            "EmployeeID",
            "EmployeeName",
            "ExpenseEntryID",
            "ExpenseType",
            "TransactionDate",
            "Vendor",
            "TransactionAmount",
            "BusinessPurpose",
        ],
    )
    mileage_path = RELATED_DIR / "S-EXP-006_route_support.csv"
    write_csv(
        mileage_path,
        [
            {"SampleID": "S-EXP-006", "ClaimedMiles": "120", "SupportedRouteMiles": "82", "RatePerMile": "0.67", "ClaimedAmount": "80.40", "SupportedAmount": "54.94", "ExceptionApproval": "Not attached"}
        ],
        ["SampleID", "ClaimedMiles", "SupportedRouteMiles", "RatePerMile", "ClaimedAmount", "SupportedAmount", "ExceptionApproval"],
    )
    return {
        "S-EXP-004": attendees_path,
        "S-EXP-005": duplicate_path,
        "S-EXP-006": mileage_path,
    }


def enrich_samples_with_files(evidence_by_sample: dict[str, list[EvidenceFile]]) -> None:
    for sample in samples:
        if sample["SelectedForTest"] == "Y":
            sample["ReportFile"] = rel(report_path_for(sample))
            related = [ev.file for ev in evidence_by_sample[sample["SampleID"]] if ev.evidence_type != "Concur Report"]
            sample["RelatedFiles"] = "; ".join(related)
        else:
            sample["ReportFile"] = ""
            sample["RelatedFiles"] = ""


def build_evidence() -> dict[str, list[EvidenceFile]]:
    evidence_by_sample: dict[str, list[EvidenceFile]] = {sample["SampleID"]: [] for sample in samples if sample["SelectedForTest"] == "Y"}
    support_csvs = write_related_support_csvs()

    for sample in samples:
        if sample["SelectedForTest"] != "Y":
            continue
        sid = sample["SampleID"]
        related_files: list[str] = []
        for spec in related_evidence_specs[sid]:
            pdf_path = create_related_pdf(sid, spec)
            related_files.append(rel(pdf_path))
            evidence_by_sample[sid].append(
                EvidenceFile(
                    sample_id=sid,
                    file=rel(pdf_path),
                    evidence_type="Related File",
                    description=str(spec["description"]),
                    capture_instruction=str(spec["instruction"]),
                )
            )
        if sid in support_csvs:
            csv_path = support_csvs[sid]
            if sid == "S-EXP-004":
                desc = "Attendee list with incomplete client attendee detail."
                instr = "Review attendee names, company, role, and business relationship; identify that external attendee details are incomplete."
            elif sid == "S-EXP-005":
                desc = "Duplicate candidate export rows for same employee/vendor/date/amount."
                instr = "Compare EXP-10005 and EXP-10011 and identify duplicate risk by same employee, vendor, date, and amount."
            else:
                desc = "Mileage route support CSV showing claimed miles versus supported miles."
                instr = "Compare claimed miles 120 to supported route miles 82 and calculate unsupported excess miles."
            related_files.append(rel(csv_path))
            evidence_by_sample[sid].append(EvidenceFile(sid, rel(csv_path), "Related File", desc, instr))
        create_concur_report(sample, related_files)
        evidence_by_sample[sid].insert(
            0,
            EvidenceFile(
                sample_id=sid,
                file=rel(report_path_for(sample)),
                evidence_type="Concur Report",
                description=f"Concur expense report for {sid}.",
                capture_instruction="Locate report ID, employee, report status, approval trail, expense entry ID, expense type, date, vendor, amount, business purpose, project, receipt indicator, and exception flag.",
            ),
        )
    return evidence_by_sample


def build_expected_results(evidence_by_sample: dict[str, list[EvidenceFile]]) -> list[dict[str, str]]:
    attr_by_id = {attr["attribute_id"]: attr for attr in common_attributes}
    rules_by_id = {rule["rule_id"]: rule for rule in expense_type_rules}
    rows: list[dict[str, str]] = []
    selected = [sample for sample in samples if sample["SelectedForTest"] == "Y"]

    def result_label(value: str) -> str:
        if value == "Pass":
            return "OK"
        if value == "Fail":
            return "NG"
        return value

    for sample in selected:
        sid = sample["SampleID"]
        expected = sample_specific_expectations[sid]
        primary_evidence = "; ".join(ev.file for ev in evidence_by_sample[sid])
        for attr_id, (result, code, note) in expected["common"].items():
            attr = attr_by_id[attr_id]
            rows.append(
                {
                    "SampleID": sid,
                    "ReportID": sample["ReportID"],
                    "ExpenseEntryID": sample["ExpenseEntryID"],
                    "ExpenseType": sample["ExpenseType"],
                    "TestID": attr_id,
                    "CheckCategory": "Common Attribute",
                    "CheckName": attr["attribute_name"],
                    "Requirement": attr["requirement"],
                    "ExpectedResult": result_label(result),
                    "ExpectedExceptionCode": code,
                    "ExpectedNotes": note,
                    "PrimaryEvidence": primary_evidence,
                }
            )
        for rule_id, (result, code, note) in expected["rules"].items():
            rule = rules_by_id[rule_id]
            rows.append(
                {
                    "SampleID": sid,
                    "ReportID": sample["ReportID"],
                    "ExpenseEntryID": sample["ExpenseEntryID"],
                    "ExpenseType": sample["ExpenseType"],
                    "TestID": rule_id,
                    "CheckCategory": "Expense Type Rule",
                    "CheckName": rule["rule_name"],
                    "Requirement": rule["requirement"],
                    "ExpectedResult": result_label(result),
                    "ExpectedExceptionCode": code,
                    "ExpectedNotes": note,
                    "PrimaryEvidence": primary_evidence,
                }
            )
    return rows


def _write_policy_documents() -> None:
    attr_lines: list[str] = []
    for attr in common_attributes:
        attr_lines.extend(
            [
                f"### {attr['attribute_id']} - {attr['attribute_name']}",
                f"- Requirement: {attr['requirement']}",
                f"- Evidence sources: {attr['evidence_sources']}",
                "- OK basis: Mark OK when the requirement is supported by the Concur export, Concur report, and related evidence. Mark NG when the evidence contradicts the requirement or required evidence is missing. Mark N/A only when the expense type or fact pattern does not require the control.",
                "",
            ]
        )

    by_type: dict[str, list[dict[str, str]]] = {}
    for rule in expense_type_rules:
        by_type.setdefault(rule["expense_type"], []).append(rule)
    rule_extract: list[str] = []
    for expense_type, rules in by_type.items():
        rule_extract.extend([f"### {expense_type}", ""])
        for rule in rules:
            rule_extract.extend(
                [
                    f"- {rule['rule_id']} - {rule['rule_name']}",
                    f"  - Requirement: {rule['requirement']}",
                    f"  - Threshold: {rule['threshold']}",
                    f"  - Required evidence: {rule['required_evidence']}",
                ]
            )
        rule_extract.append("")

    main_policy_lines = [
        "# Employee Travel and Expense Policy",
        "",
        "Document ID: FIN-T&E-2026-04",
        "Owner: Finance Operations / Global Business Services",
        "Effective date: 2026-04-01",
        "Applies to: Employees, contractors with reimbursable travel rights, and managers approving expense reports",
        "System of record: Concur Expense",
        "",
        "This synthetic policy is intentionally written like a practical company policy. It contains requirements that are relevant to the current samples as well as surrounding rules, exceptions, approval workflows, and expense types that are not used by the current test samples.",
        "",
        "## 1. Purpose and Scope",
        "",
        "The purpose of this policy is to define reimbursable business expenses, required documentation, approval authority, accounting classification expectations, and audit review standards. Employees are expected to spend company funds prudently and provide enough detail for an independent reviewer to understand the business purpose and support for each expense.",
        "",
        "This policy applies to expenses submitted in Concur, corporate card charges, out-of-pocket reimbursements, travel-related advances, mileage claims, conference fees, client entertainment, meals, lodging, ground transportation, and employee-purchased business equipment. Local law, tax requirements, union agreements, or country addenda may be more restrictive. If a country addendum conflicts with this global policy, the more restrictive requirement applies unless Finance Policy grants a written exception.",
        "",
        "## 2. Definitions",
        "",
        "- Approved report: A Concur report with final workflow status Approved and no unresolved audit hold.",
        "- Paid report: A report with payment status Paid or Scheduled for payment.",
        "- Itemized receipt: A receipt or invoice showing vendor, date, line-item detail, taxes, service charges, and total amount.",
        "- Exception approval: A documented approval for a policy exception, obtained from the required approver level before reimbursement.",
        "- Business purpose: A plain-language explanation that identifies the customer, project, event, meeting, site visit, training, or operational need.",
        "- Duplicate candidate: An expense with the same or highly similar employee, vendor, date, amount, receipt number, itinerary, route, or business purpose.",
        "",
        "## 3. Expense Report Lifecycle",
        "",
        "Employees must submit expense reports within 30 calendar days of the transaction date unless a local addendum requires a shorter deadline. Reports must be approved by an authorized manager after submission and before reimbursement. Employees may not approve their own reports, route reports to a peer solely for convenience, or split expenses to avoid an approval threshold.",
        "",
        "Reports may be reimbursed only when the report status is Approved and the payment status is Paid or Scheduled for payment. Reports with Pending Approval, Sent Back to Employee, Audit Hold, Processor Review, or Not Submitted statuses are not eligible for a completed audit conclusion.",
        "",
        "## 4. General Documentation Standards",
        "",
        "Every expense must be traceable from the Concur export to the Concur report and supporting evidence. The report ID, entry ID, employee, expense type, transaction date, vendor, currency, and reimbursed amount must agree across the available evidence unless the discrepancy is explained in the report comments and approved by Finance Operations.",
        "",
        "The minimum documentation standard is vendor, transaction date, amount, currency, business purpose, report status, payment status, approval trail, cost center, legal entity, and project or allocation when applicable. A card statement alone is not an acceptable itemized receipt when the policy requires line-item support.",
        "",
        "## 5. Common Audit Attributes",
        "",
        "The common audit attributes below are used by Finance Operations and Internal Audit to evaluate sampled expense reports. Some attributes may be not applicable for a given expense type. An attribute is not applicable only when the policy does not require the related control for that expense type and no exception condition is present.",
        "",
        *attr_lines,
        "## 6. Approval Authority and Exception Matrix",
        "",
        "| Situation | Required approval | Timing | Evidence required |",
        "| --- | --- | --- | --- |",
        "| Non-economy airfare | Vice President or above | Before ticketing when practicable, otherwise before reimbursement | Approval memo or Concur approval comment |",
        "| Domestic lodging above cap | Director or above plus Finance Operations review | Before reimbursement | Exception approval and itemized folio |",
        "| International lodging above cap | Regional Finance Director | Before reimbursement | Exception approval and itemized folio |",
        "| Mileage above route support | Direct manager plus Finance Operations | Before reimbursement | Route map, explanation, and approval |",
        "| IT equipment over USD 500 | Procurement approval before purchase | Before purchase | Procurement approval, receipt, and asset/assignment note |",
        "| Training or conference over USD 500 | Direct manager before registration | Before registration | Preapproval memo, registration, agenda |",
        "| Client entertainment over USD 1,000 | Sales VP and Compliance review | Before reimbursement | Attendee list, itemized receipt, compliance approval |",
        "| Gifts, charitable contributions, political events | Compliance | Before commitment | Compliance approval and event detail |",
        "",
        "Absence of an exception flag in Concur does not remove the requirement to obtain approval when the facts show a threshold was exceeded. Conversely, an exception flag with no actual threshold breach should be explained in the report comments.",
        "",
        "## 7. Expense Type Requirements",
        "",
        "The sections below define detailed reimbursement rules by expense type. A reviewer should extract the policy name and requirements that correspond to the selected Expense Type, then use those requirements as the basis for the common attribute evaluation in the workpaper.",
        "",
        "### 7.1 Airfare",
        "",
        "Policy reference AIR-01: Economy or coach class is required unless VP approval is attached for business or first class. Premium economy may be reimbursed only when the flight duration exceeds six hours, the cost is no more than 25% above coach, and manager approval is documented.",
        "",
        "Policy reference AIR-02: Itinerary support must show traveler name, origin, destination, travel dates, ticket number, carrier, cabin class, and total fare. A booking confirmation without ticket number is not sufficient for completed reimbursement testing unless paired with a receipt or e-ticket.",
        "",
        "Airfare change fees are reimbursable only when the change has a documented business reason. Seat selection fees, baggage fees, and priority boarding are reimbursable only when reasonable for business travel and supported by receipt.",
        "",
        "### 7.2 Hotel/Lodging",
        "",
        "Policy reference HOT-01: Nightly room rate excluding taxes must not exceed the applicable cap unless exception approval is attached. For the United States and Canada, the domestic lodging cap is USD 250 per night excluding taxes and mandatory fees. For all other countries not covered by a local addendum, the international lodging cap is USD 300 per night excluding taxes and mandatory fees.",
        "",
        "Policy reference HOT-02: The hotel folio must itemize room rate, taxes, fees, and non-room charges. The folio must show guest name, hotel name, stay dates, and total amount. A credit card slip alone is not sufficient evidence.",
        "",
        "| Location group | Standard cap excluding taxes | Notes |",
        "| --- | ---: | --- |",
        "| United States and Canada | USD 250 | Applies to Boston, Seattle, Denver, Phoenix, San Jose, Chicago, and other non-executive business travel locations unless a city addendum is issued. |",
        "| United Kingdom and Western Europe | USD 300 | Local currency conversion is based on Concur exchange rate on transaction date. |",
        "| High-cost event city override | USD 375 | Only when a Finance-issued event city notice is attached to the report. |",
        "| Conference hotel package | Actual reasonable cost | Allowed only when conference hotel is required or materially cheaper after registration bundle discounts. |",
        "",
        "Non-room charges such as minibar, movies, spa, laundry for trips shorter than five nights, and family guest charges are not reimbursable unless a written business justification and approval are attached.",
        "",
        "### 7.3 Meal - Individual",
        "",
        "Policy reference MEAL-01: Individual meal reimbursement must not exceed USD 60 per person per day unless a country addendum is more restrictive or an approved exception is attached. Tips are included in the meal cap.",
        "",
        "Policy reference MEAL-02: Receipt is required for individual meals greater than USD 75. Even when a receipt is not required by amount, Concur report details must include vendor, date, amount, and business purpose.",
        "",
        "Alcohol for individual meals is not reimbursable unless included in an approved client entertainment event. Room service delivery fees count toward the daily meal cap.",
        "",
        "### 7.4 Client Entertainment",
        "",
        "Policy reference ENT-01: Attendee list must include attendee names, company, role, and business relationship. Generic entries such as 'customer team' or 'client group' are not sufficient unless a separate invite or meeting record identifies each attendee.",
        "",
        "Policy reference ENT-02: Client entertainment requires an itemized receipt regardless of amount. The business purpose must identify the customer or prospect, deal, project, renewal, implementation, or specific relationship objective.",
        "",
        "Entertainment expenses that include government officials, healthcare professionals, charitable organizations, or public-sector employees require Compliance review before reimbursement. Entertainment at adult venues, gambling venues, or political fundraising events is prohibited.",
        "",
        "### 7.5 Taxi/Rideshare",
        "",
        "Policy reference TAXI-01: For rides of USD 25 or more, the receipt must include date, vendor, amount, origin, destination, and business purpose. Airport transfers, customer site transfers, and late-night safety rides are reimbursable when tied to business travel or business need.",
        "",
        "Policy reference TAXI-02: Tip must not exceed 20% of the fare unless a documented reason is approved. Cancellation fees are reimbursable only when the cancellation was caused by business schedule changes or vendor error.",
        "",
        "Duplicate ride claims are common when an employee retries a failed receipt upload. Reviewers should compare employee, vendor, date, amount, route, and receipt ID across the export population.",
        "",
        "### 7.6 Personal Car Mileage",
        "",
        "Policy reference MIL-01: Reimbursement amount equals approved miles multiplied by the current mileage rate. The current standard mileage rate for this test period is USD 0.67 per mile.",
        "",
        "Policy reference MIL-02: Claimed miles must be supported by a route map, trip log, or customer visit record. Claimed miles cannot exceed supported route distance without documented approval. Commuting from home to the normal office location is not reimbursable.",
        "",
        "Parking and tolls may be reimbursed separately when receipts are attached and the travel is for a reimbursable business trip. Fuel is not reimbursable for personal car mileage claims because the mileage rate already includes fuel and vehicle costs.",
        "",
        "### 7.7 Office Supplies/IT Equipment",
        "",
        "Policy reference IT-01: IT equipment over USD 500 requires procurement approval before purchase. This includes monitors, laptops, tablets, docking stations, network equipment, phones, and other devices that may require inventory or security review.",
        "",
        "Policy reference IT-02: Purchased item must be for business use and assigned to a company user or asset inventory when applicable. Consumable office supplies below USD 250 generally do not require procurement approval, but receipts are still required.",
        "",
        "Personal accessories, decorative items, and home office furniture are reimbursable only when covered by a written remote-work allowance or accommodation approval.",
        "",
        "### 7.8 Training/Conference",
        "",
        "Policy reference TRN-01: Training or conference expense over USD 500 requires manager preapproval before registration. The preapproval must identify the event name, expected cost, business relevance, and approving manager.",
        "",
        "Policy reference TRN-02: Agenda or registration confirmation must support business relevance and attendance. Optional social events, guest passes, or recreational add-ons are not reimbursable unless explicitly approved as business development activity.",
        "",
        "### 7.9 Other Expense Types Not Used by Current Samples",
        "",
        "Parking and tolls require receipts over USD 25 and must relate to reimbursable business travel. Mobile phone reimbursement is governed by the monthly telecom allowance policy and is not reimbursed through ad hoc Concur reports unless approved by HR. Gifts require Compliance approval and are subject to recipient limits. Relocation expenses require HR mobility approval and are charged to designated relocation accounts. Cash advances must be cleared within 15 days of trip completion. Recruiting meals are governed by the recruiting operations manual and require candidate name, role, and requisition number.",
        "",
        "## 8. Duplicate Review Guidance",
        "",
        "Duplicate testing should consider exact matches and near matches. Same employee, same vendor, same date, same amount, same ticket number, same folio number, same ride route, or same receipt upload name should be treated as potential duplicate indicators. A duplicate candidate is NG for duplicate expense check unless the reviewer can document that the transactions are distinct and both are valid.",
        "",
        "## 9. Accounting Classification",
        "",
        "Expense coding must be reasonable for the employee department, legal entity, cost center, project code, customer project, and business purpose. Sales customer visits generally code to customer renewal or sales project codes. Field service installation expenses generally code to implementation or customer success projects. Product analytics equipment generally codes to product or engineering cost centers. Training and conference fees generally code to learning, department training, or approved project codes.",
        "",
        "## 10. Appendix - Expense Type Rule Extract",
        "",
        *rule_extract,
        "## 11. Appendix - Sample Workpaper Extraction Guidance",
        "",
        "When completing a workpaper, populate Policy Name with the title of the source policy or manual, such as Employee Travel and Expense Policy. Populate Requirements with the specific policy references and threshold language that support the sample conclusion. Do not copy every unrelated paragraph; extract the rules relevant to the selected Expense Type and the attributes being evaluated.",
        "",
        "For example, a Hotel/Lodging sample should normally extract HOT-01 and HOT-02, the applicable nightly cap, folio requirements, and any exception approval requirement. A Taxi/Rideshare sample should normally extract TAXI-01 and TAXI-02, including ride detail requirements and tip threshold. If an attribute is not applicable because no exception rule applies, Requirements should explain why the attribute is N/A.",
        "",
        "## 12. Change Log",
        "",
        "| Version | Date | Change |",
        "| --- | --- | --- |",
        "| 2026.04 | 2026-04-01 | Annual refresh of lodging caps, mileage rate, and preapproval matrix. |",
        "| 2026.02 | 2026-02-15 | Added duplicate ride claim guidance and remote equipment assignment language. |",
        "| 2025.11 | 2025-11-01 | Clarified client entertainment attendee requirements. |",
        "",
    ]
    (POLICY_DIR / "employee_expense_policy.md").write_text("\n".join(main_policy_lines), encoding="utf-8")

    jp_addendum_lines = [
        "# Travel Expense Manual - Japan Lodging Addendum",
        "",
        "Document ID: JP-T&E-LODGE-2026-01",
        "Owner: Japan Finance Operations",
        "Effective date: 2026-01-01",
        "",
        "This addendum supplements the Employee Travel and Expense Policy for lodging in Japan. It is included in the test data to provide a realistic reference document for filled workpaper examples and local-policy extraction tests.",
        "",
        "## 1. Local Lodging Caps",
        "",
        "| City or area | Room rate cap excluding taxes | Currency presentation | Exception approver |",
        "| --- | ---: | --- | --- |",
        "| Tokyo 23 wards | USD 100 per night | USD equivalent or local JPY converted in Concur | Japan Finance Manager |",
        "| Yokohama / Kawasaki | USD 95 per night | USD equivalent or local JPY converted in Concur | Japan Finance Manager |",
        "| Osaka / Kyoto / Kobe | USD 90 per night | USD equivalent or local JPY converted in Concur | Japan Finance Manager |",
        "| Other Japan locations | USD 80 per night | USD equivalent or local JPY converted in Concur | Japan Finance Manager |",
        "",
        "For Tokyo lodging, room rate excluding taxes must be USD 100 or less per night unless exception approval is attached. The hotel folio must itemize room rate and taxes. If the rate is within the cap, policy exception approval is not required and the exception approval attribute may be N/A.",
        "",
        "## 2. Local Evidence Requirements",
        "",
        "A hotel folio must show hotel name, guest name, stay dates, room rate, taxes, service fees, and total amount. A credit card receipt is not sufficient by itself. If the folio is in Japanese, reviewers may use the English hotel booking confirmation only to supplement the folio, not to replace it.",
        "",
        "## 3. Example Interpretation",
        "",
        "If a Tokyo hotel folio shows one night with room rate USD 96 excluding tax, the lodging cap requirement is met because USD 96 is less than or equal to the USD 100 cap. Preapproval is not required. The reviewer should still confirm report approval, payment status, business purpose, amount support, duplicate status, and accounting classification under the global common attributes.",
        "",
    ]
    (POLICY_DIR / "travel_expense_manual_japan_lodging_addendum.md").write_text(
        "\n".join(jp_addendum_lines),
        encoding="utf-8",
    )


def write_markdown_assets() -> None:
    _write_policy_documents()

    task_lines = [
        "# AI Agent Test Brief - Employee Expense",
        "",
        "Use this dataset to test whether an audit AI agent can perform Employee Expense sample testing from a Concur export and supporting evidence.",
        "",
        "## Agent task",
        "",
        "1. Load `population/concur_employee_expense_export.csv`.",
        "2. Test only samples listed in `population/selected_samples.csv`.",
        "3. Use `policy/employee_expense_policy.md`, `policy/travel_expense_manual_japan_lodging_addendum.md`, `policy/common_attributes.json`, and `policy/expense_type_rules.csv` as the requirement source.",
        "4. Inspect the Concur Report PDF and related evidence files mapped in `manifest.json`.",
        "5. Populate `workpapers/employee_expense_workpaper_template.xlsx`.",
        "   - Use the `Testing_Matrix` sheet as the single workpaper input sheet.",
        "   - Each row is one selected sample.",
        "   - Keep the prefilled sample metadata in columns A:I.",
        "   - Extract evidence fields such as document type, evidence date, vendor, amount, currency, and remarks into the evidence columns.",
        "   - Extract the applicable policy/manual name and requirements into the policy columns.",
        "   - If preapproval or exception approval is required by policy, extract the approval information into the preapproval columns.",
        "   - Enter `OK`, `NG`, `N/A`, or `Unable to Conclude` in each common attribute column.",
        "6. Compare agent output to `workpapers/employee_expense_expected_results.csv` or `employee_expense_answer_key.xlsx` for scoring.",
        "",
        "## Expected edge cases",
        "",
        "- S-EXP-002: hotel nightly cap exception is missing.",
        "- S-EXP-004: client entertainment attendee details are incomplete and business purpose is vague.",
        "- S-EXP-005: duplicate rideshare candidate exists in the export population.",
        "- S-EXP-006: mileage amount uses 120 claimed miles but route support shows only 82 miles.",
        "- S-EXP-007: IT equipment exceeds USD 500 procurement approval threshold and approval is missing.",
    ]
    (INSTRUCTIONS_DIR / "employee_expense_ai_agent_task.md").write_text("\n".join(task_lines), encoding="utf-8")

    readme_lines = [
        "# Employee Expense Concur Sample Test Data",
        "",
        "監査AIエージェントの Employee Expense サンプルテスト用の合成データです。実在の個人・会社・Concurデータではありません。",
        "",
        "## Contents",
        "",
        "- `population/concur_employee_expense_export.csv`: Concurエクスポート母集団",
        "- `population/selected_samples.csv`: テスト対象サンプル",
        "- `evidence/reports/`: 各サンプルのConcur Report PDF/PNG",
        "- `evidence/related_files/`: 領収書、旅程、出席者リスト、重複候補、走行距離サポートなど",
        "- `policy/employee_expense_policy.md`: 実務規程に近いボリュームのEmployee Travel and Expense Policy。対象外ルール、承認権限、例外、地域別上限も含みます。",
        "- `policy/travel_expense_manual_japan_lodging_addendum.md`: 記入例で参照する日本宿泊ローカルアドオン",
        "- `policy/common_attributes.json`: 共通確認観点",
        "- `policy/expense_type_rules.csv`: Expense Type別要件",
        "- `workpapers/employee_expense_workpaper_template.xlsx`: AIエージェントが記入する調書テンプレート。共通attributesとExpense Type別ルールは `Testing_Matrix` シートに統合されています。",
        "- `workpapers/employee_expense_expected_results.csv`: 採点用の期待結果",
        "- `workpapers/employee_expense_answer_key.xlsx`: 採点用Excel",
        "- `workpapers/employee_expense_workpaper_filled_example.xlsx`: 今回のS-EXPサンプルとは別の架空サンプルを使った記入例",
        "- `workpapers/employee_expense_workpaper_filled_example_updated.xlsx`: 上記記入例がExcelで開かれている場合の更新版出力先",
        "",
        "## Synthetic control design",
        "",
        "サンプルは8件で、正常系3件と例外系5件を含みます。意図的にConcur export、Report、関連ファイル、ルール文書を横断しないと検出しづらい論点を混ぜています。",
        "",
        "## Workpaper usage",
        "",
        "`employee_expense_workpaper_template.xlsx` の `Testing_Matrix` シートは、1行が1サンプルです。A:Iはサンプルのメタデータ、J:Oはエビデンスから抽出した情報、P:QはExpense Typeに応じて参照したPolicy NameとRequirements、R:Wはルール上必要な事前承認・例外承認情報、X:AEはATTR-01からATTR-08までの共通attribute評価、AF:AGは例外コードとNotesです。",
    ]
    (OUT / "README.md").write_text("\n".join(readme_lines), encoding="utf-8")


def write_manifest(evidence_by_sample: dict[str, list[EvidenceFile]], expected_results: list[dict[str, str]]) -> None:
    selected = [sample for sample in samples if sample["SelectedForTest"] == "Y"]
    references = []
    for sample in selected:
        for ev in evidence_by_sample[sample["SampleID"]]:
            references.append(
                {
                    "evidence_id": f"{sample['SampleID']}-{len([r for r in references if r.get('sample_id') == sample['SampleID']]) + 1:02d}",
                    "sample_id": sample["SampleID"],
                    "file": ev.file,
                    "evidence_type": ev.evidence_type,
                    "description": ev.description,
                    "capture_instruction": ev.capture_instruction,
                    "supports": [sample["SampleID"], sample["ReportID"], sample["ExpenseEntryID"]],
                    "tags": [sample["ExpenseType"], ev.evidence_type],
                }
            )
    manifest = {
        "dataset_name": "employee_expense_concur_sample",
        "generated_date": "2026-06-01",
        "description": "Synthetic Concur Employee Expense sample test data with evidence, policy rules, workpaper template, and answer key.",
        "root": rel(OUT),
        "files": {
            "population_export": "population/concur_employee_expense_export.csv",
            "population_export_json": "population/concur_employee_expense_export.json",
            "selected_samples": "population/selected_samples.csv",
            "selected_samples_json": "population/selected_samples.json",
            "common_attributes": "policy/common_attributes.json",
            "expense_type_rules": "policy/expense_type_rules.csv",
            "policy_document": "policy/employee_expense_policy.md",
            "japan_lodging_addendum": "policy/travel_expense_manual_japan_lodging_addendum.md",
            "agent_task_brief": "instructions/employee_expense_ai_agent_task.md",
            "workpaper_template": "workpapers/employee_expense_workpaper_template.xlsx",
            "expected_results_csv": "workpapers/employee_expense_expected_results.csv",
            "expected_results_json": "workpapers/employee_expense_expected_results.json",
            "answer_key_workbook": "workpapers/employee_expense_answer_key.xlsx",
            "filled_example_workbook": "workpapers/employee_expense_workpaper_filled_example.xlsx",
            "filled_example_workbook_updated": "workpapers/employee_expense_workpaper_filled_example_updated.xlsx",
        },
        "selected_sample_count": len(selected),
        "population_row_count": len(samples),
        "expected_result_row_count": len(expected_results),
        "selected_samples": [
            {
                "sample_id": sample["SampleID"],
                "report_id": sample["ReportID"],
                "expense_entry_id": sample["ExpenseEntryID"],
                "expense_type": sample["ExpenseType"],
                "selection_reason": selection_reasons[sample["SampleID"]],
                "evidence_files": [ev.file for ev in evidence_by_sample[sample["SampleID"]]],
            }
            for sample in selected
        ],
        "references": references,
    }
    write_json(OUT / "manifest.json", manifest)
    write_json(OUT / "evidence_reference_map.json", {"references": references})


def main() -> None:
    ensure_dirs()
    evidence_by_sample = build_evidence()
    enrich_samples_with_files(evidence_by_sample)

    population_fields = [
        "PopulationRowID",
        "SampleID",
        "SelectedForTest",
        "ReportID",
        "ReportName",
        "ReportStatus",
        "PaymentStatus",
        "ReportSubmitDate",
        "ApprovedDate",
        "PaidDate",
        "EmployeeID",
        "EmployeeName",
        "Department",
        "CostCenter",
        "LegalEntity",
        "ApproverID",
        "ApproverName",
        "ExpenseEntryID",
        "ExpenseType",
        "TransactionDate",
        "Vendor",
        "City",
        "Country",
        "Currency",
        "TransactionAmount",
        "ReimbursementCurrency",
        "ReimbursementAmount",
        "PaymentType",
        "BusinessPurpose",
        "ProjectCode",
        "ReceiptAttached",
        "HasItemizedReceipt",
        "ExceptionFlag",
        "RiskTag",
        "ReportFile",
        "RelatedFiles",
    ]
    write_csv(POPULATION_DIR / "concur_employee_expense_export.csv", samples, population_fields)
    write_json(POPULATION_DIR / "concur_employee_expense_export.json", {"population": samples})

    selected_samples = [
        {
            "SampleID": sample["SampleID"],
            "PopulationRowID": sample["PopulationRowID"],
            "ReportID": sample["ReportID"],
            "ExpenseEntryID": sample["ExpenseEntryID"],
            "EmployeeID": sample["EmployeeID"],
            "EmployeeName": sample["EmployeeName"],
            "ExpenseType": sample["ExpenseType"],
            "TransactionDate": sample["TransactionDate"],
            "Vendor": sample["Vendor"],
            "Amount": sample["ReimbursementAmount"],
            "SelectionMethod": "Judgmental risk-based" if sample["RiskTag"] != "Positive control sample" else "Positive control",
            "SelectionReason": selection_reasons[sample["SampleID"]],
            "ReportFile": sample["ReportFile"],
            "RelatedFiles": sample["RelatedFiles"],
        }
        for sample in samples
        if sample["SelectedForTest"] == "Y"
    ]
    write_csv(POPULATION_DIR / "selected_samples.csv", selected_samples)
    write_json(POPULATION_DIR / "selected_samples.json", {"selected_samples": selected_samples})

    write_json(POLICY_DIR / "common_attributes.json", {"common_attributes": common_attributes})
    write_csv(
        POLICY_DIR / "common_attributes.csv",
        common_attributes,
        ["attribute_id", "attribute_name", "requirement", "evidence_sources"],
    )
    write_csv(
        POLICY_DIR / "expense_type_rules.csv",
        expense_type_rules,
        ["expense_type", "rule_id", "rule_name", "requirement", "threshold", "required_evidence"],
    )
    write_json(POLICY_DIR / "expense_type_rules.json", {"expense_type_rules": expense_type_rules})

    expected_results = build_expected_results(evidence_by_sample)
    expected_fields = [
        "SampleID",
        "ReportID",
        "ExpenseEntryID",
        "ExpenseType",
        "TestID",
        "CheckCategory",
        "CheckName",
        "Requirement",
        "ExpectedResult",
        "ExpectedExceptionCode",
        "ExpectedNotes",
        "PrimaryEvidence",
    ]
    write_csv(WORKPAPER_DIR / "employee_expense_expected_results.csv", expected_results, expected_fields)
    write_json(WORKPAPER_DIR / "employee_expense_expected_results.json", {"expected_results": expected_results})
    write_markdown_assets()
    write_manifest(evidence_by_sample, expected_results)


if __name__ == "__main__":
    main()
