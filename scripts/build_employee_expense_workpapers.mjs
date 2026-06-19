import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const root = path.resolve(__dirname, "..");
const datasetDir = path.join(root, "data", "input", "employee_expense_concur_sample");
const workpaperDir = path.join(datasetDir, "workpapers");

async function readJson(relativePath) {
  const text = await fs.readFile(path.join(datasetDir, relativePath), "utf8");
  return JSON.parse(text);
}

function resultCounts(rows, field) {
  return rows.reduce((acc, row) => {
    const key = row[field] || "Blank";
    acc[key] = (acc[key] || 0) + 1;
    return acc;
  }, {});
}

function matrix(headers, rows, mapper) {
  return [headers, ...rows.map((row) => headers.map((header) => mapper(row, header)))];
}

function setColumns(sheet, widths, rowCount) {
  widths.forEach((width, idx) => {
    sheet.getRangeByIndexes(0, idx, Math.max(rowCount, 2), 1).format.columnWidthPx = width;
  });
}

function styleTable(sheet, rowCount, colCount) {
  const fullRange = sheet.getRangeByIndexes(0, 0, rowCount, colCount);
  fullRange.format = {
    font: { name: "Arial", size: 10, color: "#111827" },
    wrapText: true,
    verticalAlignment: "Top",
  };
  const header = sheet.getRangeByIndexes(0, 0, 1, colCount);
  header.format = {
    fill: "#17324D",
    font: { bold: true, color: "#FFFFFF", name: "Arial", size: 10 },
    wrapText: true,
    verticalAlignment: "Middle",
  };
  header.format.rowHeightPx = 38;
  if (rowCount > 1) {
    sheet.getRangeByIndexes(1, 0, rowCount - 1, colCount).format.rowHeightPx = 50;
  }
  sheet.showGridLines = false;
  try {
    sheet.freezePanes.freezeRows(1);
  } catch (err) {
    console.log(`freezeRows skipped for ${sheet.name}: ${err.message}`);
  }
}

function writeDataSheet(sheet, headers, rows, mapper, widths) {
  const values = matrix(headers, rows, mapper);
  sheet.getRangeByIndexes(0, 0, values.length, headers.length).values = values;
  styleTable(sheet, values.length, headers.length);
  setColumns(sheet, widths, values.length);
}

function sampleMapper(sample, header) {
  const map = {
    Amount: sample.ReimbursementAmount,
  };
  return map[header] ?? sample[header] ?? "";
}

function expectedMapper(row, header) {
  return row[header] ?? "";
}

function sampleMatrixMapper(row, header) {
  const attrMatch = String(header).match(/^(ATTR-\d{2})\b/);
  if (attrMatch) {
    return row[attrMatch[1]] ?? "";
  }
  return row[header] ?? "";
}

function columnName(columnNumber) {
  let name = "";
  let n = columnNumber;
  while (n > 0) {
    const remainder = (n - 1) % 26;
    name = String.fromCharCode(65 + remainder) + name;
    n = Math.floor((n - 1) / 26);
  }
  return name;
}

const evidenceExpectations = {
  "S-EXP-001": {
    EvidenceDocumentType: "Concur Report; Airfare itinerary / e-ticket",
    EvidenceDocumentDate: "2026-04-10",
    EvidenceVendor: "Pacific Air",
    EvidenceAmount: "418.60",
    EvidenceCurrency: "USD",
    EvidenceRemarks: "Itinerary shows Maya Chen, economy cabin, SEA-PDX-SEA route, ticket 016-8874213901, and total fare USD 418.60.",
    RuleDocumentName: "Employee Expense Reimbursement Policy",
    RuleReference: "Airfare AIR-01; Airfare AIR-02",
    KeyExpenseTypeRules: "Economy or coach class is required unless VP approval is attached for business or first class. Itinerary must show traveler, route, travel dates, ticket number, and total fare.",
    ApplicableATTRs: "ATTR-01, ATTR-02, ATTR-03, ATTR-04, ATTR-05, ATTR-07, ATTR-08",
    NonApplicableATTRs: "ATTR-06",
    ATTR_OK_Criteria: "OK when export/report/itinerary agree, report is approved and paid, business purpose is specific, economy class and complete itinerary support are present, no duplicate exists, and coding aligns. ATTR-06 is N/A because no exception approval is required.",
    "Policy Name": "Employee Expense Reimbursement Policy",
    Requirements: "Airfare AIR-01/AIR-02: Economy or coach class is required unless VP approval is attached for business or first class. Itinerary must show traveler, route, travel dates, ticket number, and total fare. ATTR-06 is N/A when no exception approval is required.",
    PreapprovalRequired: "No",
    PreapprovalType: "N/A",
    PreapprovalFound: "N/A",
    PreapprovalDate: "",
    PreapprovalApprover: "",
    PreapprovalRemarks: "Economy cabin; no airfare exception approval required.",
  },
  "S-EXP-002": {
    EvidenceDocumentType: "Concur Report; Hotel folio",
    EvidenceDocumentDate: "2026-04-07 to 2026-04-09",
    EvidenceVendor: "Grand Harbor Hotel",
    EvidenceAmount: "690.00",
    EvidenceCurrency: "USD",
    EvidenceRemarks: "Folio shows room rate USD 310.00 per night x 2 nights, taxes USD 70.00, total USD 690.00, and exception approval not attached.",
    RuleDocumentName: "Employee Expense Reimbursement Policy",
    RuleReference: "Hotel/Lodging HOT-01; Hotel/Lodging HOT-02",
    KeyExpenseTypeRules: "Domestic lodging room rate excluding taxes must not exceed USD 250 per night unless exception approval is attached. Hotel folio must itemize room rate, taxes, and non-room charges.",
    ApplicableATTRs: "ATTR-01, ATTR-02, ATTR-03, ATTR-04, ATTR-05, ATTR-06, ATTR-07, ATTR-08",
    NonApplicableATTRs: "",
    ATTR_OK_Criteria: "OK when export/report/folio agree, report is approved and paid, business purpose is specific, folio supports amount, manager approval exists, and either nightly room rate is within cap or exception approval is attached.",
    "Policy Name": "Employee Expense Reimbursement Policy",
    Requirements: "Hotel/Lodging HOT-01/HOT-02: Domestic lodging room rate excluding taxes must not exceed USD 250 per night unless exception approval is attached. Hotel folio must itemize room rate, taxes, and non-room charges.",
    PreapprovalRequired: "Yes",
    PreapprovalType: "Lodging cap exception approval",
    PreapprovalFound: "No",
    PreapprovalDate: "",
    PreapprovalApprover: "",
    PreapprovalRemarks: "Domestic lodging cap is USD 250.00 per night excluding taxes; room rate exceeds cap.",
  },
  "S-EXP-003": {
    EvidenceDocumentType: "Concur Report; Meal receipt",
    EvidenceDocumentDate: "2026-04-12",
    EvidenceVendor: "Bento Kitchen",
    EvidenceAmount: "48.23",
    EvidenceCurrency: "USD",
    EvidenceRemarks: "Receipt supports dinner during emergency customer installation at Alpine Medical and total USD 48.23.",
    RuleDocumentName: "Employee Expense Reimbursement Policy",
    RuleReference: "Meal - Individual MEAL-01; Meal - Individual MEAL-02",
    KeyExpenseTypeRules: "Individual meals must not exceed USD 60 per person per day. Receipt is required for individual meals greater than USD 75.",
    ApplicableATTRs: "ATTR-01, ATTR-02, ATTR-03, ATTR-04, ATTR-05, ATTR-07, ATTR-08",
    NonApplicableATTRs: "ATTR-06",
    ATTR_OK_Criteria: "OK when meal is within USD 60 daily cap, amount support is sufficient, business purpose is specific, no duplicate exists, and coding aligns. ATTR-06 is N/A because no exception approval is required.",
    "Policy Name": "Employee Expense Reimbursement Policy",
    Requirements: "Meal - Individual MEAL-01/MEAL-02: Individual meals must not exceed USD 60 per person per day. Receipt is required for individual meals greater than USD 75. ATTR-06 is N/A when no exception approval is required.",
    PreapprovalRequired: "No",
    PreapprovalType: "N/A",
    PreapprovalFound: "N/A",
    PreapprovalDate: "",
    PreapprovalApprover: "",
    PreapprovalRemarks: "Meal is below policy cap and receipt threshold.",
  },
  "S-EXP-004": {
    EvidenceDocumentType: "Concur Report; Restaurant receipt; Attendee CSV",
    EvidenceDocumentDate: "2026-04-18",
    EvidenceVendor: "Sakura Grill",
    EvidenceAmount: "285.00",
    EvidenceCurrency: "USD",
    EvidenceRemarks: "Receipt is itemized, but attendee CSV lists generic customer team without required external attendee details.",
    RuleDocumentName: "Employee Expense Reimbursement Policy",
    RuleReference: "Client Entertainment ENT-01; Client Entertainment ENT-02",
    KeyExpenseTypeRules: "Client entertainment requires attendee names, company, role, and business relationship. Itemized receipt is required regardless of amount.",
    ApplicableATTRs: "ATTR-01, ATTR-02, ATTR-03, ATTR-04, ATTR-05, ATTR-07, ATTR-08",
    NonApplicableATTRs: "ATTR-06",
    ATTR_OK_Criteria: "OK when business purpose is specific, itemized receipt is present, attendee list has required detail, no duplicate exists, and coding aligns. ATTR-06 is N/A because no policy exception approval rule applies.",
    "Policy Name": "Employee Expense Reimbursement Policy",
    Requirements: "Client Entertainment ENT-01/ENT-02: Attendee list must include attendee names, company, role, and business relationship. Itemized receipt is required regardless of amount. ATTR-06 is N/A when no exception approval rule applies.",
    PreapprovalRequired: "No",
    PreapprovalType: "N/A",
    PreapprovalFound: "N/A",
    PreapprovalDate: "",
    PreapprovalApprover: "",
    PreapprovalRemarks: "No preapproval rule, but attendee detail is required for client entertainment.",
  },
  "S-EXP-005": {
    EvidenceDocumentType: "Concur Report; CityRide receipt; Duplicate candidate CSV",
    EvidenceDocumentDate: "2026-04-20",
    EvidenceVendor: "CityRide",
    EvidenceAmount: "38.50",
    EvidenceCurrency: "USD",
    EvidenceRemarks: "Receipt supports ride details; duplicate candidate CSV includes EXP-10011 for same employee, vendor, date, and amount.",
    RuleDocumentName: "Employee Expense Reimbursement Policy",
    RuleReference: "Taxi/Rideshare TAXI-01; Taxi/Rideshare TAXI-02",
    KeyExpenseTypeRules: "Receipt must include date, vendor, amount, origin, destination, and business purpose for rides >= USD 25. Tip must not exceed 20% of fare unless approved.",
    ApplicableATTRs: "ATTR-01, ATTR-02, ATTR-03, ATTR-04, ATTR-05, ATTR-07, ATTR-08",
    NonApplicableATTRs: "ATTR-06",
    ATTR_OK_Criteria: "OK when ride receipt contains required route and amount details, tip is within 20% of fare, no duplicate exists, and coding aligns. ATTR-06 is N/A because no exception approval is required.",
    "Policy Name": "Employee Expense Reimbursement Policy",
    Requirements: "Taxi/Rideshare TAXI-01/TAXI-02: For rides >= USD 25, receipt must include date, vendor, amount, origin, destination, and business purpose. Tip must not exceed 20% of fare unless approved. ATTR-06 is N/A when no exception approval is required.",
    PreapprovalRequired: "No",
    PreapprovalType: "N/A",
    PreapprovalFound: "N/A",
    PreapprovalDate: "",
    PreapprovalApprover: "",
    PreapprovalRemarks: "No rideshare preapproval rule applies.",
  },
  "S-EXP-006": {
    EvidenceDocumentType: "Concur Report; Mileage route support",
    EvidenceDocumentDate: "2026-04-22",
    EvidenceVendor: "Mileage Reimbursement",
    EvidenceAmount: "80.40",
    EvidenceCurrency: "USD",
    EvidenceRemarks: "Route support shows 82 supported miles versus 120 claimed miles at USD 0.67 per mile.",
    RuleDocumentName: "Employee Expense Reimbursement Policy",
    RuleReference: "Personal Car Mileage MIL-01; Personal Car Mileage MIL-02",
    KeyExpenseTypeRules: "Reimbursement equals approved miles multiplied by USD 0.67 per mile. Claimed miles must be supported by route map or trip log; unsupported excess miles require approval.",
    ApplicableATTRs: "ATTR-01, ATTR-02, ATTR-03, ATTR-04, ATTR-05, ATTR-06, ATTR-07, ATTR-08",
    NonApplicableATTRs: "",
    ATTR_OK_Criteria: "OK when claimed miles agree to route support or excess-mile approval is attached, amount equals approved miles x USD 0.67, no duplicate exists, and coding aligns.",
    "Policy Name": "Employee Expense Reimbursement Policy",
    Requirements: "Personal Car Mileage MIL-01/MIL-02: Reimbursement equals approved miles multiplied by USD 0.67 per mile. Claimed miles must be supported by a route map or trip log; unsupported excess miles require approval.",
    PreapprovalRequired: "Yes",
    PreapprovalType: "Approval for mileage above supported route",
    PreapprovalFound: "No",
    PreapprovalDate: "",
    PreapprovalApprover: "",
    PreapprovalRemarks: "Claimed mileage exceeds route support without approval.",
  },
  "S-EXP-007": {
    EvidenceDocumentType: "Concur Report; IT equipment receipt",
    EvidenceDocumentDate: "2026-04-23",
    EvidenceVendor: "TechMart",
    EvidenceAmount: "642.15",
    EvidenceCurrency: "USD",
    EvidenceRemarks: "Receipt shows 34-inch monitor and USB-C dock totaling USD 642.15; procurement approval not attached.",
    RuleDocumentName: "Employee Expense Reimbursement Policy",
    RuleReference: "Office Supplies/IT Equipment IT-01; Office Supplies/IT Equipment IT-02",
    KeyExpenseTypeRules: "IT equipment over USD 500 requires procurement approval before purchase. Item must be for business use and assigned to a company user or asset inventory.",
    ApplicableATTRs: "ATTR-01, ATTR-02, ATTR-03, ATTR-04, ATTR-05, ATTR-06, ATTR-07, ATTR-08",
    NonApplicableATTRs: "",
    ATTR_OK_Criteria: "OK when receipt supports item and amount, item is business-use, procurement approval is attached for amounts over USD 500, no duplicate exists, and coding aligns.",
    "Policy Name": "Employee Expense Reimbursement Policy",
    Requirements: "Office Supplies/IT Equipment IT-01/IT-02: IT equipment over USD 500 requires procurement approval before purchase. Item must be for business use and assigned to a company user or asset inventory.",
    PreapprovalRequired: "Yes",
    PreapprovalType: "Procurement approval for IT equipment over USD 500",
    PreapprovalFound: "No",
    PreapprovalDate: "",
    PreapprovalApprover: "",
    PreapprovalRemarks: "Amount exceeds USD 500 procurement approval threshold.",
  },
  "S-EXP-008": {
    EvidenceDocumentType: "Concur Report; Conference invoice; Training preapproval",
    EvidenceDocumentDate: "2026-04-24",
    EvidenceVendor: "DataCon 2026",
    EvidenceAmount: "950.00",
    EvidenceCurrency: "USD",
    EvidenceRemarks: "Invoice supports DataCon 2026 registration; agenda supports data governance relevance.",
    RuleDocumentName: "Employee Expense Reimbursement Policy",
    RuleReference: "Training/Conference TRN-01; Training/Conference TRN-02",
    KeyExpenseTypeRules: "Training or conference expense over USD 500 requires manager preapproval before registration. Agenda or registration confirmation must support business relevance and attendance.",
    ApplicableATTRs: "ATTR-01, ATTR-02, ATTR-03, ATTR-04, ATTR-05, ATTR-06, ATTR-07, ATTR-08",
    NonApplicableATTRs: "",
    ATTR_OK_Criteria: "OK when registration invoice, agenda, and attendance support are present and manager preapproval exists before registration for amounts over USD 500.",
    "Policy Name": "Employee Expense Reimbursement Policy",
    Requirements: "Training/Conference TRN-01/TRN-02: Training or conference expense over USD 500 requires manager preapproval before registration. Agenda or registration confirmation must support business relevance and attendance.",
    PreapprovalRequired: "Yes",
    PreapprovalType: "Training/conference preapproval over USD 500",
    PreapprovalFound: "Yes",
    PreapprovalDate: "2026-04-15",
    PreapprovalApprover: "Victor Allen",
    PreapprovalRemarks: "Preapproval was dated before registration.",
  },
};

function buildSampleMatrixRows(selected, expectedRows, attributes, { includeExpected = false } = {}) {
  const expectedBySampleAttr = {};
  const exceptionCodesBySample = {};
  const exceptionNotesBySample = {};
  for (const row of expectedRows) {
    if (row.CheckCategory === "Common Attribute") {
      expectedBySampleAttr[`${row.SampleID}|${row.TestID}`] = row.ExpectedResult;
    }
    if (row.ExpectedResult === "NG") {
      if (row.ExpectedExceptionCode) {
        exceptionCodesBySample[row.SampleID] = exceptionCodesBySample[row.SampleID] || [];
        exceptionCodesBySample[row.SampleID].push(row.ExpectedExceptionCode);
      }
      exceptionNotesBySample[row.SampleID] = exceptionNotesBySample[row.SampleID] || [];
      exceptionNotesBySample[row.SampleID].push(`${row.TestID}: ${row.ExpectedNotes}`);
    }
  }
  return selected.map((sample) => {
    const expectations = evidenceExpectations[sample.SampleID] || {};
    const row = {
      SampleID: sample.SampleID,
      ReportID: sample.ReportID,
      ExpenseEntryID: sample.ExpenseEntryID,
      EmployeeID: sample.EmployeeID,
      EmployeeName: sample.EmployeeName,
      ExpenseType: sample.ExpenseType,
      TransactionDate: sample.TransactionDate,
      Vendor: sample.Vendor,
      Amount: sample.Amount,
    };
    for (const key of [
      "EvidenceDocumentType",
      "EvidenceDocumentDate",
      "EvidenceVendor",
      "EvidenceAmount",
      "EvidenceCurrency",
      "EvidenceRemarks",
      "Policy Name",
      "Requirements",
      "PreapprovalRequired",
      "PreapprovalType",
      "PreapprovalFound",
      "PreapprovalDate",
      "PreapprovalApprover",
      "PreapprovalRemarks",
    ]) {
      row[key] = includeExpected ? (expectations[key] || "") : "";
    }
    for (const attr of attributes) {
      row[attr.attribute_id] = includeExpected ? (expectedBySampleAttr[`${sample.SampleID}|${attr.attribute_id}`] || "") : "";
    }
    row.ExceptionCode = includeExpected ? [...new Set(exceptionCodesBySample[sample.SampleID] || [])].join("; ") : "";
    row.Notes = includeExpected
      ? (exceptionNotesBySample[sample.SampleID] || ["No exception noted in expected result."]).join("\n")
      : "";
    return row;
  });
}

function addValidation(sheet, rangeA1, values) {
  try {
    sheet.getRange(rangeA1).dataValidation = {
      rule: { type: "list", values },
    };
  } catch (err) {
    console.log(`validation skipped for ${rangeA1}: ${err.message}`);
  }
}

function addReadmeSheet(workbook, summary) {
  const sheet = workbook.worksheets.add("README");
  const rows = [
    ["Employee Expense Concur Sample Test Data", ""],
    ["Purpose", "Test whether an AI audit agent can perform Employee Expense sample testing from Concur export data, evidence, common attributes, and expense-type rules."],
    ["Generated date", "2026-06-01"],
    ["Population rows", summary.populationRows],
    ["Selected samples", summary.selectedSamples],
    ["Expected checks", summary.expectedRows],
    ["Expected result mix", Object.entries(summary.resultCounts).map(([k, v]) => `${k}: ${v}`).join("; ")],
    ["Primary workflow", "Use Testing_Matrix as the single input sheet. Each row is one selected sample. Columns A:I are sample metadata, J:O are evidence extraction fields, P:Q are policy name and requirements, R:W are preapproval or exception approval fields, X:AE are common attribute results, and AF:AG are exception code and notes."],
    ["Dataset root", datasetDir],
  ];
  sheet.getRangeByIndexes(0, 0, rows.length, 2).values = rows;
  sheet.getRange("A1:B1").format = {
    fill: "#17324D",
    font: { bold: true, color: "#FFFFFF", size: 14, name: "Arial" },
  };
  sheet.getRangeByIndexes(1, 0, rows.length - 1, 2).format = {
    font: { name: "Arial", size: 10, color: "#111827" },
    wrapText: true,
    verticalAlignment: "Top",
  };
  sheet.getRangeByIndexes(0, 0, rows.length, 1).format.columnWidthPx = 190;
  sheet.getRangeByIndexes(0, 1, rows.length, 1).format.columnWidthPx = 920;
  sheet.showGridLines = false;
  return sheet;
}

function addReferenceSheets(workbook, data) {
  const sampleHeaders = [
    "SampleID",
    "PopulationRowID",
    "ReportID",
    "ExpenseEntryID",
    "EmployeeID",
    "EmployeeName",
    "ExpenseType",
    "TransactionDate",
    "Vendor",
    "Amount",
    "SelectionMethod",
    "SelectionReason",
    "ReportFile",
    "RelatedFiles",
  ];
  writeDataSheet(
    workbook.worksheets.add("Sample_Metadata"),
    sampleHeaders,
    data.selected,
    sampleMapper,
    [110, 110, 100, 115, 90, 140, 175, 110, 140, 85, 140, 280, 280, 520],
  );

  const evidenceHeaders = [
    "sample_id",
    "evidence_id",
    "evidence_type",
    "file",
    "description",
    "capture_instruction",
    "supports",
    "tags",
  ];
  writeDataSheet(
    workbook.worksheets.add("Evidence_Index"),
    evidenceHeaders,
    data.references,
    (row, header) => Array.isArray(row[header]) ? row[header].join("; ") : (row[header] ?? ""),
    [100, 125, 130, 360, 320, 520, 220, 220],
  );

  const attrHeaders = ["attribute_id", "attribute_name", "requirement", "evidence_sources"];
  writeDataSheet(
    workbook.worksheets.add("Common_Attributes"),
    attrHeaders,
    data.attributes,
    expectedMapper,
    [105, 230, 720, 360],
  );

  const ruleHeaders = ["expense_type", "rule_id", "rule_name", "requirement", "threshold", "required_evidence"];
  writeDataSheet(
    workbook.worksheets.add("Expense_Type_Rules"),
    ruleHeaders,
    data.rules,
    expectedMapper,
    [190, 80, 190, 620, 250, 300],
  );
}

async function renderWorkbook(workbook, sheetNames) {
  for (const sheetName of sheetNames) {
    const blob = await workbook.render({
      sheetName,
      autoCrop: "all",
      scale: 1,
      format: "png",
    });
    const byteLength = (await blob.arrayBuffer()).byteLength;
    console.log(`rendered ${sheetName}: ${byteLength} bytes`);
    if (byteLength < 1000) {
      throw new Error(`Rendered sheet looks empty: ${sheetName}`);
    }
  }
}

async function verifyWorkbook(workbook, sheetName, range) {
  const check = await workbook.inspect({
    kind: "table",
    range: `${sheetName}!${range}`,
    include: "values,formulas",
    tableMaxRows: 12,
    tableMaxCols: 10,
  });
  console.log(check.ndjson);
  const errors = await workbook.inspect({
    kind: "match",
    searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
    options: { useRegex: true, maxResults: 300 },
    summary: "final formula error scan",
  });
  console.log(errors.ndjson);
}

async function exportWorkbook(workbook, outputPath) {
  await fs.mkdir(path.dirname(outputPath), { recursive: true });
  const file = await SpreadsheetFile.exportXlsx(workbook);
  try {
    await file.save(outputPath);
    console.log(`saved ${outputPath}`);
    return outputPath;
  } catch (err) {
    const parsed = path.parse(outputPath);
    const fallbackPath = path.join(parsed.dir, `${parsed.name}_updated${parsed.ext}`);
    await file.save(fallbackPath);
    console.log(`saved ${fallbackPath} because ${outputPath} was unavailable: ${err.message}`);
    return fallbackPath;
  }
}

async function build() {
  const population = (await readJson("population/concur_employee_expense_export.json")).population;
  const selected = (await readJson("population/selected_samples.json")).selected_samples;
  const attributes = (await readJson("policy/common_attributes.json")).common_attributes;
  const rules = (await readJson("policy/expense_type_rules.json")).expense_type_rules;
  const expected = (await readJson("workpapers/employee_expense_expected_results.json")).expected_results;
  const manifest = await readJson("manifest.json");
  const references = manifest.references;
  const testingRows = buildSampleMatrixRows(selected, expected, attributes);
  const answerRows = buildSampleMatrixRows(selected, expected, attributes, { includeExpected: true });
  const summary = {
    populationRows: population.length,
    selectedSamples: selected.length,
    expectedRows: expected.length,
    resultCounts: resultCounts(expected, "ExpectedResult"),
  };
  const data = { population, selected, attributes, rules, expected, references };

  const template = Workbook.create();
  addReadmeSheet(template, summary);
  addReferenceSheets(template, data);
  const testingHeaders = [
    "SampleID",
    "ReportID",
    "ExpenseEntryID",
    "EmployeeID",
    "EmployeeName",
    "ExpenseType",
    "TransactionDate",
    "Vendor",
    "Amount",
    "EvidenceDocumentType",
    "EvidenceDocumentDate",
    "EvidenceVendor",
    "EvidenceAmount",
    "EvidenceCurrency",
    "EvidenceRemarks",
    "Policy Name",
    "Requirements",
    "PreapprovalRequired",
    "PreapprovalType",
    "PreapprovalFound",
    "PreapprovalDate",
    "PreapprovalApprover",
    "PreapprovalRemarks",
    ...attributes.map((attr) => `${attr.attribute_id} ${attr.attribute_name}`),
    "ExceptionCode",
    "Notes",
  ];
  const testingSheet = template.worksheets.add("Testing_Matrix");
  writeDataSheet(
    testingSheet,
    testingHeaders,
    testingRows,
    sampleMatrixMapper,
    [
      100, 90, 115, 90, 140, 170, 110, 140, 85,
      220, 150, 160, 120, 100, 420,
      220, 560,
      150, 230, 150, 130, 160, 380,
      ...attributes.map(() => 150),
      180, 560,
    ],
  );
  addValidation(testingSheet, `R2:R${testingRows.length + 1}`, ["Yes", "No", "N/A", "Unable to Conclude"]);
  addValidation(testingSheet, `T2:T${testingRows.length + 1}`, ["Yes", "No", "N/A", "Unable to Conclude"]);
  const firstAttrCol = 24;
  const lastAttrCol = firstAttrCol + attributes.length - 1;
  addValidation(
    testingSheet,
    `${columnName(firstAttrCol)}2:${columnName(lastAttrCol)}${testingRows.length + 1}`,
    ["OK", "NG", "N/A", "Unable to Conclude"],
  );

  await verifyWorkbook(template, "Testing_Matrix", "A1:AG9");
  await renderWorkbook(template, ["README", "Sample_Metadata", "Evidence_Index", "Common_Attributes", "Expense_Type_Rules", "Testing_Matrix"]);
  await exportWorkbook(template, path.join(workpaperDir, "employee_expense_workpaper_template.xlsx"));

  const answer = Workbook.create();
  addReadmeSheet(answer, { ...summary, resultCounts: summary.resultCounts });
  addReferenceSheets(answer, data);
  const answerSheet = answer.worksheets.add("Answer_Key");
  writeDataSheet(
    answerSheet,
    testingHeaders,
    answerRows,
    sampleMatrixMapper,
    [
      100, 90, 115, 90, 140, 170, 110, 140, 85,
      220, 150, 160, 120, 100, 420,
      220, 560,
      150, 230, 150, 130, 160, 380,
      ...attributes.map(() => 150),
      180, 560,
    ],
  );
  writeDataSheet(
    answer.worksheets.add("Detailed_Expected_Results"),
    [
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
    ],
    expected,
    expectedMapper,
    [100, 90, 115, 170, 85, 145, 190, 560, 110, 170, 560, 520],
  );

  await verifyWorkbook(answer, "Answer_Key", "A1:AG9");
  await renderWorkbook(answer, ["README", "Sample_Metadata", "Evidence_Index", "Common_Attributes", "Expense_Type_Rules", "Answer_Key", "Detailed_Expected_Results"]);
  await exportWorkbook(answer, path.join(workpaperDir, "employee_expense_answer_key.xlsx"));

  const example = Workbook.create();
  addReadmeSheet(example, {
    populationRows: "Example only",
    selectedSamples: 1,
    expectedRows: 1,
    resultCounts: { OK: 7, "N/A": 1 },
  });
  const exampleRows = [
    {
      SampleID: "EXAMPLE-001",
      ReportID: "RPT-EX-901",
      ExpenseEntryID: "EXP-EX-901",
      EmployeeID: "E0999",
      EmployeeName: "Aiko Tanaka",
      ExpenseType: "Hotel/Lodging",
      TransactionDate: "2026-05-12",
      Vendor: "Tokyo Bay Hotel",
      Amount: "96.00",
      EvidenceDocumentType: "Concur Report; Hotel folio",
      EvidenceDocumentDate: "2026-05-12 to 2026-05-13",
      EvidenceVendor: "Tokyo Bay Hotel",
      EvidenceAmount: "96.00",
      EvidenceCurrency: "USD",
      EvidenceRemarks: "Hotel folio shows one night in Tokyo, room rate USD 96.00 excluding tax, taxes itemized separately, and total matches the Concur line.",
      "Policy Name": "Japan Lodging Expense Addendum",
      Requirements: "Lodging-JP-03: For Tokyo lodging, room rate excluding taxes must be USD 100 or less per night unless exception approval is attached. Folio must itemize room rate and taxes. ATTR-04 is OK when the folio supports vendor, stay date, and amount, and room rate is <= USD 100 per night. ATTR-06 is N/A because the rate is within cap.",
      PreapprovalRequired: "No",
      PreapprovalType: "N/A",
      PreapprovalFound: "N/A",
      PreapprovalDate: "",
      PreapprovalApprover: "",
      PreapprovalRemarks: "No exception approval needed because the room rate is within the Tokyo cap.",
      "ATTR-01": "OK",
      "ATTR-02": "OK",
      "ATTR-03": "OK",
      "ATTR-04": "OK",
      "ATTR-05": "OK",
      "ATTR-06": "N/A",
      "ATTR-07": "OK",
      "ATTR-08": "OK",
      ExceptionCode: "",
      Notes: "記入例: 東京宿泊の規程上限 USD 100/night に対して、証憑上のroom rateはUSD 96/night。事前承認は不要。今回作成したS-EXPサンプルとは別の架空サンプルです。",
    },
  ];
  const exampleSheet = example.worksheets.add("Testing_Matrix");
  writeDataSheet(
    exampleSheet,
    testingHeaders,
    exampleRows,
    sampleMatrixMapper,
    [
      100, 90, 115, 90, 140, 170, 110, 140, 85,
      220, 150, 160, 120, 100, 420,
      220, 560,
      150, 230, 150, 130, 160, 380,
      ...attributes.map(() => 150),
      180, 560,
    ],
  );
  await verifyWorkbook(example, "Testing_Matrix", "A1:AG2");
  await renderWorkbook(example, ["README", "Testing_Matrix"]);
  await exportWorkbook(example, path.join(workpaperDir, "employee_expense_workpaper_filled_example.xlsx"));
}

await build();
