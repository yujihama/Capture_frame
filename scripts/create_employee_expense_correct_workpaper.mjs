import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const root = path.resolve(__dirname, "..");
const datasetDir = path.join(root, "data", "input", "employee_expense_sample_import_ready");

const templatePath = path.join(datasetDir, "04_template", "employee_expense_workpaper_template.xlsx");
const answerKeyPath = path.join(datasetDir, "05_answer_key_for_scoring", "employee_expense_answer_key.xlsx");
const outputPath = path.join(
  datasetDir,
  "05_answer_key_for_scoring",
  "employee_expense_workpaper_correct_answer.xlsx",
);

async function importWorkbook(filePath) {
  const blob = await FileBlob.load(filePath);
  return SpreadsheetFile.importXlsx(blob);
}

async function renderCheck(workbook, sheetName) {
  const blob = await workbook.render({
    sheetName,
    autoCrop: "all",
    scale: 1,
    format: "png",
  });
  const byteLength = (await blob.arrayBuffer()).byteLength;
  if (byteLength < 1000) {
    throw new Error(`Rendered sheet looks empty: ${sheetName}`);
  }
  console.log(`rendered ${sheetName}: ${byteLength} bytes`);
}

async function main() {
  await fs.access(templatePath);
  await fs.access(answerKeyPath);

  const templateWorkbook = await importWorkbook(templatePath);
  const answerWorkbook = await importWorkbook(answerKeyPath);

  const testingSheet = templateWorkbook.worksheets.getItem("Testing_Matrix");
  const answerSheet = answerWorkbook.worksheets.getItem("Answer_Key");

  const answerRange = answerSheet.getRange("A1:AG9");
  const answerValues = answerRange.values.map((row) => row.map((value) => value ?? ""));
  testingSheet.getRange("A1:AG9").values = answerValues;

  const matrixCheck = await templateWorkbook.inspect({
    kind: "table",
    range: "Testing_Matrix!A1:AG9",
    include: "values,formulas",
    tableMaxRows: 9,
    tableMaxCols: 12,
    tableMaxCellChars: 120,
    maxChars: 6000,
  });
  console.log(matrixCheck.ndjson);

  const formulaErrors = await templateWorkbook.inspect({
    kind: "match",
    searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
    options: { useRegex: true, maxResults: 300 },
    summary: "final formula error scan",
  });
  console.log(formulaErrors.ndjson);

  const oldProductName = await templateWorkbook.inspect({
    kind: "match",
    searchTerm: "Concur",
    options: { maxResults: 20 },
    summary: "legacy product name scan",
  });
  console.log(oldProductName.ndjson);

  await renderCheck(templateWorkbook, "Testing_Matrix");
  await renderCheck(templateWorkbook, "Sample_Metadata");

  await fs.mkdir(path.dirname(outputPath), { recursive: true });
  const output = await SpreadsheetFile.exportXlsx(templateWorkbook);
  await output.save(outputPath);

  const savedWorkbook = await importWorkbook(outputPath);
  const savedValues = savedWorkbook.worksheets.getItem("Testing_Matrix").getRange("A1:AG9").values;
  const differences = [];
  for (let row = 0; row < answerValues.length; row += 1) {
    for (let col = 0; col < answerValues[row].length; col += 1) {
      const expected = answerValues[row][col] ?? "";
      const actual = savedValues[row]?.[col] ?? "";
      if (String(actual) !== String(expected)) {
        differences.push({ row: row + 1, col: col + 1, expected, actual });
      }
    }
  }
  if (differences.length > 0) {
    throw new Error(`Saved workbook differs from Answer_Key: ${JSON.stringify(differences.slice(0, 5))}`);
  }

  console.log(`saved ${outputPath}`);
  console.log("verified Testing_Matrix matches Answer_Key A1:AG9");
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
