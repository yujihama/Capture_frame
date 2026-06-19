import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const root = path.resolve(__dirname, "..");
const datasetDir = path.join(root, "data", "input", "employee_expense_sample_import_ready");

const sourcePath = path.join(
  datasetDir,
  "05_answer_key_for_scoring",
  "employee_expense_workpaper_correct_answer.xlsx",
);
const outputPath = path.join(
  datasetDir,
  "05_answer_key_for_scoring",
  "employee_expense_workpaper_correct_answer_ja.xlsx",
);

async function importWorkbook(filePath) {
  const blob = await FileBlob.load(filePath);
  return SpreadsheetFile.importXlsx(blob);
}

const testingUpdates = {
  "S-EXP-001": {
    EvidenceDocumentType: "ExpenseFlowレポート; 航空券日程表 / eチケット",
    EvidenceRemarks:
      "日程表には、Maya Chen、エコノミークラス、SEA-PDX-SEAの旅程、チケット番号016-8874213901、総運賃USD 418.60が記載されている。",
    "Policy Name": "従業員経費精算規程",
    Requirements:
      "航空券 AIR-01/AIR-02: ビジネスクラスまたはファーストクラスについてVP承認が添付されている場合を除き、エコノミーまたはコーチクラスが必要。日程表には旅行者、経路、旅行日、チケット番号、総運賃が記載されている必要がある。例外承認が不要な場合、ATTR-06はN/A。",
    PreapprovalRequired: "いいえ",
    PreapprovalType: "該当なし",
    PreapprovalFound: "該当なし",
    PreapprovalRemarks: "エコノミークラスであり、航空券の例外承認は不要。",
    Notes: "想定される例外なし。",
  },
  "S-EXP-002": {
    EvidenceDocumentType: "ExpenseFlowレポート; ホテル明細書",
    EvidenceRemarks:
      "ホテル明細書には、客室料金USD 310.00/泊 x 2泊、税金USD 70.00、合計USD 690.00が記載されているが、例外承認は添付されていない。",
    "Policy Name": "従業員経費精算規程",
    Requirements:
      "ホテル/宿泊 HOT-01/HOT-02: 国内宿泊の税抜客室料金は、例外承認が添付されていない限り1泊USD 250を超えてはならない。ホテル明細書には客室料金、税金、客室以外の料金が明細表示されている必要がある。",
    PreapprovalRequired: "はい",
    PreapprovalType: "宿泊上限超過の例外承認",
    PreapprovalFound: "いいえ",
    PreapprovalRemarks: "国内宿泊上限は税抜1泊USD 250.00。客室料金が上限を超過している。",
    Notes:
      "ATTR-06: 1泊あたりの客室料金が国内宿泊上限を超えており、例外承認が添付されていない。\nHOT-01: 客室料金は1泊USD 310.00で、国内上限USD 250.00を超過している。例外承認なし。",
  },
  "S-EXP-003": {
    EvidenceDocumentType: "ExpenseFlowレポート; 食事領収書",
    EvidenceRemarks:
      "領収書により、Alpine Medicalの緊急顧客導入作業中の夕食および合計USD 48.23が裏付けられている。",
    "Policy Name": "従業員経費精算規程",
    Requirements:
      "個人食事 MEAL-01/MEAL-02: 個人食事代は1人1日あたりUSD 60を超えてはならない。USD 75を超える個人食事には領収書が必要。例外承認が不要な場合、ATTR-06はN/A。",
    PreapprovalRequired: "いいえ",
    PreapprovalType: "該当なし",
    PreapprovalFound: "該当なし",
    PreapprovalRemarks: "食事代は規程上限および領収書基準額を下回っている。",
    Notes: "想定される例外なし。",
  },
  "S-EXP-004": {
    EvidenceDocumentType: "ExpenseFlowレポート; 飲食店領収書; 参加者CSV",
    EvidenceRemarks:
      "領収書は明細付きだが、参加者CSVは包括的な顧客チームの記載にとどまり、必要な社外参加者の詳細が不足している。",
    "Policy Name": "従業員経費精算規程",
    Requirements:
      "接待交際費 ENT-01/ENT-02: 参加者リストには参加者名、会社名、役割、業務上の関係を含める必要がある。金額にかかわらず明細付き領収書が必要。例外承認ルールが適用されない場合、ATTR-06はN/A。",
    PreapprovalRequired: "いいえ",
    PreapprovalType: "該当なし",
    PreapprovalFound: "該当なし",
    PreapprovalRemarks: "事前承認ルールはないが、接待交際費には参加者詳細が必要。",
    Notes:
      "ATTR-03: 業務目的が「Client dinner」のみで、顧客名、案件、または業務トピックを特定していない。\nENT-01: 参加者ファイルは包括的な顧客チームの記載にとどまり、必要な氏名、会社名、役割が不足している。",
  },
  "S-EXP-005": {
    EvidenceDocumentType: "ExpenseFlowレポート; CityRide領収書; 重複候補CSV",
    EvidenceRemarks:
      "領収書は乗車内容を裏付けている。重複候補CSVには、同一従業員・同一ベンダー・同一日付・同一金額のEXP-10011が含まれている。",
    "Policy Name": "従業員経費精算規程",
    Requirements:
      "タクシー/ライドシェア TAXI-01/TAXI-02: USD 25以上の乗車について、領収書には日付、ベンダー、金額、出発地、目的地、業務目的が必要。承認がない限り、チップは運賃の20%を超えてはならない。例外承認が不要な場合、ATTR-06はN/A。",
    PreapprovalRequired: "いいえ",
    PreapprovalType: "該当なし",
    PreapprovalFound: "該当なし",
    PreapprovalRemarks: "ライドシェアに関する事前承認ルールは適用されない。",
    Notes:
      "ATTR-07: エクスポートデータに、同一従業員、同一ベンダー、同一日付、同一金額のEXP-10011が含まれている。",
  },
  "S-EXP-006": {
    EvidenceDocumentType: "ExpenseFlowレポート; 走行距離経路資料",
    EvidenceRemarks:
      "経路資料では裏付け可能な走行距離が82マイルである一方、請求は120マイル、単価はUSD 0.67/マイルである。",
    "Policy Name": "従業員経費精算規程",
    Requirements:
      "私有車走行距離 MIL-01/MIL-02: 精算額は承認済みマイル数に1マイルあたりUSD 0.67を乗じた金額。請求マイルは経路地図または走行記録で裏付ける必要があり、裏付けを超えるマイルには承認が必要。",
    PreapprovalRequired: "はい",
    PreapprovalType: "裏付け経路を超える走行距離に対する承認",
    PreapprovalFound: "いいえ",
    PreapprovalRemarks: "請求マイルが経路資料による裏付けを超過しているが、承認がない。",
    Notes:
      "ATTR-04: 経路資料は82マイルを示しているが、請求は120マイルである。\nMIL-02: 請求120マイルは経路資料の82マイルを承認なしに超過している。",
  },
  "S-EXP-007": {
    EvidenceDocumentType: "ExpenseFlowレポート; IT機器領収書",
    EvidenceRemarks:
      "領収書には34インチモニターとUSB-Cドック、合計USD 642.15が記載されているが、購買承認は添付されていない。",
    "Policy Name": "従業員経費精算規程",
    Requirements:
      "事務用品/IT機器 IT-01/IT-02: USD 500を超えるIT機器は購入前に購買承認が必要。購入品は業務利用目的であり、会社ユーザーまたは資産台帳に割り当てられている必要がある。",
    PreapprovalRequired: "はい",
    PreapprovalType: "USD 500超のIT機器に対する購買承認",
    PreapprovalFound: "いいえ",
    PreapprovalRemarks: "金額がUSD 500の購買承認基準を超過している。",
    Notes:
      "ATTR-06: USD 500を超えるIT機器には購買承認が必要だが、添付されていない。\nIT-01: 金額がUSD 500を超えており、購買承認が不足している。",
  },
  "S-EXP-008": {
    EvidenceDocumentType: "ExpenseFlowレポート; カンファレンス請求書; 研修事前承認",
    EvidenceRemarks:
      "請求書はDataCon 2026登録料を裏付け、アジェンダはデータガバナンスとの業務関連性を裏付けている。",
    "Policy Name": "従業員経費精算規程",
    Requirements:
      "研修/カンファレンス TRN-01/TRN-02: USD 500を超える研修またはカンファレンス費用は、登録前にマネージャーの事前承認が必要。アジェンダまたは登録確認により、業務関連性と出席を裏付ける必要がある。",
    PreapprovalRequired: "はい",
    PreapprovalType: "USD 500超の研修/カンファレンス事前承認",
    PreapprovalFound: "はい",
    PreapprovalRemarks: "事前承認日は登録日より前である。",
    Notes: "想定される例外なし。",
  },
};

const commonAttributeRows = [
  [
    "ATTR-01",
    "ExpenseFlowエクスポートへのサンプル照合",
    "調書上のReport ID、Entry ID、従業員、経費タイプ、取引日、ベンダー、金額が、ExpenseFlowエクスポートおよびExpenseFlowレポートと一致していること。",
    "ExpenseFlowエクスポート; ExpenseFlowレポート",
  ],
  [
    "ATTR-02",
    "レポートステータスと支払ステータス",
    "経費レポートのステータスがApprovedであり、支払ステータスが監査完了前にPaidまたはScheduled for paymentであること。",
    "ExpenseFlowエクスポート; ExpenseFlowレポート承認セクション",
  ],
  [
    "ATTR-03",
    "業務目的",
    "業務目的が、業務活動、顧客/プロジェクト、またはイベントを特定できる程度に具体的であること。",
    "ExpenseFlowレポート; 必要に応じて関連イベント資料",
  ],
  [
    "ATTR-04",
    "領収書および金額の裏付け",
    "必要な領収書または関連ファイルが存在し、ベンダー、取引日、精算金額を裏付けていること。",
    "ExpenseFlowレポート添付資料; 領収書または請求書",
  ],
  [
    "ATTR-05",
    "マネージャー承認",
    "レポートが提出後かつ精算前に権限あるマネージャーにより承認されており、従業員本人による自己承認ではないこと。",
    "ExpenseFlowレポート承認履歴",
  ],
  [
    "ATTR-06",
    "規程例外承認",
    "規程上の例外がある場合、必要な承認者レベルによる文書化された例外承認で裏付けられていること。",
    "ExpenseFlowレポート例外フラグ; 例外承認ファイル",
  ],
  [
    "ATTR-07",
    "重複経費チェック",
    "同一従業員について、同一または類似のベンダー、日付、金額、領収書番号を持つ重複経費が存在しないこと。",
    "ExpenseFlowエクスポート母集団; 重複候補資料",
  ],
  [
    "ATTR-08",
    "会計分類",
    "コストセンター、法人、プロジェクトコード、配賦が、従業員および業務目的に照らして合理的であること。",
    "ExpenseFlowエクスポート; ExpenseFlowレポート配賦セクション",
  ],
];

const expenseTypeRuleRows = [
  [
    "Airfare",
    "AIR-01",
    "搭乗クラス",
    "ビジネスクラスまたはファーストクラスについてVP承認が添付されている場合を除き、エコノミーまたはコーチクラスであること。",
    "ビジネス/ファーストクラスはVP承認が必要",
    "日程表またはeチケット; 非エコノミーの場合は承認メモ",
  ],
  [
    "Airfare",
    "AIR-02",
    "日程表による裏付け",
    "日程表には旅行者名、出発地、目的地、旅行日、チケット番号、総運賃が記載されていること。",
    "すべての航空券請求",
    "日程表またはeチケット領収書",
  ],
  [
    "Hotel/Lodging",
    "HOT-01",
    "1泊あたり料金上限",
    "税抜の1泊あたり客室料金は、例外承認が添付されていない限り、適用される上限を超えてはならない。",
    "国内USD 250; 海外USD 300",
    "明細付きホテル明細書; 上限超過の場合は例外承認",
  ],
  [
    "Hotel/Lodging",
    "HOT-02",
    "明細付きホテル明細書",
    "ホテル明細書には客室料金、税金、客室以外の料金が明細表示されていること。",
    "すべての宿泊請求",
    "ホテル明細書",
  ],
  [
    "Meal - Individual",
    "MEAL-01",
    "個人食事の日次上限",
    "個人食事代は日次上限を超えてはならない。",
    "1人1日あたりUSD 60",
    "USD 75超の場合は領収書; ExpenseFlowレポートの業務目的",
  ],
  [
    "Meal - Individual",
    "MEAL-02",
    "領収書基準額",
    "USD 75を超える個人食事には領収書が必要。",
    "> USD 75",
    "基準額超過時の領収書",
  ],
  [
    "Client Entertainment",
    "ENT-01",
    "参加者リスト",
    "参加者リストには、参加者名、会社名、役割、業務上の関係が含まれていること。",
    "すべての接待交際費請求",
    "参加者リストまたは会議招待",
  ],
  [
    "Client Entertainment",
    "ENT-02",
    "明細付き領収書",
    "接待交際費には金額にかかわらず明細付き領収書が必要。",
    "すべての接待交際費請求",
    "明細付き飲食店領収書",
  ],
  [
    "Taxi/Rideshare",
    "TAXI-01",
    "乗車詳細",
    "領収書には日付、ベンダー、金額、出発地、目的地、業務目的が含まれていること。",
    "USD 25以上の乗車は領収書が必要",
    "ライドシェア領収書",
  ],
  [
    "Taxi/Rideshare",
    "TAXI-02",
    "チップ上限",
    "文書化された理由が承認されている場合を除き、チップは運賃の20%を超えてはならない。",
    "チップ <= 運賃の20%",
    "ライドシェア領収書詳細",
  ],
  [
    "Personal Car Mileage",
    "MIL-01",
    "走行距離単価",
    "精算額は、承認済みマイル数に現行の走行距離単価を乗じた金額であること。",
    "1マイルあたりUSD 0.67",
    "ExpenseFlow走行距離明細; 単価表",
  ],
  [
    "Personal Car Mileage",
    "MIL-02",
    "経路による裏付け",
    "請求マイルは経路地図または走行記録で裏付けられていること。",
    "承認がない限り、請求マイルは裏付け経路距離を超過不可",
    "経路資料または走行記録",
  ],
  [
    "Office Supplies/IT Equipment",
    "IT-01",
    "購買承認",
    "USD 500を超えるIT機器は購入前に購買承認が必要。",
    "> USD 500",
    "領収書; 購買承認",
  ],
  [
    "Office Supplies/IT Equipment",
    "IT-02",
    "業務利用品",
    "購入品は業務利用目的であり、会社ユーザーまたは資産台帳に割り当てられていること。",
    "すべてのIT機器および事務用品請求",
    "領収書; 該当する場合は資産または割当メモ",
  ],
  [
    "Training/Conference",
    "TRN-01",
    "事前承認",
    "USD 500を超える研修またはカンファレンス費用は、登録前にマネージャー事前承認が必要。",
    "> USD 500",
    "事前承認メモまたは研修申請",
  ],
  [
    "Training/Conference",
    "TRN-02",
    "アジェンダおよび出席",
    "アジェンダまたは登録確認により、業務関連性および出席を裏付けること。",
    "すべての研修/カンファレンス請求",
    "アジェンダ、登録確認、または出席証明",
  ],
];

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

function rowToObject(headers, values) {
  return Object.fromEntries(headers.map((header, index) => [header, values[index] ?? ""]));
}

function objectToRow(headers, row) {
  return headers.map((header) => row[header] ?? "");
}

async function main() {
  await fs.access(sourcePath);
  const workbook = await importWorkbook(sourcePath);

  const readmeSheet = workbook.worksheets.getItem("README");
  readmeSheet.getRange("A1:B9").values = [
    ["従業員経費精算 ExpenseFlow サンプルテストデータ", ""],
    [
      "目的",
      "AI監査エージェントが、ExpenseFlowエクスポートデータ、エビデンス、共通観点、経費タイプ別ルールを用いて従業員経費サンプルテストを実施できるかを検証するためのデータです。",
    ],
    ["生成日", "2026-06-01"],
    ["母集団件数", "12"],
    ["抽出サンプル数", "8"],
    ["期待される確認件数", "80"],
    ["期待結果の内訳", "OK: 66; N/A: 5; NG: 9"],
    [
      "主要ワークフロー",
      "Testing_Matrixを単一の入力シートとして使用します。1行1サンプル。A:I列はサンプルメタデータ、J:O列はエビデンス抽出情報、P:Q列は規程名と要件、R:W列は事前承認または例外承認情報、X:AE列は共通観点の評価結果、AF:AG列は例外コードと注記です。",
    ],
    ["データセットルート", datasetDir],
  ];

  const testingSheet = workbook.worksheets.getItem("Testing_Matrix");
  const testingRange = testingSheet.getRange("A1:AG9");
  const values = testingRange.values.map((row) => row.map((value) => value ?? ""));
  const headers = values[0];
  const localizedRows = values.slice(1).map((valueRow) => {
    const row = rowToObject(headers, valueRow);
    const update = testingUpdates[row.SampleID];
    if (!update) {
      return valueRow;
    }
    return objectToRow(headers, { ...row, ...update });
  });
  testingRange.values = [headers, ...localizedRows];

  workbook.worksheets
    .getItem("Common_Attributes")
    .getRange("A2:D9").values = commonAttributeRows;
  workbook.worksheets
    .getItem("Expense_Type_Rules")
    .getRange("A2:F17").values = expenseTypeRuleRows;

  const preview = await workbook.inspect({
    kind: "table",
    range: "Testing_Matrix!J1:AG9",
    include: "values,formulas",
    tableMaxRows: 9,
    tableMaxCols: 24,
    tableMaxCellChars: 100,
    maxChars: 7000,
  });
  console.log(preview.ndjson);

  const formulaErrors = await workbook.inspect({
    kind: "match",
    searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
    options: { useRegex: true, maxResults: 300 },
    summary: "final formula error scan",
  });
  console.log(formulaErrors.ndjson);

  const oldProductName = await workbook.inspect({
    kind: "match",
    searchTerm: "Concur",
    options: { maxResults: 20 },
    summary: "legacy product name scan",
  });
  console.log(oldProductName.ndjson);

  await renderCheck(workbook, "Testing_Matrix");
  await renderCheck(workbook, "Common_Attributes");
  await renderCheck(workbook, "Expense_Type_Rules");

  await fs.mkdir(path.dirname(outputPath), { recursive: true });
  const output = await SpreadsheetFile.exportXlsx(workbook);
  await output.save(outputPath);

  const savedWorkbook = await importWorkbook(outputPath);
  const savedTesting = savedWorkbook.worksheets.getItem("Testing_Matrix").getRange("J2:W9").values;
  if (!String(savedTesting[0][0]).includes("ExpenseFlowレポート")) {
    throw new Error("Japanese localized Testing_Matrix values were not saved.");
  }

  console.log(`saved ${outputPath}`);
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
