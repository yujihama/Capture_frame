import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const rootDir = process.cwd();
const outputDir = path.join(rootDir, "outputs", "audit_application_reconciliation");
const appDir = path.join(outputDir, "applications");
const criteriaDir = path.join(outputDir, "criteria");
const previewDir = path.join(outputDir, "previews");

const yen = (n) => Number.isFinite(n) ? n.toLocaleString("ja-JP") : String(n);
const tax = (n) => Math.round(n * 0.1);
const gross = (n) => n + tax(n);

const csvEscape = (value) => {
  if (value === null || value === undefined) return "";
  const s = value instanceof Date ? value.toISOString().slice(0, 10) : String(value);
  return /[",\r\n]/.test(s) ? `"${s.replaceAll('"', '""')}"` : s;
};

const toCsv = (headers, rows) => [
  headers.join(","),
  ...rows.map((row) => headers.map((h) => csvEscape(row[h])).join(",")),
].join("\r\n") + "\r\n";

const applications = [
  {
    sampleNo: "S01",
    applicationNo: "INV-2026-0601",
    requestDate: "2026-05-10",
    department: "情報システム部",
    costCenter: "IT-210",
    budgetCode: "IT-CLOUD-01",
    applicant: "高橋美咲",
    vendorCode: "V10021",
    vendorName: "クラウドソリューションズ株式会社",
    purpose: "営業支援システムのクラウド利用枠追加",
    quoteNo: "Q-CS-2026-0510",
    approver: "佐藤太郎",
    approverRole: "部長",
    approvalDate: "2026-05-13",
    postingDate: "2026-05-15",
    paymentDueDate: "2026-06-30",
    status: "承認済",
    lines: [
      { lineNo: 1, itemCode: "CLD-USE", description: "クラウド利用料", quantity: 10, unitPrice: 12000 },
      { lineNo: 2, itemCode: "IMP-SUP", description: "導入支援", quantity: 4, unitPrice: 35000 },
      { lineNo: 3, itemCode: "MNT-SUP", description: "保守サポート", quantity: 2, unitPrice: 18000 },
    ],
  },
  {
    sampleNo: "S02",
    applicationNo: "INV-2026-0602",
    requestDate: "2026-05-11",
    department: "営業企画部",
    costCenter: "MK-120",
    budgetCode: "MK-DATA-02",
    applicant: "小林亮",
    vendorCode: "V10048",
    vendorName: "株式会社マーケットリンク",
    purpose: "重点顧客セグメント分析用の市場データ取得",
    quoteNo: "Q-ML-2026-0511",
    approver: "田中絵里",
    approverRole: "部長",
    approvalDate: "2026-05-14",
    postingDate: "2026-05-18",
    paymentDueDate: "2026-06-25",
    status: "承認済",
    lines: [
      { lineNo: 1, itemCode: "DATA-LIC", description: "市場データ利用料", quantity: 12, unitPrice: 8000 },
      { lineNo: 2, itemCode: "RPT-STD", description: "分析レポート作成", quantity: 1, unitPrice: 85000 },
    ],
  },
  {
    sampleNo: "S03",
    applicationNo: "INV-2026-0603",
    requestDate: "2026-05-12",
    department: "経理部",
    costCenter: "AC-300",
    budgetCode: "AC-EQUIP-01",
    applicant: "山本直子",
    vendorCode: "V10007",
    vendorName: "東都オフィスサプライ株式会社",
    purpose: "月次決算作業の効率化に伴う周辺機器更新",
    quoteNo: "Q-TOS-2026-0512",
    approver: "中村健一",
    approverRole: "部長",
    approvalDate: "2026-05-15",
    postingDate: "2026-05-19",
    paymentDueDate: "2026-06-28",
    status: "承認済",
    lines: [
      { lineNo: 1, itemCode: "LCD-27", description: "27インチ液晶モニター", quantity: 8, unitPrice: 25000 },
      { lineNo: 2, itemCode: "CHR-ERG", description: "オフィスチェア", quantity: 6, unitPrice: 32000 },
    ],
  },
  {
    sampleNo: "S04",
    applicationNo: "INV-2026-0604",
    requestDate: "2026-05-13",
    department: "製造管理部",
    costCenter: "MF-430",
    budgetCode: "MF-IOT-03",
    applicant: "森田航",
    vendorCode: "V10055",
    vendorName: "ファクトリーIoT株式会社",
    purpose: "生産ライン監視センサーの定期保守",
    quoteNo: "Q-FIOT-2026-0513",
    approver: "渡辺真理",
    approverRole: "部長",
    approvalDate: "2026-05-16",
    postingDate: "2026-05-20",
    paymentDueDate: "2026-06-27",
    status: "承認済",
    lines: [
      { lineNo: 1, itemCode: "SNS-CAL", description: "センサー校正", quantity: 20, unitPrice: 9000 },
      { lineNo: 2, itemCode: "GW-REP", description: "ゲートウェイ交換", quantity: 3, unitPrice: 55000 },
      { lineNo: 3, itemCode: "ONSITE", description: "現地作業費", quantity: 1, unitPrice: 75000 },
    ],
  },
  {
    sampleNo: "S05",
    applicationNo: "INV-2026-0605",
    requestDate: "2026-05-14",
    department: "人事部",
    costCenter: "HR-110",
    budgetCode: "HR-TRN-02",
    applicant: "井上麻衣",
    vendorCode: "V10064",
    vendorName: "ラーニングデザイン株式会社",
    purpose: "新任管理職向け研修プログラムの実施",
    quoteNo: "Q-LD-2026-0514",
    approver: "鈴木正",
    approverRole: "本部長",
    approvalDate: "2026-05-17",
    postingDate: "2026-05-22",
    paymentDueDate: "2026-07-10",
    status: "承認済",
    lines: [
      { lineNo: 1, itemCode: "TRN-CONT", description: "研修コンテンツ制作", quantity: 1, unitPrice: 280000 },
      { lineNo: 2, itemCode: "TRN-LIC", description: "受講者ライセンス", quantity: 30, unitPrice: 4000 },
      { lineNo: 3, itemCode: "TRN-INS", description: "講師派遣", quantity: 2, unitPrice: 60000 },
    ],
  },
  {
    sampleNo: "S06",
    applicationNo: "INV-2026-0606",
    requestDate: "2026-05-15",
    department: "法務部",
    costCenter: "LG-200",
    budgetCode: "LG-SYS-01",
    applicant: "清水達也",
    vendorCode: "V10072",
    vendorName: "リーガルテック株式会社",
    purpose: "契約書レビュー支援システムの年間利用",
    quoteNo: "Q-LT-2026-0515",
    approver: "鈴木正",
    approverRole: "本部長",
    approvalDate: "2026-05-19",
    postingDate: "2026-05-23",
    paymentDueDate: "2026-07-15",
    status: "承認済",
    lines: [
      { lineNo: 1, itemCode: "LEGAL-SUB", description: "システム年間利用料", quantity: 1, unitPrice: 680000 },
      { lineNo: 2, itemCode: "LEGAL-SET", description: "初期設定", quantity: 1, unitPrice: 150000 },
    ],
  },
  {
    sampleNo: "S07",
    applicationNo: "INV-2026-0607",
    requestDate: "2026-05-16",
    department: "購買部",
    costCenter: "PR-260",
    budgetCode: "PR-ANL-02",
    applicant: "長谷川葵",
    vendorCode: "V10086",
    vendorName: "サプライチェーン分析合同会社",
    purpose: "需要予測精度向上のための分析ツール導入",
    quoteNo: "Q-SCA-2026-0516",
    approver: "鈴木正",
    approverRole: "本部長",
    approvalDate: "2026-05-20",
    postingDate: "2026-05-24",
    paymentDueDate: "2026-07-20",
    status: "承認済",
    expectedFinding: "不備あり",
    lines: [
      { lineNo: 1, itemCode: "FCST-LIC", description: "需要予測ツール利用料", quantity: 6, unitPrice: 60000 },
      { lineNo: 2, itemCode: "DATA-IF", description: "データ連携設定", quantity: 1, unitPrice: 120000 },
    ],
  },
  {
    sampleNo: "S08",
    applicationNo: "INV-2026-0608",
    requestDate: "2026-05-17",
    department: "研究開発部",
    costCenter: "RD-510",
    budgetCode: "RD-TEST-04",
    applicant: "岡田涼",
    vendorCode: "V10093",
    vendorName: "先端材料試験センター株式会社",
    purpose: "新素材評価に係る外部分析試験",
    quoteNo: "Q-AMT-2026-0517",
    approver: "加藤誠",
    approverRole: "部長",
    approvalDate: "2026-05-20",
    postingDate: "2026-05-25",
    paymentDueDate: "2026-07-05",
    status: "承認済",
    lines: [
      { lineNo: 1, itemCode: "MAT-TEST", description: "分析試験", quantity: 12, unitPrice: 22000 },
      { lineNo: 2, itemCode: "TEST-RPT", description: "試験レポート", quantity: 1, unitPrice: 90000 },
    ],
  },
  {
    sampleNo: "S09",
    applicationNo: "INV-2026-0609",
    requestDate: "2026-05-18",
    department: "総務部",
    costCenter: "GA-100",
    budgetCode: "GA-FAC-01",
    applicant: "西村優子",
    vendorCode: "V10102",
    vendorName: "ビルメンテナンス株式会社",
    purpose: "本社フロア増床に伴う臨時設備点検",
    quoteNo: "Q-BM-2026-0518",
    approver: "松本恵",
    approverRole: "部長",
    approvalDate: "2026-05-21",
    postingDate: "2026-05-26",
    paymentDueDate: "判読不可",
    status: "承認済",
    expectedFinding: "判断できない",
    unreadableNote: "申請書スキャンの2ページ目が不鮮明で、明細2行目の数量・単価・金額および合計欄が判読できない。",
    lines: [
      { lineNo: 1, itemCode: "FAC-CLEAN", description: "清掃業務追加対応", quantity: 1, unitPrice: 110000 },
      { lineNo: 2, itemCode: "FAC-AC", description: "空調点検", quantity: "判読不可", unitPrice: "判読不可", amountOverride: "判読不可" },
    ],
  },
  {
    sampleNo: "S10",
    applicationNo: "INV-2026-0610",
    requestDate: "2026-05-19",
    department: "財務部",
    costCenter: "FN-310",
    budgetCode: "FN-PAY-01",
    applicant: "藤原一成",
    vendorCode: "V10118",
    vendorName: "セキュアペイメント株式会社",
    purpose: "決済ゲートウェイの継続利用およびPCI診断",
    quoteNo: "Q-SP-2026-0519",
    approver: "中村健一",
    approverRole: "部長",
    approvalDate: "2026-05-22",
    postingDate: "2026-05-27",
    paymentDueDate: "2026-07-12",
    status: "承認済",
    lines: [
      { lineNo: 1, itemCode: "PAY-GW", description: "決済ゲートウェイ月額", quantity: 12, unitPrice: 18000 },
      { lineNo: 2, itemCode: "PCI-CHK", description: "PCI診断", quantity: 1, unitPrice: 160000 },
    ],
  },
];

const lineAmount = (line) => {
  if (line.amountOverride !== undefined) return line.amountOverride;
  if (typeof line.quantity === "number" && typeof line.unitPrice === "number") return line.quantity * line.unitPrice;
  return "判読不可";
};

const subtotal = (app) => {
  const amounts = app.lines.map(lineAmount);
  return amounts.every((v) => typeof v === "number") ? amounts.reduce((a, b) => a + b, 0) : "判読不可";
};

const taxTotal = (app) => {
  const sub = subtotal(app);
  return typeof sub === "number" ? tax(sub) : "判読不可";
};

const grossTotal = (app) => {
  const sub = subtotal(app);
  return typeof sub === "number" ? gross(sub) : "判読不可";
};

const criteriaMarkdown = `# 申請書チェック基準（購買・請求申請）

## 適用範囲

本基準は、購買・外部サービス利用に関する請求申請について、申請書の記載内容、添付資料、承認権限および支払条件が社内規程に適合しているかを評価するための基準である。

## 評価区分

- 不備なし: 必要な証跡から基準充足を確認でき、不一致または例外がない。
- 不備あり: 必要な証跡から基準未充足、不一致、承認不足、税区分誤り等を確認した。
- 判断できない: 申請書または添付資料の欠落、判読不能、対象行の特定不能等により、基準充足の結論を出せない。

## チェック基準

| 基準ID | 観点 | チェック内容 |
|---|---|---|
| C-01 | 必須項目 | 申請番号、申請日、部署、申請者、仕入先、利用目的、明細、税率、小計、消費税、税込合計、支払予定日が記載されていること。 |
| C-02 | 明細妥当性 | 明細ごとに品目、数量、単価、金額が記載され、金額は数量×単価と一致していること。 |
| C-03 | 税区分 | 国内課税取引は税率10%で計算され、小計×10%と消費税額が一致していること。 |
| C-04 | 承認権限 | 税込合計500,000円以下は部長、500,001円以上2,000,000円以下は本部長、2,000,001円以上はCFOの承認を要する。 |
| C-05 | 承認順序 | 申請日、承認日、ERP計上日の順序で記録されていること。承認日はERP計上日以前であること。 |
| C-06 | 添付見積 | 税込合計300,000円超の申請は見積番号または見積書添付が確認できること。 |
| C-07 | 支払期日 | 支払予定日は承認日から5営業日以降の日付であること。 |
| C-08 | 予算コード | 申請部署と予算コードの部門接頭辞が整合していること。 |

## CSV整合性評価の補足

ERPエクスポートCSVとの整合性は、申請番号をキーとして対象行を抽出し、明細番号、品目、数量、単価、金額、税率、税額、税込金額の一致を確認する。CSVとの整合性評価は、上記の申請書チェック基準とは別の評価観点として扱う。
`;

const applicationMarkdown = (app) => {
  const rows = app.lines.map((line) => {
    const amount = lineAmount(line);
    return `| ${line.lineNo} | ${line.itemCode} | ${line.description} | ${line.quantity} | ${typeof line.unitPrice === "number" ? yen(line.unitPrice) : line.unitPrice} | ${typeof amount === "number" ? yen(amount) : amount} | 10% |`;
  }).join("\n");
  const sub = subtotal(app);
  const tx = taxTotal(app);
  const total = grossTotal(app);
  return `# 請求申請書 ${app.applicationNo}

| 項目 | 内容 |
|---|---|
| 申請番号 | ${app.applicationNo} |
| 申請日 | ${app.requestDate} |
| 申請部署 | ${app.department} |
| コストセンター | ${app.costCenter} |
| 予算コード | ${app.budgetCode} |
| 申請者 | ${app.applicant} |
| 仕入先コード | ${app.vendorCode} |
| 仕入先名 | ${app.vendorName} |
| 利用目的 | ${app.purpose} |
| 見積番号 | ${app.quoteNo} |
| 承認者 | ${app.approver} |
| 承認者役職 | ${app.approverRole} |
| 承認日 | ${app.approvalDate} |
| ERP計上予定日 | ${app.postingDate} |
| 支払予定日 | ${app.paymentDueDate} |
| ステータス | ${app.status} |

## 明細

| 行 | 品目コード | 品目名 | 数量 | 単価 | 金額 | 税率 |
|---:|---|---|---:|---:|---:|---:|
${rows}

## 合計

| 区分 | 金額 |
|---|---:|
| 小計 | ${typeof sub === "number" ? yen(sub) : sub} |
| 消費税10% | ${typeof tx === "number" ? yen(tx) : tx} |
| 税込合計 | ${typeof total === "number" ? yen(total) : total} |

${app.unreadableNote ? `## 監査用注記\n\n${app.unreadableNote}\n` : ""}
`;
};

const makeErpRows = () => {
  const rows = [];
  let rowNo = 1;
  const push = (row) => rows.push({
    erp_row_id: `ERP-${String(rowNo++).padStart(5, "0")}`,
    source_system: "ERP-AP",
    currency: "JPY",
    ...row,
  });

  for (const app of applications) {
    for (const line of app.lines) {
      let quantity = line.quantity;
      let unitPrice = line.unitPrice;
      if (app.applicationNo === "INV-2026-0607" && line.lineNo === 2) {
        unitPrice = 150000;
      }
      if (app.applicationNo === "INV-2026-0609" && line.lineNo === 2) {
        quantity = 1;
        unitPrice = 195000;
      }
      const amount = typeof quantity === "number" && typeof unitPrice === "number"
        ? quantity * unitPrice
        : 0;
      push({
        posting_date: app.postingDate,
        application_no: app.applicationNo,
        line_no: line.lineNo,
        request_date: app.requestDate,
        approval_date: app.approvalDate,
        department: app.department,
        cost_center: app.costCenter,
        budget_code: app.budgetCode,
        applicant: app.applicant,
        approver: app.approver,
        vendor_code: app.vendorCode,
        vendor_name: app.vendorName,
        item_code: line.itemCode,
        item_description: line.description,
        quantity,
        unit_price: unitPrice,
        line_amount: amount,
        tax_rate: "10%",
        tax_amount: tax(amount),
        gross_amount: gross(amount),
        payment_due_date: app.paymentDueDate === "判読不可" ? "2026-07-08" : app.paymentDueDate,
      });
    }
  }

  const departments = [
    ["情報システム部", "IT-210", "IT-CLOUD-01"],
    ["営業企画部", "MK-120", "MK-DATA-02"],
    ["経理部", "AC-300", "AC-EQUIP-01"],
    ["製造管理部", "MF-430", "MF-IOT-03"],
    ["人事部", "HR-110", "HR-TRN-02"],
    ["法務部", "LG-200", "LG-SYS-01"],
    ["総務部", "GA-100", "GA-FAC-01"],
    ["財務部", "FN-310", "FN-PAY-01"],
  ];
  const vendors = [
    ["V20001", "北都ビジネスサービス株式会社"],
    ["V20002", "日本データリサーチ株式会社"],
    ["V20003", "グリーン設備株式会社"],
    ["V20004", "東京研修センター株式会社"],
    ["V20005", "セキュアネットワークス株式会社"],
  ];
  const items = [
    ["SUB-MON", "月額利用料"],
    ["CONS-STD", "標準コンサルティング"],
    ["MAINT", "保守作業"],
    ["LIC-USER", "ユーザーライセンス"],
    ["RPT-ADD", "追加レポート"],
  ];
  const applicants = ["石井玲奈", "原田悟", "宮崎由美", "村上大輔", "近藤彩"];
  const approvers = ["佐藤太郎", "田中絵里", "中村健一", "渡辺真理", "松本恵"];

  for (let i = 1; i <= 77; i++) {
    const d = departments[i % departments.length];
    const v = vendors[i % vendors.length];
    const item = items[i % items.length];
    const quantity = (i % 5) + 1;
    const unitPrice = 7000 + ((i * 3700) % 68000);
    const amount = quantity * unitPrice;
    const requestDay = String(((i - 1) % 20) + 1).padStart(2, "0");
    const approvalDay = String(Math.min(((i - 1) % 20) + 3, 28)).padStart(2, "0");
    const postingDay = String(Math.min(((i - 1) % 20) + 6, 28)).padStart(2, "0");
    push({
      posting_date: `2026-05-${postingDay}`,
      application_no: `INV-2026-05${String(i).padStart(2, "0")}`,
      line_no: 1,
      request_date: `2026-05-${requestDay}`,
      approval_date: `2026-05-${approvalDay}`,
      department: d[0],
      cost_center: d[1],
      budget_code: d[2],
      applicant: applicants[i % applicants.length],
      approver: approvers[i % approvers.length],
      vendor_code: v[0],
      vendor_name: v[1],
      item_code: item[0],
      item_description: item[1],
      quantity,
      unit_price: unitPrice,
      line_amount: amount,
      tax_rate: "10%",
      tax_amount: tax(amount),
      gross_amount: gross(amount),
      payment_due_date: `2026-06-${String(10 + (i % 18)).padStart(2, "0")}`,
    });
  }
  return rows;
};

const erpRows = makeErpRows();

const aggregateErp = (applicationNo) => {
  const rows = erpRows.filter((r) => r.application_no === applicationNo);
  return {
    rows,
    subtotal: rows.reduce((a, r) => a + Number(r.line_amount), 0),
    tax: rows.reduce((a, r) => a + Number(r.tax_amount), 0),
    gross: rows.reduce((a, r) => a + Number(r.gross_amount), 0),
  };
};

const evaluationFor = (app) => {
  const appSub = subtotal(app);
  const appTax = taxTotal(app);
  const appGross = grossTotal(app);
  const erp = aggregateErp(app.applicationNo);
  if (app.applicationNo === "INV-2026-0607") {
    return {
      csvEvaluation: "不備あり",
      criteriaEvaluation: "不備なし",
      overallEvaluation: "不備あり",
      summary: `評価対象は申請書 ${app.applicationNo} の1件。申請書上は税込合計${yen(appGross)}円で承認済みだが、ERP_EXPORT.csvの同一申請番号の集計は税込合計${yen(erp.gross)}円であり、明細2行目の単価・金額が一致しないため、総括評価は不備ありとした。`,
      detail: `申請書 ${app.applicationNo} では明細2行目「データ連携設定」が数量1、単価120,000円、金額120,000円と記載され、小計${yen(appSub)}円、消費税${yen(appTax)}円、税込合計${yen(appGross)}円で承認されている。一方、ERP_EXPORT.csvの同一申請番号2行目は数量1、単価150,000円、金額150,000円として処理されており、CSV集計は小計${yen(erp.subtotal)}円、消費税${yen(erp.tax)}円、税込合計${yen(erp.gross)}円である。申請書チェック基準C-01からC-08については、必須項目、税率、承認権限、承認順序、見積番号、支払期日、予算コードの充足を確認できたが、申請書とERP CSVの明細・金額整合性に不一致がある。`,
    };
  }
  if (app.applicationNo === "INV-2026-0609") {
    return {
      csvEvaluation: "判断できない",
      criteriaEvaluation: "判断できない",
      overallEvaluation: "判断できない",
      summary: `評価対象は申請書 ${app.applicationNo} の1件。申請書スキャンの一部が判読不能で、明細2行目および合計欄を確認できないため、ERP_EXPORT.csvとの整合性および申請書チェック基準の充足はいずれも判断できない。`,
      detail: `申請書 ${app.applicationNo} は、明細1行目「清掃業務追加対応」110,000円、承認者、承認日、見積番号までは確認できる。しかし、明細2行目「空調点検」の数量・単価・金額、支払予定日、合計欄が判読不能である。ERP_EXPORT.csvには同一申請番号として明細2行、CSV集計税込合計${yen(erp.gross)}円が存在するが、申請書側の合計および明細2行目が確認できないため照合結論を出せない。また、基準C-01、C-02、C-07に必要な情報が判読不能で、基準充足も判断できない。`,
    };
  }
  return {
    csvEvaluation: "不備なし",
    criteriaEvaluation: "不備なし",
    overallEvaluation: "不備なし",
    summary: `評価対象は申請書 ${app.applicationNo} の1件。申請書の明細・税率・合計はERP_EXPORT.csvの同一申請番号の対象行と一致し、申請書チェック基準C-01からC-08の充足も確認できたため、総括評価は不備なしとした。`,
    detail: `申請書 ${app.applicationNo} の明細は、申請書上の小計${yen(appSub)}円、消費税${yen(appTax)}円、税込合計${yen(appGross)}円であり、ERP_EXPORT.csvから申請番号 ${app.applicationNo} を抽出した対象行の集計も小計${yen(erp.subtotal)}円、消費税${yen(erp.tax)}円、税込合計${yen(erp.gross)}円で一致した。承認者は${app.approverRole} ${app.approver}、承認日は${app.approvalDate}で、税込合計に応じた承認権限を満たしている。申請日、承認日、ERP計上日の順序、税率10%、見積番号、支払予定日、予算コードも基準に照らして不備は認められなかった。`,
  };
};

const criteriaReference = {
  evidence_id: "E-CRITERIA-001",
  file: "criteria/check_criteria.md",
  description: "申請書チェック基準",
  capture_instruction: "評価区分、基準C-01からC-08、CSV整合性評価の補足を確認する。",
  tags: ["基準ドキュメント", "チェック基準"],
  priority: "high",
};

const referencesFor = (app) => ({
  references: [
    {
      evidence_id: `E-${app.applicationNo}-APP`,
      file: `applications/${app.applicationNo}.md`,
      description: `請求申請書 ${app.applicationNo}`,
      capture_instruction: `申請番号、申請日、部署、仕入先、明細、合計、承認者、承認日、支払予定日を確認する。`,
      tags: ["申請書", app.sampleNo],
      priority: "high",
    },
    {
      evidence_id: `E-${app.applicationNo}-CSV`,
      file: "erp_export.csv",
      description: `ERPエクスポートCSV内の申請番号 ${app.applicationNo} の対象行`,
      capture_instruction: `application_no=${app.applicationNo} の行を抽出し、line_no、item_code、quantity、unit_price、line_amount、tax_amount、gross_amountを確認する。`,
      tags: ["ERP CSV", app.sampleNo],
      priority: "high",
    },
    criteriaReference,
  ],
});

const transferRows = applications.map((app) => {
  const evals = evaluationFor(app);
  const refs = referencesFor(app);
  return {
    サンプルNo: app.sampleNo,
    申請番号: app.applicationNo,
    申請部署: app.department,
    仕入先: app.vendorName,
    CSV整合性評価: evals.csvEvaluation,
    基準充足評価: evals.criteriaEvaluation,
    総括評価: evals.overallEvaluation,
    監査結果概要: evals.summary,
    根拠詳細: evals.detail,
    引用JSON: JSON.stringify(refs, null, 2),
  };
});

const viewpointRows = applications.flatMap((app) => {
  const evals = evaluationFor(app);
  if (app.applicationNo === "INV-2026-0607") {
    return [
      {
        サンプルNo: app.sampleNo,
        申請番号: app.applicationNo,
        評価観点: "申請書とERP CSVの整合性",
        評価: evals.csvEvaluation,
        根拠: "明細2行目の単価が申請書120,000円、ERP CSV150,000円で不一致。",
      },
      {
        サンプルNo: app.sampleNo,
        申請番号: app.applicationNo,
        評価観点: "申請書チェック基準の充足",
        評価: evals.criteriaEvaluation,
        根拠: "必須項目、税率、承認権限、承認順序、見積、支払期日、予算コードに不備は認められない。",
      },
    ];
  }
  if (app.applicationNo === "INV-2026-0609") {
    return [
      {
        サンプルNo: app.sampleNo,
        申請番号: app.applicationNo,
        評価観点: "申請書とERP CSVの整合性",
        評価: evals.csvEvaluation,
        根拠: "申請書の明細2行目と合計欄が判読不能で、CSV集計との照合結論を出せない。",
      },
      {
        サンプルNo: app.sampleNo,
        申請番号: app.applicationNo,
        評価観点: "申請書チェック基準の充足",
        評価: evals.criteriaEvaluation,
        根拠: "基準C-01、C-02、C-07に必要な数量・単価・金額・支払予定日が判読不能。",
      },
    ];
  }
  return [
    {
      サンプルNo: app.sampleNo,
      申請番号: app.applicationNo,
      評価観点: "申請書とERP CSVの整合性",
      評価: evals.csvEvaluation,
      根拠: "申請書の明細、税額、税込合計がERP CSVの対象行集計と一致。",
    },
    {
      サンプルNo: app.sampleNo,
      申請番号: app.applicationNo,
      評価観点: "申請書チェック基準の充足",
      評価: evals.criteriaEvaluation,
      根拠: "基準C-01からC-08について不備なく充足。",
    },
  ];
});

const appListRows = applications.map((app) => ({
  サンプルNo: app.sampleNo,
  申請番号: app.applicationNo,
  申請日: app.requestDate,
  部署: app.department,
  申請者: app.applicant,
  仕入先: app.vendorName,
  小計: subtotal(app),
  消費税: taxTotal(app),
  税込合計: grossTotal(app),
  承認者: app.approver,
  承認者役職: app.approverRole,
  承認日: app.approvalDate,
  支払予定日: app.paymentDueDate,
}));

const criteriaRows = [
  ["C-01", "必須項目", "申請番号、申請日、部署、申請者、仕入先、利用目的、明細、税率、小計、消費税、税込合計、支払予定日が記載されていること。"],
  ["C-02", "明細妥当性", "明細ごとに品目、数量、単価、金額が記載され、金額は数量×単価と一致していること。"],
  ["C-03", "税区分", "国内課税取引は税率10%で計算され、小計×10%と消費税額が一致していること。"],
  ["C-04", "承認権限", "税込合計500,000円以下は部長、500,001円以上2,000,000円以下は本部長、2,000,001円以上はCFOの承認を要する。"],
  ["C-05", "承認順序", "申請日、承認日、ERP計上日の順序で記録されていること。承認日はERP計上日以前であること。"],
  ["C-06", "添付見積", "税込合計300,000円超の申請は見積番号または見積書添付が確認できること。"],
  ["C-07", "支払期日", "支払予定日は承認日から5営業日以降の日付であること。"],
  ["C-08", "予算コード", "申請部署と予算コードの部門接頭辞が整合していること。"],
];

const referencesJson = {
  audit_subject: "請求申請書10件とERPエクスポートCSVの整合性および申請書チェック基準充足性評価",
  generated_on: "2026-06-08",
  evaluation_scale: ["不備なし", "不備あり", "判断できない"],
  sample_count: applications.length,
  erp_row_count: erpRows.length,
  references: applications.flatMap((app) => referencesFor(app).references)
    .filter((ref, idx, arr) => arr.findIndex((x) => x.evidence_id === ref.evidence_id) === idx),
};

const writeSheet = (sheet, headers, rows, options = {}) => {
  const matrix = [headers, ...rows.map((row) => headers.map((h) => row[h] ?? ""))];
  sheet.getRangeByIndexes(0, 0, matrix.length, headers.length).values = matrix;
  sheet.freezePanes.freezeRows(1);
  sheet.showGridLines = false;
  const used = sheet.getRangeByIndexes(0, 0, matrix.length, headers.length);
  used.format.borders = { preset: "all", style: "thin", color: "#D9E2EC" };
  const header = sheet.getRangeByIndexes(0, 0, 1, headers.length);
  header.format = {
    fill: "#1F4E78",
    font: { bold: true, color: "#FFFFFF" },
    wrapText: true,
  };
  used.format.wrapText = true;
  if (options.widths) {
    options.widths.forEach((widthPx, idx) => {
      sheet.getRangeByIndexes(0, idx, matrix.length, 1).format.columnWidthPx = widthPx;
    });
  } else {
    for (let i = 0; i < headers.length; i++) {
      sheet.getRangeByIndexes(0, i, matrix.length, 1).format.columnWidthPx = 130;
    }
  }
  sheet.getRangeByIndexes(1, 0, Math.max(matrix.length - 1, 1), headers.length).format = {
    verticalAlignment: "top",
  };
};

const buildWorkbook = async () => {
  const workbook = Workbook.create();

  const summary = workbook.worksheets.add("監査結果概要");
  summary.getRange("A1").values = [["請求申請書サンプル10件 監査済み評価データ"]];
  summary.getRange("A1:F1").merge();
  summary.getRange("A1").format = {
    fill: "#17365D",
    font: { bold: true, color: "#FFFFFF", size: 14 },
  };
  summary.getRange("A3:B8").values = [
    ["評価対象", "請求申請書10件、申請書チェック基準、ERP_EXPORT.csv 100行"],
    ["評価観点", "申請書とERP CSVの整合性、申請書チェック基準の充足"],
    ["評価区分", "不備なし / 不備あり / 判断できない"],
    ["混入データ", "S07=不備あり、S09=判断できない"],
    ["総括", "不備なし8件、不備あり1件、判断できない1件"],
    ["成果物", "申請書Markdown 10件、基準Markdown、ERP CSV、引用JSON、調書転記用CSV、Excel集約ブック"],
  ];
  summary.getRange("A3:B8").format.borders = { preset: "all", style: "thin", color: "#D9E2EC" };
  summary.getRange("A3:A8").format = { fill: "#D9EAF7", font: { bold: true } };
  summary.getRange("A1:B8").format.wrapText = true;
  summary.getRangeByIndexes(0, 0, 8, 1).format.columnWidthPx = 120;
  summary.getRangeByIndexes(0, 1, 8, 1).format.columnWidthPx = 650;
  summary.showGridLines = false;

  const transfer = workbook.worksheets.add("調書転記用");
  writeSheet(transfer, Object.keys(transferRows[0]), transferRows, {
    widths: [75, 120, 120, 210, 110, 110, 95, 450, 620, 560],
  });

  const detail = workbook.worksheets.add("観点別評価");
  writeSheet(detail, Object.keys(viewpointRows[0]), viewpointRows, {
    widths: [75, 120, 230, 110, 520],
  });

  const appsSheet = workbook.worksheets.add("申請書一覧");
  writeSheet(appsSheet, Object.keys(appListRows[0]), appListRows, {
    widths: [75, 120, 95, 120, 100, 230, 95, 95, 100, 100, 95, 95, 110],
  });

  const criteriaSheet = workbook.worksheets.add("チェック基準");
  writeSheet(criteriaSheet, ["基準ID", "観点", "チェック内容"], criteriaRows.map((r) => ({ 基準ID: r[0], 観点: r[1], チェック内容: r[2] })), {
    widths: [80, 130, 720],
  });

  const erpSheet = workbook.worksheets.add("ERP_EXPORT");
  const erpHeaders = Object.keys(erpRows[0]);
  writeSheet(erpSheet, erpHeaders, erpRows, {
    widths: erpHeaders.map((h) => h === "item_description" || h === "vendor_name" ? 210 : 115),
  });

  const jsonSheet = workbook.worksheets.add("引用JSON");
  jsonSheet.getRange("A1:B1").values = [["項目", "JSON"]];
  jsonSheet.getRange("A2:B2").values = [["全体参照JSON", JSON.stringify(referencesJson, null, 2)]];
  jsonSheet.getRange("A1:B2").format.borders = { preset: "all", style: "thin", color: "#D9E2EC" };
  jsonSheet.getRange("A1:B1").format = { fill: "#1F4E78", font: { bold: true, color: "#FFFFFF" } };
  jsonSheet.getRange("A1:B2").format.wrapText = true;
  jsonSheet.getRangeByIndexes(0, 0, 2, 1).format.columnWidthPx = 150;
  jsonSheet.getRangeByIndexes(0, 1, 2, 1).format.columnWidthPx = 900;
  jsonSheet.freezePanes.freezeRows(1);
  jsonSheet.showGridLines = false;

  return workbook;
};

const main = async () => {
  await fs.rm(outputDir, { recursive: true, force: true });
  await fs.mkdir(appDir, { recursive: true });
  await fs.mkdir(criteriaDir, { recursive: true });
  await fs.mkdir(previewDir, { recursive: true });

  await fs.writeFile(path.join(criteriaDir, "check_criteria.md"), criteriaMarkdown, "utf8");
  for (const app of applications) {
    await fs.writeFile(path.join(appDir, `${app.applicationNo}.md`), applicationMarkdown(app), "utf8");
  }

  const erpHeaders = Object.keys(erpRows[0]);
  await fs.writeFile(path.join(outputDir, "erp_export.csv"), toCsv(erpHeaders, erpRows), "utf8");
  await fs.writeFile(path.join(outputDir, "audit_results_for_workpaper.csv"), toCsv(Object.keys(transferRows[0]), transferRows), "utf8");
  await fs.writeFile(path.join(outputDir, "audit_evaluation_details.csv"), toCsv(Object.keys(viewpointRows[0]), viewpointRows), "utf8");
  await fs.writeFile(path.join(outputDir, "references.json"), JSON.stringify(referencesJson, null, 2), "utf8");

  const workbook = await buildWorkbook();
  const inspect = await workbook.inspect({
    kind: "table",
    range: "調書転記用!A1:J11",
    include: "values",
    tableMaxRows: 11,
    tableMaxCols: 10,
    maxChars: 6000,
  });
  console.log(inspect.ndjson);

  const errors = await workbook.inspect({
    kind: "match",
    searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
    options: { useRegex: true, maxResults: 100 },
    summary: "formula and error scan",
  });
  console.log(errors.ndjson);

  for (const sheetName of ["監査結果概要", "調書転記用", "観点別評価", "申請書一覧", "チェック基準", "ERP_EXPORT", "引用JSON"]) {
    const preview = await workbook.render({
      sheetName,
      autoCrop: "all",
      scale: 1,
      format: "png",
    });
    await fs.writeFile(path.join(previewDir, `${sheetName}.png`), new Uint8Array(await preview.arrayBuffer()));
  }

  const xlsx = await SpreadsheetFile.exportXlsx(workbook);
  await xlsx.save(path.join(outputDir, "audit_application_reconciliation_dataset.xlsx"));

  console.log(JSON.stringify({
    outputDir,
    xlsx: path.join(outputDir, "audit_application_reconciliation_dataset.xlsx"),
    erpRows: erpRows.length,
    applications: applications.length,
    transferRows: transferRows.length,
    detailRows: viewpointRows.length,
  }, null, 2));
};

await main();
