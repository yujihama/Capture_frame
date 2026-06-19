# Capture Frame

画像、PDF、CSV/TSVに対する自由記述の確認指示を受け取り、証跡箇所を赤枠で示したExcelキャプチャを作成する検証ツールです。

## セットアップ

```powershell
pip install -r requirements.txt
```

`.env.local` または `.env` に `OPENAI_API_KEY` を設定してください。

```text
OPENAI_API_KEY=sk-...
```

## UI

```powershell
python -m src.ui_server --host 127.0.0.1 --port 8018
```

ブラウザで `http://127.0.0.1:8018/` を開きます。

UIの主な既定値は次の通りです。

- モデル: `gpt-5.4`
- 画像 detail: `high`
- LLM Router: 無効。TaskRouterはローカルのヒューリスティックのみで入力種別と処理方針を決めます。
- Pass 1.5 draft-box QA: 無効。必要な場合だけONにします。
- 比較モード: `Crop zoom` のみ実行
- 表構造ガイド: 有効
- 罫線・交点ヒントの間引き: 無効

各実行結果は `data/output/ui_runs/<timestamp>_<file>_<id>/` に保存されます。`request.json`、`task_route.json`、LLM入出力の中間画像、結果JSON、LLMトレース、Excel出力を後から確認できます。

ファイルアップロードは複数選択に対応しています。PDF、画像、CSV/TSVを同じ実行に混在させることもできます。
複数入力でソースごとに確認指示が異なる場合は、UIの「ソース別指示JSON（任意）」にJSONを入力します。未指定のソースには共通の「指示」を使います。
「ソース別指示JSON（任意）」はCLIの `--instruction-map` と同じ形式です。PDFとCSVを同時にアップロードした場合も、同じ実行結果フォルダに1つの統合Excelを出力します。

## 対応入力

- PDF: 全ページをPNGにレンダリングし、ページごとにVisionで座標抽出します。
- 画像: PNG/JPEG/WebP/BMP/TIFFをVisionで座標抽出します。
- CSV/TSV: CSV専用パイプラインで、ユーザー指示を操作タイプに整理し、表のキャプチャと赤枠をExcelに出力します。
- Office文書: 事前にPDFまたは画像へ変換すれば同じパイプラインで処理できます。

複数入力時は次の単位に展開して処理します。

- PDF: 全ページをPNGへレンダリングし、ページごとにVision処理
- 画像: 画像ごとにVision処理
- CSV/TSV: ファイルごとにCSVキャプチャ処理

最終的には1つの `evidence_capture.xlsx` に統合します。
PDF/画像はキャプチャ画像をB列へ貼り付け、CSV/TSVはExcelシート上の表として展開します。どちらの場合も、赤枠と説明はExcelのDrawingMLオブジェクトとして配置します。

ソース別指示JSONのキーは次の形式に対応します。

- 画像/CSV: `evidence.png`、`sales.csv` のようなファイル名
- PDFページ: `document.pdf#page=2`、`document.pdf#p002`、`document__p002.png` のようなページキー
- 共通フォールバック: `*`、`default`、`__default__`

値は文字列または文字列配列です。CSVでは配列を指定すると、従来ツールと同じく同一CSVに対して複数の指示を順に処理します。

## Vision座標抽出

PDF/画像では、LLMに次の画像を渡します。

- 前処理済みの参照画像
- 動的目盛つきの固定グリッド画像
- 表構造ガイド画像。固定グリッドにローカル検出した罫線を延長して重ねた補助画像です。

比較モードが有効な場合は、次の流れで実行します。

1. Pass 1: 対象を確実に含む広めの仮枠を返させる
2. Pass 1.5: 任意。ONの場合だけ、仮枠付きのグリッド/ガイド画像と仮枠周辺クロップで、仮枠が指示と整合するか確認する
3. Full overlay: 選択した場合だけ、仮枠付きの全体ガイド画像で最終枠を返させる
4. Crop zoom: 仮枠周辺を絶対座標のまま拡大した画像で最終枠を返させる。現在の既定モードです。

比較モードでは採用ロジックはありません。各モードの結果を個別に保存し、UIとExcelで比較できるようにします。

## Excel出力

UIの `Capture Excel` からxlsxを取得できます。

- PDF/画像シートでは、B列に元画像キャプチャを貼り付けます。
- CSV/TSVシートでは、Rawデータと操作タイプ別の確認シートをExcel上の表として出力します。
- CSV操作タイプは、直接参照、フィルター抽出、集計、照合対象、例外・差異確認、グルーピング、ランキング、導出確認に分類します。
- 計算対象範囲と計算結果は、合計・平均・件数などの計算が必要な場合だけ出力します。フィルター抽出や照合対象の表示では、条件、抽出結果、確認対象列・セルを中心に赤枠を付けます。
- A列に説明テキストボックスを配置します。
- 赤枠は画像へ焼き込まず、ExcelのDrawingML矩形オブジェクトとして配置します。
- 比較モードでは `Pass 1.5 Draft`、`Full overlay`、`Crop zoom` などを別シートで出力します。
- CSVの場合も、画像キャプチャ側と見た目を合わせてテキストボックスと赤枠オブジェクトを使います。

## 監査調書モード

上流エージェントが作成した評価結果を、キャプチャ集ではなく監査調書として出力できます。

入力は次の3つです。

- 結果概要: 自由記述
- 根拠詳細: 自由記述
- 参照ファイルごとの参照箇所JSON

調書モードでは、結果概要と根拠詳細をLLMがまず内部用の `story_plan.json` に整理し、その後、ユーザー向けの固定レイアウト `workpaper_view_plan.json` に変換します。さらに `workpaper_view_plan_review.json` で別のLLMレビューを行い、評価対象と評価観点の粒度、発見事項、判断不能事項、根拠IDの対応が入力に忠実かを確認します。調書作成は評価の再実施ではなく、上流評価結果と根拠の表現整理に限定します。入力に明示されていない発見事項、追加評価、影響、推奨対応、リスク、未実施手続は追加しません。Excelの `監査調書` シートは次の4セクションで固定し、各欄をLLMが入力内容に合わせて埋めます。

- 評価結果
- 発見事項
- 観点ごと・評価対象ごとの評価結果
- 備考

PDF/画像/CSVの赤枠付き証跡シートは既存キャプチャ基盤で作成し、`監査調書` の根拠IDから証跡シートの該当行へ直接たどれるようにします。赤枠シートのA列コメントはテキストボックスとして配置し、リンク先はそのテキストボックス位置に対応するA列セルです。

`発見事項` は、入力内で発見事項・例外・不備・不一致・問題として評価された内容だけを表示します。判断不能、判読不能、根拠不足、スコープ制限、未実施事項は、入力が発見事項として明示していない限り、発見事項ではなく備考・制約として扱います。

参照JSONは `references` 配列、または従来のソース別指示JSON形式を受け付けます。

```json
{
  "references": [
    {
      "evidence_id": "E-001",
      "file": "audit_summary.pdf",
      "page": 1,
      "description": "KPI表の6月Administration行",
      "capture_instruction": "6月Administrationの達成率と承認ステータスを示す"
    },
    {
      "evidence_id": "E-002",
      "file": "sales_evidence.csv",
      "description": "SalesかつApprovedのRevenue合計",
      "capture_instruction": "Department = Sales and Status = Approvedで抽出し、Revenue合計の根拠を示す"
    }
  ]
}
```

CLI例:

```powershell
python -m src.audit_workpaper `
  --source data/input/mixed_pdf_csv_evidence/audit_summary.pdf `
  --source data/input/mixed_pdf_csv_evidence/sales_evidence.csv `
  --result-summary "6月のAdministration KPIは達成率103.2%、ステータスApprovedであることを確認した。" `
  --evidence-detail "KPI表の該当行と、CSVのSales/Approved行を根拠として確認した。" `
  --reference-json data/input/mixed_pdf_csv_evidence/instruction_map.json `
  --output-dir data/output/audit_workpaper/manual_mixed `
  --model gpt-5.4 `
  --capture-max-workers 1
```

主な出力:

- `audit_workpaper.xlsx`: 調書本文、根拠一覧、原文入力、証跡キャプチャシートを含むExcel
- `workpaper_view_plan.json`: Excel調書に描画する評価結果、発見事項、マトリクス、備考の構成
- `workpaper_view_plan_review.json`: `workpaper_view_plan.json` に対するLLMレビューと、必要時の修正版構成
- `story_plan.json`: LLMが設計した内部用ストーリー構造
- `manifest.json`: 入力、警告、キャプチャ実行結果の一覧
- `timings.json`: story plan、view plan、レビュー、キャプチャ、Excel生成などの工程別処理時間

`--capture-max-workers` / `AUDIT_WORKPAPER_CAPTURE_MAX_WORKERS` で、PDF/画像由来のキャプチャアイテム処理の最大並列数を指定できます。既定値は `1` です。`timings.json` には `process_capture_items.capture_max_workers` と各 `capture_item_###` の処理時間が出力されます。

## CLI

Vision座標抽出だけをCLIで検証できます。

```powershell
python -m src.vision_target_probe `
  --source data/input/business_capture_samples/01_digital_documents/digital_invoice_jp.png `
  --instruction "合計金額の根拠となる箇所を確認した" `
  --output-dir data/output/vision_target_probe/manual_invoice `
  --locator-model gpt-5.4 `
  --image-detail high `
  --use-table-structure-overlay
```

CLIでも `excel_capture/evidence_capture.xlsx` が出力されます。
また、UIと同じ形式で `llm_trace.json` が出力され、manifestにも `llm_trace` サマリが入ります。
CLIの比較モードは既定ONで、指定がなければ `crop_zoom` のみ実行します。

複数入力は `--source` を複数回指定します。ディレクトリを指定した場合は、直下のPDF/画像/CSV/TSVをファイル名順に処理します。

```powershell
python -m src.vision_target_probe `
  --source path/to/document.pdf `
  --source path/to/evidence.png `
  --source path/to/table.csv `
  --instruction "確認したい内容" `
  --output-dir data/output/vision_target_probe/manual_batch
```

ソースごとに指示を変える場合:

```powershell
python -m src.vision_target_probe `
  --source path/to/document.pdf `
  --source path/to/table.csv `
  --instruction "未指定ソース向けの共通指示" `
  --instruction-map '{"document.pdf#page=2":"6月の達成％を確認した","table.csv":["部署が営業でステータスを承認済でフィルターして、売上の合計金額を確認する"]}' `
  --output-dir data/output/vision_target_probe/manual_batch
```

JSONをファイルに保存して、そのパスを `--instruction-map` に渡すこともできます。旧オプション名 `--instructions-json` も互換のため残しています。

PDFとCSVを混在させる例:

```powershell
python -m src.vision_target_probe `
  --source data/input/mixed_pdf_csv_evidence/audit_summary.pdf `
  --source data/input/mixed_pdf_csv_evidence/sales_evidence.csv `
  --instruction "未指定ソース向けの共通指示" `
  --instruction-map data/input/mixed_pdf_csv_evidence/instruction_map.json `
  --output-dir data/output/mixed_pdf_csv_capture_validation `
  --locator-model gpt-5.4 `
  --image-detail high `
  --use-table-structure-overlay
```

この場合、PDFページ由来のVisionキャプチャシートとCSV由来のRaw/操作タイプ別確認シートが、同じ `excel_capture/evidence_capture.xlsx` に作成されます。

ディレクトリ入力:

```powershell
python -m src.vision_target_probe `
  --source-dir path/to/evidence_folder `
  --instruction "確認したい内容"
```

統合Excelは `excel_capture/evidence_capture.xlsx` に出力されます。

Pass 1.5を有効化する場合だけ、次を追加します。

```powershell
--use-draft-box-review
```

比較モード自体を無効化して単発抽出にする場合は、次を追加します。

```powershell
--no-refinement-comparison
```

## 主要ファイル

- `src/ui_server.py`: 検証UI、実行履歴保存、結果表示
- `src/vision_target_probe.py`: Vision座標抽出、グリッド/ガイド画像、Pass 1.5、比較モード
- `src/task_router.py`: ローカルTaskRouter。入力種別、レイヤー、処理方針を決定
- `src/task_executors.py`: CSV/TSV向けキャプチャExcel生成
- `src/capture_poc.py`: PDFレンダリング、画像注釈、Excel貼り付け、赤枠/テキストボックスのオブジェクト化
- `src/llm_trace.py`: LLM呼び出し回数、処理時間、トークン使用量の記録

## フォルダ運用

- `data/input/`: 検証用入力データ
- `data/output/`: 実行結果。`.gitignore` 対象で、必要に応じて削除できます。
- `data/output/ui_runs/`: UI実行履歴。解析に使うため通常は残します。
- `data/output/vision_target_probe/`: CLI実行履歴
