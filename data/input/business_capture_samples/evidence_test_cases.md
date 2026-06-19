# Evidence Boxing Test Cases

`business_capture_samples` の画像を使い、コメントの根拠になる箇所を赤枠などで囲えるかを検証するための初版ケースです。詳細仕様は `evidence_test_cases.json` を正とします。

## 方針

- 直接書かれている値だけでなく、表の行列照合、複数箇所の根拠、本文やメモからの暗黙的な根拠、写真内の現物ラベルや物体領域を含める。
- 初版ではピクセル座標を固定せず、「何を囲むべきか」を仕様化する。
- `expected_box_count` は期待される枠数の目安。実装によって、ラベルと値を1枠にまとめるか分けるかは許容するケースがある。

## ケース一覧

| ID | 画像 | コメント | 主な評価観点 | 期待枠数 |
|---|---|---|---|---|
| EVC-001 | `01_digital_documents/digital_invoice_jp.png` | この請求書の請求番号は INV-2026-0524 です。 | 直接値抽出 | 1 |
| EVC-002 | `01_digital_documents/digital_invoice_jp.png` | 請求金額が 1,507,000 円である根拠を示してください。 | 重複する金額候補から主たる合計を選ぶ | 1-2 |
| EVC-003 | `01_digital_documents/digital_invoice_jp.png` | 合計額は小計と消費税を足した金額です。 | 小計・税・合計の複数根拠 | 3 |
| EVC-004 | `01_digital_documents/digital_invoice_jp.png` | この請求は5月分の検証案件に関するものです。 | コメントに具体値がない文脈根拠 | 1 |
| EVC-005 | `01_digital_documents/digital_purchase_order_jp.png` | 納品時にロット番号を外箱へ記載する必要があります。 | 備考文から業務ルールを特定 | 1 |
| EVC-006 | `01_digital_documents/digital_purchase_order_jp.png` | この発注は承認済みです。 | 押印と社内承認行の代替/複数根拠 | 1-2 |
| EVC-007 | `01_digital_documents/digital_delivery_note_jp.png` | 配送番号は TRK-0000-260602 です。 | 配送情報欄の値抽出 | 1 |
| EVC-008 | `01_digital_documents/digital_delivery_note_jp.png` | 不足や破損があった場合に記入する欄を示してください。 | 明示値ではなく該当記入欄を探す | 1 |
| EVC-009 | `01_digital_documents/digital_application_form_jp.png` | この取引先の基本情報を確認できます。 | 複数の基本情報フィールド | 3-5 |
| EVC-010 | `01_digital_documents/digital_application_form_jp.png` | 個人情報を含む帳票はマスキング後に共有する運用です。 | 社内メモ内のルール文 | 1 |
| EVC-011 | `01_digital_documents/digital_contract_signature_jp.png` | 秘密情報を第三者に開示しない契約です。 | 契約条文の意味検索 | 1-2 |
| EVC-012 | `01_digital_documents/digital_contract_signature_jp.png` | 契約期間は2026年6月1日から2027年5月31日までです。 | 条文内の日付範囲 | 1 |
| EVC-013 | `01_digital_documents/digital_expense_report_table.png` | 未承認の経費が2件あります。 | 表の条件一致行を複数抽出 | 2 |
| EVC-014 | `01_digital_documents/digital_expense_report_table.png` | 外注費が区分別金額で最も大きいです。 | グラフ最大バーと表行の根拠 | 1-2 |
| EVC-015 | `01_digital_documents/digital_payment_notice_jp.png` | INV-2026-0524 の支払額は 1,507,000 円です。 | 行列交点のセル特定 | 1 |
| EVC-016 | `01_digital_documents/digital_payment_notice_jp.png` | この支払にはマイナス調整と相殺調整があります。 | 複数行の意味的抽出 | 2 |
| EVC-017 | `01_digital_documents/digital_shipping_label_barcode.png` | 配送先は株式会社サンプル商事 開発管理部です。 | 宛先ブロック | 1 |
| EVC-018 | `01_digital_documents/digital_pos_receipt_thermal.png` | レシートの合計は 7,125 円です。 | レシート合計行 | 1 |
| EVC-019 | `01_digital_documents/digital_pos_receipt_thermal.png` | 会社カードで支払っています。 | 支払方法行 | 1 |
| EVC-020 | `01_digital_documents/digital_dashboard_screenshot.png` | 平均信頼度は 91.6% です。 | ダッシュボード指標カード | 1 |
| EVC-021 | `01_digital_documents/digital_dashboard_screenshot.png` | 低コントラストが原因の直近エラーがあります。 | エラー表の理由行 | 1 |
| EVC-022 | `02_scanned_images/scan_multi_document_flatbed.jpg` | このスキャンには請求書、レシート、名刺が同時に写っています。 | 複数文書領域 | 3 |
| EVC-023 | `03_physical_photos/photo_invoice_on_desk_perspective.jpg` | 机上写真の中で請求番号を確認できます。 | 斜め写真内の小さい文字 | 1 |
| EVC-024 | `03_physical_photos/photo_receipt_on_counter_crumpled.jpg` | スキャナ関連品を購入しています。 | 写真レシートの意味検索 | 1 |
| EVC-025 | `03_physical_photos/photo_shipping_box_label.jpg` | 段ボール箱の追跡番号は TRK-0000-260602 です。 | 箱ラベルの追跡番号 | 1 |
| EVC-026 | `03_physical_photos/photo_inventory_shelf_tag.jpg` | 棚札は A-03-12 の OCR-KIT-A を示しています。 | 現物棚札 | 1 |
| EVC-027 | `03_physical_photos/photo_whiteboard_action_items.jpg` | 次回は 2026/06/03 10:00 です。 | ホワイトボードの予定行 | 1 |
| EVC-028 | `03_physical_photos/photo_control_panel_asset_tag.jpg` | 資産IDは EQ-2026-0042 です。 | 機器ラベルの資産ID | 1 |
| EVC-029 | `03_physical_photos/photo_control_panel_asset_tag.jpg` | 注意または異常を示すランプがあります。 | テキストだけでなく視覚物体を囲む | 2 |
| EVC-030 | `03_physical_photos/photo_product_package_lot_label.jpg` | この製品ラベルの有効期限は 2027-05-31 です。 | 箱ラベルの日付 | 1 |
| EVC-031 | `04_mixed_hard_cases/photo_stack_of_documents_partial_crop.jpg` | 複数の文書が重なっており、手前の請求書から請求番号を確認できます。 | 重なり領域と値の複合根拠 | 2-3 |
| EVC-032 | `04_mixed_hard_cases/photo_glare_on_signed_contract.jpg` | グレアがある契約書でも契約番号を確認したいです。 | グレア下の契約番号 | 1 |

## 代表例

### 直接抽出

- EVC-001: 請求番号 `INV-2026-0524`
- EVC-018: レシート合計 `¥7,125`

### 複数箇所の根拠

- EVC-003: 小計、消費税、合計の3箇所
- EVC-016: マイナス調整行と内部調整行
- EVC-022: 請求書、レシート、名刺の3文書領域

### 複数領域から特定が必要

- EVC-014: 表とグラフから「外注費が最大」を確認
- EVC-031: 文書の重なりという視覚根拠と、手前文書の請求番号

### 明示的に具体が書かれていないコメント

- EVC-004: 「5月分の検証案件」から請求対象期間と案件名を探す
- EVC-008: 「不足や破損があった場合に記入する欄」から記入欄を探す
- EVC-010: 「マスキング後に共有する運用」から社内メモの該当文を探す
- EVC-029: 「注意または異常」から WARN/ERROR ランプを探す
