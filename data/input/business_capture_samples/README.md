# Business Capture Sample Images

AI画像解析/OCRのテスト用に生成した架空データセットです。実在の会社・個人・取引情報は使っていません。

## 構成

- `01_digital_documents/`: PDFや画面キャプチャ由来に近いクリーンな文書画像
- `02_scanned_images/`: 傾き、ノイズ、低コントラスト、FAX風劣化、影を含むスキャン画像
- `03_physical_photos/`: 机上文書、箱ラベル、棚札、ホワイトボード、資産タグなどの現物撮影風画像
- `04_mixed_hard_cases/`: 重なり、一部欠落、グレアなど解析が難しい画像
- `05_public_stats_tables/`: World Bank WDIの公開統計データをPDF化した複雑表テストデータ
- `manifest.json`: 各画像の分類、想定抽出項目、難易度タグ
- `contact_sheet.jpg`: 全画像のサムネイル一覧

再生成する場合:

```powershell
python scripts/generate_business_capture_samples.py
python scripts/generate_public_stats_table_samples.py
```
