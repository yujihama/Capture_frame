# Public Stats Complex Tables

World Bank Indicators API / World Development Indicators から取得した公開統計データを、複雑な表形式のPDFとページ画像に変換したテストデータです。

## Outputs

- `wb_public_stats_complex_tables.pdf`: 3ページの複雑表PDF
- `pages/`: PDF各ページと同じ内容のPNG
- `source_data/world_bank_wdi_raw.json`: APIレスポンスのキャッシュ
- `world_bank_wdi_selected_2019_2025.csv`: 正規化CSV
- `public_stats_table_test_cases.json`: 根拠囲みテストケース
- `public_stats_table_test_cases.md`: 確認用一覧

## Source

- API docs: https://datahelpdesk.worldbank.org/knowledgebase/articles/898581-api-basic-call-structures
- Dataset terms: https://www.worldbank.org/en/about/legal/terms-of-use-for-datasets

再生成:

```powershell
python scripts/generate_public_stats_table_samples.py
```
