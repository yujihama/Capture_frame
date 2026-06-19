# Public Stats Complex Table Evidence Test Cases

World Bank Indicators API / World Development Indicators から取得した公開統計データを、複雑な表形式のPDFに整形したテストケースです。

- PDF: `05_public_stats_tables/wb_public_stats_complex_tables.pdf`
- 元データ: `05_public_stats_tables/source_data/world_bank_wdi_raw.json`
- CSV: `05_public_stats_tables/world_bank_wdi_selected_2019_2025.csv`

| ID | Page | コメント | 評価観点 | 期待枠数 |
|---|---:|---|---|---|
| WB-TBL-001 | 1 | 2023年のGDPが最も大きい国は United States です。 | ranked_table_lookup | 1-2 |
| WB-TBL-002 | 2 | Japan の2020年と2021年のGDPを比較する根拠を示してください。 | adjacent_year_cells | 2-2 |
| WB-TBL-003 | 1 | 2023年の失業率が最も高い国は Brazil です。 | ranked_table_lookup | 1-2 |
| WB-TBL-004 | 3 | 一人当たりGDPが50,000 US$以上の国をすべて示してください。 | threshold_multi_row | 2-2 |
| WB-TBL-005 | 1 | India は人口規模が大きい一方で一人当たりGDPが低いことが分かります。 | multi_column_same_row_evidence | 1-2 |
| WB-TBL-006 | 3 | 2025年に未取得データがある国と指標を確認できます。 | availability_heatmap | 1-32 |
| WB-TBL-007 | 2 | 2022年にインフレ率が5%を超えた国を示してください。 | threshold_multi_cell | 6-6 |
| WB-TBL-008 | 1 | GDPの値はUS$bn単位で表示されています。 | header_and_footnote_evidence | 1-2 |
| WB-TBL-009 | 3 | このPDFのデータ出典はWorld Bank WDIです。 | source_attribution | 1-2 |
| WB-TBL-010 | 3 | 2023年のGDP per capitaランキングの1位と2位を示してください。 | top_n_rows | 2-2 |

## Source

- API docs: https://datahelpdesk.worldbank.org/knowledgebase/articles/898581-api-basic-call-structures
- Dataset terms: https://www.worldbank.org/en/about/legal/terms-of-use-for-datasets
