# Employee Expense Concur Sample Test Data

監査AIエージェントによる Employee Expense サンプルテスト用の合成テストデータです。実在の個人、会社、Concurデータではありません。

## Contents

- `population/concur_employee_expense_export.csv`: Concurエクスポートの母集団
- `population/selected_samples.csv`: テスト対象サンプル
- `evidence/reports/`: 各サンプルのConcur Report PDF/PNG
- `evidence/related_files/`: 領収書、旅程、参加者リスト、重複候補、走行距離サポートなど
- `policy/employee_expense_policy.md`: 経費精算全般を対象にした Employee Expense Reimbursement Policy
- `policy/employee_expense_policy_ja.md`: 上記規程の日本語版
- `policy/travel_expense_manual_japan_lodging_addendum.md`: 日本宿泊費アドオン
- `policy/travel_expense_manual_japan_lodging_addendum_ja.md`: 日本宿泊費アドオンの日本語版
- `policy/documents/`: Word形式の英語版・日本語版規程
- `policy/common_attributes.json`: 共通確認観点
- `policy/expense_type_rules.csv`: Expense Type別要件
- `workpapers/employee_expense_workpaper_template.xlsx`: AIエージェントが記入する調書テンプレート
- `workpapers/employee_expense_expected_results.csv`: 採点用の期待結果
- `workpapers/employee_expense_answer_key.xlsx`: 採点用Excel
- `workpapers/employee_expense_workpaper_filled_example.xlsx`: 今回のS-EXPサンプルとは別の架空サンプルを使った記入例

## Synthetic Control Design

サンプルは8件で、正常系3件と例外系5件を含みます。Concur export、Concur report、関連証憑、規程文書を横断しないと結論を出しづらい論点を混ぜています。

## Workpaper Usage

`employee_expense_workpaper_template.xlsx` の `Testing_Matrix` シートは、1行が1サンプルです。

- A:I: サンプルのメタデータ
- J:O: エビデンスから抽出したdocument type、date、vendor、amount、currency、remarks
- P:Q: Expense Typeに応じて参照したPolicy NameとRequirements
- R:W: ルール上必要な事前承認または例外承認の情報
- X:AE: ATTR-01からATTR-08までの共通Attribute評価
- AF:AG: ExceptionCodeとNotes

規程本文には調書作成手順を含めていません。AIエージェント向けの作業指示は `instructions/employee_expense_ai_agent_task.md`、採点用期待結果は `workpapers` 配下を参照してください。
