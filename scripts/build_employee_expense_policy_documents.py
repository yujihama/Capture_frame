from __future__ import annotations

import re
import shutil
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
DATASET = ROOT / "data" / "input" / "employee_expense_concur_sample"
POLICY_DIR = DATASET / "policy"
DOC_DIR = POLICY_DIR / "documents"


PRESET = {
    "name": "compact_reference_guide",
    "page": {
        "size": "Letter",
        "margins_in": 1.0,
        "header_footer_in": 0.492,
        "content_width_dxa": 9360,
        "table_indent_dxa": 120,
    },
    "typography": {
        "base_font": "Calibri",
        "ja_font": "Meiryo",
        "body_size_pt": 11,
        "body_after_pt": 6,
        "body_line_spacing": 1.25,
    },
    "headings": {
        "title": {"size_pt": 20, "color": "0B2545", "before_pt": 0, "after_pt": 10},
        "h1": {"size_pt": 16, "color": "2E74B5", "before_pt": 18, "after_pt": 10},
        "h2": {"size_pt": 13, "color": "2E74B5", "before_pt": 14, "after_pt": 7},
        "h3": {"size_pt": 12, "color": "1F4D78", "before_pt": 10, "after_pt": 5},
    },
    "lists": {
        "left_indent_in": 0.375,
        "first_line_indent_in": -0.188,
        "after_pt": 4,
        "line_spacing": 1.25,
    },
    "tables": {
        "width_dxa": 9360,
        "indent_dxa": 120,
        "header_fill": "E8EEF5",
        "border_color": "9AA8B7",
        "cell_margins_dxa": {"top": 80, "bottom": 80, "start": 120, "end": 120},
    },
}


EMPLOYEE_EXPENSE_POLICY_JA_MD = """# 従業員旅費・経費規程

文書ID: FIN-T&E-2026-04
文書オーナー: Finance Operations / Global Business Services
適用開始日: 2026-04-01
適用対象: 経費精算権限を持つ従業員、請負者、および経費レポートを承認する管理者
記録システム: Concur Expense

本合成規程は、実務で使用される会社規程に近い粒度で作成されている。現在のテストサンプルに直接関連する要件だけでなく、周辺的なルール、例外、承認フロー、および今回のサンプルでは使用しないExpense Typeも含めている。

## 1. 目的および適用範囲

本規程の目的は、会社が精算を認める業務上の支出、必要証憑、承認権限、会計分類、監査レビュー基準を定めることである。従業員は会社資金を慎重に使用し、第三者のレビュアーが経費の業務目的と根拠を理解できるだけの情報を提出しなければならない。

本規程は、Concurに提出される経費、コーポレートカード利用、立替精算、出張前払、マイレージ請求、カンファレンス参加費、顧客接待、食事、宿泊、地上交通、従業員が購入する業務用機器に適用される。現地法、税務要件、労働協約、国別アドオンがより厳しい場合がある。国別アドオンが本グローバル規程と矛盾する場合、Finance Policyが書面で例外を承認しない限り、より厳しい要件を適用する。

## 2. 定義

- 承認済レポート: Concurの最終ワークフローがApprovedであり、未解決の監査保留がないレポート。
- 支払済レポート: 支払ステータスがPaidまたはScheduled for paymentであるレポート。
- 明細付き領収書: ベンダー、日付、明細、税金、サービス料、合計金額を示す領収書または請求書。
- 例外承認: 精算前に必要な承認者レベルから取得された、規程例外に対する文書化された承認。
- 業務目的: 顧客、プロジェクト、イベント、会議、サイト訪問、研修、または業務上の必要性を平易に説明するもの。
- 重複候補: 従業員、ベンダー、日付、金額、領収書番号、旅程、経路、業務目的が同一または非常に類似する経費。

## 3. 経費レポートのライフサイクル

従業員は、現地アドオンがより短い期限を定める場合を除き、取引日から30暦日以内に経費レポートを提出しなければならない。レポートは提出後、精算前に権限を持つ管理者によって承認される必要がある。従業員は自己承認を行ってはならず、便宜上の理由だけで同僚に承認を回付してはならない。また、承認閾値を回避するために経費を分割してはならない。

経費は、レポートステータスがApprovedであり、支払ステータスがPaidまたはScheduled for paymentである場合にのみ精算できる。Pending Approval、Sent Back to Employee、Audit Hold、Processor Review、Not Submittedのレポートは、監査完了結論の対象として適格ではない。

## 4. 一般的な証憑基準

すべての経費は、ConcurエクスポートからConcurレポートおよび補助証憑まで追跡できなければならない。Report ID、Entry ID、従業員、Expense Type、取引日、ベンダー、通貨、精算金額は、差異がレポートコメントで説明されFinance Operationsに承認されている場合を除き、利用可能な証憑間で一致していなければならない。

最低限必要な証憑項目は、ベンダー、取引日、金額、通貨、業務目的、レポートステータス、支払ステータス、承認履歴、コストセンター、法的事業体、必要に応じたプロジェクトまたは配賦である。規程が明細証憑を要求する場合、カード明細のみでは許容される明細付き領収書とはならない。

## 5. 共通監査属性

以下の共通監査属性は、Finance OperationsおよびInternal Auditが抽出サンプルの経費レポートを評価するために使用する。Expense Typeによっては対象外となる属性がある。対象外とできるのは、当該Expense Typeおよび事実関係において関連する統制が規程上要求されず、かつ例外条件も存在しない場合に限る。

### ATTR-01 - Concurエクスポートへのトレース

- 要件: 調書に記載されたReport ID、Entry ID、従業員、Expense Type、取引日、ベンダー、金額が、ConcurエクスポートおよびConcurレポートと一致すること。
- 証憑ソース: Concurエクスポート、Concurレポート。
- OK基準: 要件がConcurエクスポート、Concurレポート、関連証憑により裏付けられる場合はOK。証憑と矛盾する、または必要証憑が欠落する場合はNG。Expense Typeまたは事実関係上、当該統制が不要な場合のみN/A。

### ATTR-02 - レポートステータスおよび支払ステータス

- 要件: 監査結論前に、経費レポートステータスがApprovedであり、支払ステータスがPaidまたはScheduled for paymentであること。
- 証憑ソース: Concurエクスポート、Concurレポート承認セクション。
- OK基準: ステータスが要件を満たす場合はOK。未承認、未支払、保留、差戻し等である場合はNG。精算完了テストの対象外であることが明確な場合のみN/A。

### ATTR-03 - 業務目的

- 要件: 業務目的が、業務活動、顧客・プロジェクト、イベントを特定できる程度に具体的であること。
- 証憑ソース: Concurレポート、必要に応じてイベント証憑。
- OK基準: 顧客名、プロジェクト名、研修名、訪問目的等が確認できる場合はOK。記載が「business meal」「travel」など一般的で、業務目的が判断できない場合はNG。

### ATTR-04 - 領収書および金額証憑

- 要件: 必要な領収書または補助ファイルが存在し、ベンダー、取引日、精算金額を裏付けること。
- 証憑ソース: Concurレポート添付、領収書または請求書。
- OK基準: 必要な明細付き証憑があり、金額・日付・ベンダーが一致する場合はOK。領収書欠落、カード明細のみ、日付または金額の不一致はNG。

### ATTR-05 - 管理者承認

- 要件: レポートが提出後、精算前に権限を持つ管理者によって承認されており、自己承認ではないこと。
- 証憑ソース: Concurレポート承認履歴。
- OK基準: 承認者、承認日、承認順序が確認でき、従業員本人ではない場合はOK。自己承認、承認日不明、精算後承認、権限外承認はNG。

### ATTR-06 - 規程例外承認

- 要件: 規程例外がある場合、必要な承認者レベルからの文書化された例外承認で裏付けられていること。
- 証憑ソース: Concurレポート例外フラグ、例外承認ファイル。
- OK基準: 閾値超過や禁止項目に対する必要承認が確認できる場合はOK。例外が必要だが承認がない場合はNG。例外条件がない場合はN/A。

### ATTR-07 - 重複経費チェック

- 要件: 同一従業員について、同一または非常に類似するベンダー、日付、金額、領収書番号の重複経費が存在しないこと。
- 証憑ソース: Concurエクスポート母集団、重複候補証憑。
- OK基準: 母集団レビューで重複候補がない、または別取引であることが証憑で説明できる場合はOK。重複請求と判断される場合はNG。

### ATTR-08 - 会計分類

- 要件: コストセンター、法的事業体、プロジェクトコード、配賦が、従業員および業務目的に照らして合理的であること。
- 証憑ソース: Concurエクスポート、Concurレポート配賦セクション。
- OK基準: 部門、プロジェクト、顧客、活動目的に整合するコードである場合はOK。明らかに不整合または必要な配賦情報が欠落する場合はNG。

## 6. 承認権限および例外マトリクス

| 状況 | 必要承認 | タイミング | 必要証憑 |
| --- | --- | --- | --- |
| エコノミー以外の航空券 | Vice President以上 | 可能な限り発券前、遅くとも精算前 | 承認メモまたはConcur承認コメント |
| 国内宿泊上限超過 | Director以上およびFinance Operationsレビュー | 精算前 | 例外承認および明細付きホテルフォリオ |
| 海外宿泊上限超過 | Regional Finance Director | 精算前 | 例外承認および明細付きホテルフォリオ |
| ルート証憑を超えるマイレージ | 直属管理者およびFinance Operations | 精算前 | ルートマップ、説明、承認 |
| USD 500超のIT機器 | 購入前のProcurement承認 | 購入前 | Procurement承認、領収書、資産・貸与メモ |
| USD 500超の研修・カンファレンス | 登録前の直属管理者承認 | 登録前 | 事前承認メモ、登録確認、アジェンダ |
| USD 1,000超の顧客接待 | Sales VPおよびComplianceレビュー | 精算前 | 参加者リスト、明細付き領収書、Compliance承認 |
| 贈答、寄付、政治イベント | Compliance | コミットメント前 | Compliance承認およびイベント詳細 |

Concurに例外フラグがないことは、事実上の閾値超過がある場合の承認取得義務を免除しない。一方、実際の閾値超過がないにもかかわらず例外フラグがある場合は、レポートコメントで説明されるべきである。

## 7. Expense Type別要件

以下はExpense Type別の詳細精算ルールである。レビュアーは、選択されたExpense Typeに対応するPolicy NameおよびRequirementsを抽出し、その内容を調書の共通属性評価の基準として使用する。

### 7.1 Airfare

Policy reference AIR-01: ビジネスまたはファーストクラスはVP承認が添付されている場合を除き認められず、エコノミーまたはコーチクラスが必要である。プレミアムエコノミーは、飛行時間が6時間を超え、コーチ料金に対する増加が25%以下で、管理者承認が文書化されている場合のみ精算可能である。

Policy reference AIR-02: 旅程証憑には、旅行者名、出発地、目的地、旅行日、チケット番号、航空会社、搭乗クラス、合計運賃が表示されていなければならない。チケット番号のない予約確認だけでは、領収書またはe-ticketと組み合わせない限り、完了済精算テストには不十分である。

航空券変更手数料は、変更に業務上の理由が文書化されている場合のみ精算可能である。座席指定料、手荷物料、優先搭乗料は、業務出張として合理的であり領収書で裏付けられる場合のみ精算可能である。

### 7.2 Hotel/Lodging

Policy reference HOT-01: 税金を除く1泊あたりの客室料金は、例外承認が添付されていない限り、適用される上限を超えてはならない。米国およびカナダの国内宿泊上限は、税金および必須手数料を除き1泊USD 250である。国別アドオンの対象外となるその他の国では、海外宿泊上限は税金および必須手数料を除き1泊USD 300である。

Policy reference HOT-02: ホテルフォリオは、客室料金、税金、手数料、客室外料金を明細化しなければならない。フォリオには宿泊者名、ホテル名、宿泊日、合計金額を表示する必要がある。クレジットカード控えのみでは十分な証憑ではない。

| 地域区分 | 税抜標準上限 | 備考 |
| --- | ---: | --- |
| 米国およびカナダ | USD 250 | 都市別アドオンが発行されていない限り、Boston、Seattle、Denver、Phoenix、San Jose、Chicagoその他の一般業務出張地に適用。 |
| 英国および西欧 | USD 300 | 現地通貨換算は取引日のConcur為替レートを使用。 |
| 高コストイベント都市の特例 | USD 375 | Financeが発行したイベント都市通知がレポートに添付されている場合のみ。 |
| カンファレンスホテルパッケージ | 実際の合理的費用 | カンファレンス指定ホテルまたは登録バンドル割引後に実質的に低廉な場合のみ。 |

ミニバー、映画、スパ、5泊未満の出張におけるランドリー、家族同伴者料金などの客室外料金は、業務上の正当化と承認が添付されていない限り精算不可である。

### 7.3 Meal - Individual

Policy reference MEAL-01: 個人食事代は、国別アドオンがより厳しい場合または承認済例外がある場合を除き、1人1日あたりUSD 60を超えてはならない。チップは食事上限に含まれる。

Policy reference MEAL-02: USD 75を超える個人食事には領収書が必要である。金額上は領収書が不要な場合でも、Concurレポート詳細にはベンダー、日付、金額、業務目的を記載しなければならない。

個人食事におけるアルコールは、承認済の顧客接待イベントに含まれる場合を除き精算不可である。ルームサービス配送料は日次食事上限に含まれる。

### 7.4 Client Entertainment

Policy reference ENT-01: 参加者リストには、参加者名、会社、役割、業務上の関係を含めなければならない。「customer team」「client group」などの一般的な記載は、別途招待状や会議記録により各参加者が特定される場合を除き不十分である。

Policy reference ENT-02: 顧客接待は金額にかかわらず明細付き領収書が必要である。業務目的は、顧客または見込み顧客、案件、プロジェクト、更新、導入、または具体的な関係構築目的を特定しなければならない。

政府関係者、医療従事者、慈善団体、公的部門職員を含む接待は、精算前にComplianceレビューが必要である。成人向け施設、賭博施設、政治資金イベントでの接待は認められない。

### 7.5 Taxi/Rideshare

Policy reference TAXI-01: USD 25以上の乗車については、領収書に日付、ベンダー、金額、出発地、目的地、業務目的を含めなければならない。空港移動、顧客サイト移動、深夜安全確保のための移動は、出張または業務上の必要性に関連する場合に精算可能である。

Policy reference TAXI-02: チップは、文書化された理由が承認されていない限り、運賃の20%を超えてはならない。キャンセル料は、業務スケジュール変更またはベンダーエラーに起因する場合のみ精算可能である。

従業員が失敗した領収書アップロードを再試行する場合、重複した乗車請求が発生しやすい。レビュアーは、従業員、ベンダー、日付、金額、ルート、領収書IDを母集団内で比較する必要がある。

### 7.6 Personal Car Mileage

Policy reference MIL-01: 精算金額は、承認済マイル数に現在のマイレージレートを乗じて算定する。本テスト期間の標準マイレージレートは1マイルあたりUSD 0.67である。

Policy reference MIL-02: 請求マイル数は、ルートマップ、走行ログ、顧客訪問記録で裏付けられなければならない。文書化された承認がない限り、請求マイル数は証憑で裏付けられるルート距離を超えてはならない。自宅から通常勤務先までの通勤は精算不可である。

駐車料金および通行料は、領収書が添付され、精算可能な業務出張に関連する場合に別途精算できる。個人車マイレージ請求では、マイレージレートに燃料および車両費用が含まれているため、燃料費は精算不可である。

### 7.7 Office Supplies/IT Equipment

Policy reference IT-01: USD 500を超えるIT機器は、購入前にProcurement承認が必要である。対象には、モニター、ノートPC、タブレット、ドッキングステーション、ネットワーク機器、電話機、その他在庫またはセキュリティレビューが必要となり得る機器が含まれる。

Policy reference IT-02: 購入品は業務用途であり、該当する場合は会社ユーザーまたは資産台帳に割り当てられていなければならない。USD 250未満の消耗品は一般にProcurement承認を要しないが、領収書は必要である。

個人アクセサリ、装飾品、ホームオフィス家具は、書面のリモートワーク手当または合理的配慮承認の対象である場合のみ精算可能である。

### 7.8 Training/Conference

Policy reference TRN-01: USD 500を超える研修またはカンファレンス費用は、登録前に管理者の事前承認が必要である。事前承認には、イベント名、見込費用、業務関連性、承認管理者を明記しなければならない。

Policy reference TRN-02: アジェンダまたは登録確認により、業務関連性および出席を裏付ける必要がある。任意参加の交流イベント、同伴者パス、娯楽オプションは、事業開発活動として明示的に承認されていない限り精算不可である。

### 7.9 今回のサンプルで使用しないその他Expense Type

駐車料金および通行料は、USD 25超の場合に領収書が必要であり、精算可能な業務出張に関連していなければならない。携帯電話精算は月次通信手当規程の対象であり、HR承認がない限り個別のConcurレポートでは精算しない。贈答はCompliance承認が必要で、受領者上限の対象となる。転居費用はHR Mobility承認が必要で、指定された転居勘定に計上する。現金前払は出張完了後15日以内に精算しなければならない。採用関連食事はRecruiting Operations Manualの対象であり、候補者名、職種、求人番号が必要である。

## 8. 重複レビューガイダンス

重複テストでは、完全一致および近似一致の双方を考慮する。同一従業員、同一ベンダー、同一日付、同一金額、同一チケット番号、同一フォリオ番号、同一乗車ルート、同一領収書アップロード名は、重複の可能性を示す指標として扱う。重複候補は、レビュアーが取引が別個であり双方が有効であることを文書化できない限り、重複経費チェックでNGとする。

## 9. 会計分類

経費コードは、従業員部門、法的事業体、コストセンター、プロジェクトコード、顧客プロジェクト、業務目的に照らして合理的でなければならない。営業の顧客訪問は通常、顧客更新または営業プロジェクトコードに計上する。フィールドサービス導入費用は通常、導入またはカスタマーサクセスプロジェクトに計上する。プロダクト分析機器は通常、プロダクトまたはエンジニアリングコストセンターに計上する。研修およびカンファレンス費用は通常、学習、部門研修、または承認済プロジェクトコードに計上する。

## 10. 付録 - Expense Typeルール抽出

### Airfare

- AIR-01 - 搭乗クラス
  - 要件: ビジネスまたはファーストクラスはVP承認が添付されている場合を除き不可。
  - 閾値: ビジネス/ファーストクラスはVP承認が必要。
  - 必要証憑: 旅程またはe-ticket、非エコノミーの場合は承認メモ。
- AIR-02 - 旅程証憑
  - 要件: 旅程には旅行者名、出発地、目的地、旅行日、チケット番号、合計運賃が必要。
  - 閾値: すべての航空券請求。
  - 必要証憑: 旅程またはe-ticket領収書。

### Hotel/Lodging

- HOT-01 - 1泊あたり料金上限
  - 要件: 税抜客室料金は、例外承認がない限り適用上限を超えてはならない。
  - 閾値: 国内USD 250、海外USD 300。
  - 必要証憑: 明細付きフォリオ、上限超過時の例外承認。
- HOT-02 - 明細付きフォリオ
  - 要件: ホテルフォリオは客室料金、税金、客室外料金を明細化すること。
  - 閾値: すべての宿泊請求。
  - 必要証憑: ホテルフォリオ。

### Meal - Individual

- MEAL-01 - 日次個人食事上限
  - 要件: 個人食事精算は日次上限を超えてはならない。
  - 閾値: 1人1日あたりUSD 60。
  - 必要証憑: USD 75超の場合は領収書、Concurレポート上の業務目的。
- MEAL-02 - 領収書閾値
  - 要件: USD 75を超える個人食事には領収書が必要。
  - 閾値: USD 75超。
  - 必要証憑: 閾値超過時の領収書。

### Client Entertainment

- ENT-01 - 参加者リスト
  - 要件: 参加者リストには氏名、会社、役割、業務上の関係を含めること。
  - 閾値: すべての顧客接待請求。
  - 必要証憑: 参加者リストまたは会議招待。
- ENT-02 - 明細付き領収書
  - 要件: 顧客接待には金額にかかわらず明細付き領収書が必要。
  - 閾値: すべての顧客接待請求。
  - 必要証憑: 明細付き飲食店領収書。

### Taxi/Rideshare

- TAXI-01 - 乗車詳細
  - 要件: 領収書には日付、ベンダー、金額、出発地、目的地、業務目的を含めること。
  - 閾値: USD 25以上の乗車は領収書が必要。
  - 必要証憑: Rideshare領収書。
- TAXI-02 - チップ上限
  - 要件: 文書化された理由が承認されていない限り、チップは運賃の20%以下。
  - 閾値: チップ <= 運賃の20%。
  - 必要証憑: Rideshare領収書明細。

### Personal Car Mileage

- MIL-01 - マイレージレート
  - 要件: 精算額は承認済マイル数に現行マイレージレートを乗じて算定。
  - 閾値: 1マイルあたりUSD 0.67。
  - 必要証憑: Concurマイレージ明細、レート表。
- MIL-02 - ルート証憑
  - 要件: 請求マイル数はルートマップまたは走行ログで裏付けること。
  - 閾値: 承認なしに証憑ルート距離を超過不可。
  - 必要証憑: ルート証憑またはマイレージログ。

### Office Supplies/IT Equipment

- IT-01 - Procurement承認
  - 要件: USD 500超のIT機器は購入前にProcurement承認が必要。
  - 閾値: USD 500超。
  - 必要証憑: 領収書、Procurement承認。
- IT-02 - 業務用途品
  - 要件: 購入品は業務用途であり、必要に応じて会社ユーザーまたは資産に割当てられていること。
  - 閾値: すべてのIT機器およびオフィス用品請求。
  - 必要証憑: 領収書、該当する場合は資産または貸与メモ。

### Training/Conference

- TRN-01 - 事前承認
  - 要件: USD 500超の研修またはカンファレンス費用は、登録前に管理者事前承認が必要。
  - 閾値: USD 500超。
  - 必要証憑: 事前承認メモまたはLearning Request。
- TRN-02 - アジェンダおよび出席
  - 要件: アジェンダまたは登録確認により、業務関連性および出席を裏付けること。
  - 閾値: すべての研修/カンファレンス請求。
  - 必要証憑: アジェンダ、登録確認、または出席証明。

## 11. 付録 - 調書抽出ガイダンス

調書を作成する際、Policy Nameには「Employee Travel and Expense Policy」などの参照元規程またはマニュアルの表題を記載する。Requirementsには、サンプル結論を支える具体的なポリシー参照番号と閾値文言を記載する。無関係な段落をすべてコピーするのではなく、選定されたExpense Typeおよび評価対象属性に関連するルールを抽出する。

例えばHotel/Lodgingサンプルでは、通常HOT-01およびHOT-02、適用される1泊あたり上限、フォリオ要件、必要な例外承認要件を抽出する。Taxi/Rideshareサンプルでは、通常TAXI-01およびTAXI-02を抽出し、乗車詳細要件とチップ閾値を含める。例外ルールが適用されないため属性がN/Aとなる場合、Requirementsにはその理由を説明する。

## 12. 変更履歴

| バージョン | 日付 | 変更内容 |
| --- | --- | --- |
| 2026.04 | 2026-04-01 | 宿泊上限、マイレージレート、事前承認マトリクスの年次更新。 |
| 2026.02 | 2026-02-15 | 重複乗車請求ガイダンスおよびリモート機器割当文言を追加。 |
| 2025.11 | 2025-11-01 | 顧客接待の参加者要件を明確化。 |
"""


JAPAN_LODGING_ADDENDUM_JA_MD = """# 旅費マニュアル - 日本宿泊費アドオン

文書ID: JP-T&E-LODGE-2026-01
文書オーナー: Japan Finance Operations
適用開始日: 2026-01-01

本アドオンは、日本国内の宿泊費についてEmployee Travel and Expense Policyを補足するものである。調書記入例およびローカルポリシー抽出テストのため、実務的な参照文書としてテストデータに含めている。

## 1. ローカル宿泊上限

| 都市または地域 | 税抜客室料金上限 | 通貨表示 | 例外承認者 |
| --- | ---: | --- | --- |
| 東京23区 | 1泊USD 100 | USD換算額またはConcurで換算された現地JPY | Japan Finance Manager |
| 横浜 / 川崎 | 1泊USD 95 | USD換算額またはConcurで換算された現地JPY | Japan Finance Manager |
| 大阪 / 京都 / 神戸 | 1泊USD 90 | USD換算額またはConcurで換算された現地JPY | Japan Finance Manager |
| その他日本国内 | 1泊USD 80 | USD換算額またはConcurで換算された現地JPY | Japan Finance Manager |

東京の宿泊については、例外承認が添付されていない限り、税抜客室料金が1泊USD 100以下でなければならない。ホテルフォリオは客室料金および税金を明細化しなければならない。料金が上限内である場合、規程例外承認は不要であり、例外承認属性はN/Aとしてよい。

## 2. ローカル証憑要件

ホテルフォリオには、ホテル名、宿泊者名、宿泊日、客室料金、税金、サービス料、合計金額が表示されていなければならない。クレジットカード控えのみでは十分な証憑とはならない。フォリオが日本語で作成されている場合、レビュアーは英語のホテル予約確認を補足証憑として使用できるが、フォリオそのものの代替としては使用できない。

## 3. 解釈例

東京のホテルフォリオで1泊の税抜客室料金がUSD 96と表示されている場合、USD 96はUSD 100以下であるため宿泊上限要件を満たす。事前承認は不要である。レビュアーは引き続き、グローバル共通属性に基づき、レポート承認、支払ステータス、業務目的、金額証憑、重複状況、会計分類を確認する必要がある。
"""


def set_cell_margins(table) -> None:
    margins = PRESET["tables"]["cell_margins_dxa"]
    for row in table.rows:
        for cell in row.cells:
            tc = cell._tc
            tc_pr = tc.get_or_add_tcPr()
            tc_mar = tc_pr.first_child_found_in("w:tcMar")
            if tc_mar is None:
                tc_mar = OxmlElement("w:tcMar")
                tc_pr.append(tc_mar)
            for key in ("top", "bottom", "start", "end"):
                el = tc_mar.find(qn(f"w:{key}"))
                if el is None:
                    el = OxmlElement(f"w:{key}")
                    tc_mar.append(el)
                el.set(qn("w:w"), str(margins[key]))
                el.set(qn("w:type"), "dxa")


def set_table_geometry(table, widths_dxa: list[int]) -> None:
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(sum(widths_dxa)))
    tbl_w.set(qn("w:type"), "dxa")

    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), str(PRESET["tables"]["indent_dxa"]))
    tbl_ind.set(qn("w:type"), "dxa")

    for old_grid in tbl.findall(qn("w:tblGrid")):
        tbl.remove(old_grid)
    tbl_grid = OxmlElement("w:tblGrid")
    for width in widths_dxa:
        grid_col = OxmlElement("w:gridCol")
        grid_col.set(qn("w:w"), str(width))
        tbl_grid.append(grid_col)
    tbl.insert(0, tbl_grid)

    for row in table.rows:
        row.height_rule = WD_ROW_HEIGHT_RULE.AUTO
        for idx, width in enumerate(widths_dxa):
            if idx >= len(row.cells):
                continue
            cell = row.cells[idx]
            cell.width = Inches(width / 1440)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(width))
            tc_w.set(qn("w:type"), "dxa")
    set_cell_margins(table)


def shade_cell(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_repeat_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = tr_pr.find(qn("w:tblHeader"))
    if tbl_header is None:
        tbl_header = OxmlElement("w:tblHeader")
        tr_pr.append(tbl_header)
    tbl_header.set(qn("w:val"), "true")


def set_run_font(run, *, name: str, size_pt: float | None = None, color: str | None = None, bold: bool | None = None) -> None:
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color)
    if bold is not None:
        run.font.bold = bold


def style_paragraph(paragraph, *, after_pt: float | None = None, before_pt: float | None = None, line_spacing: float | None = None) -> None:
    if after_pt is not None:
        paragraph.paragraph_format.space_after = Pt(after_pt)
    if before_pt is not None:
        paragraph.paragraph_format.space_before = Pt(before_pt)
    if line_spacing is not None:
        paragraph.paragraph_format.line_spacing = line_spacing


def configure_styles(doc: Document, *, language: str) -> str:
    base_font = PRESET["typography"]["ja_font"] if language == "ja" else PRESET["typography"]["base_font"]

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = base_font
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), base_font)
    normal.font.size = Pt(PRESET["typography"]["body_size_pt"])
    normal.paragraph_format.space_after = Pt(PRESET["typography"]["body_after_pt"])
    normal.paragraph_format.line_spacing = PRESET["typography"]["body_line_spacing"]

    heading_map = [("Heading 1", "h1"), ("Heading 2", "h2"), ("Heading 3", "h3")]
    for style_name, token_name in heading_map:
        token = PRESET["headings"][token_name]
        style = styles[style_name]
        style.font.name = base_font
        style._element.rPr.rFonts.set(qn("w:eastAsia"), base_font)
        style.font.size = Pt(token["size_pt"])
        style.font.color.rgb = RGBColor.from_string(token["color"])
        style.font.bold = True
        style.paragraph_format.space_before = Pt(token["before_pt"])
        style.paragraph_format.space_after = Pt(token["after_pt"])
        style.paragraph_format.line_spacing = PRESET["typography"]["body_line_spacing"]

    for style_name in ["List Bullet", "List Number"]:
        style = styles[style_name]
        style.font.name = base_font
        style._element.rPr.rFonts.set(qn("w:eastAsia"), base_font)
        style.font.size = Pt(PRESET["typography"]["body_size_pt"])
        style.paragraph_format.left_indent = Inches(PRESET["lists"]["left_indent_in"])
        style.paragraph_format.first_line_indent = Inches(PRESET["lists"]["first_line_indent_in"])
        style.paragraph_format.space_after = Pt(PRESET["lists"]["after_pt"])
        style.paragraph_format.line_spacing = PRESET["lists"]["line_spacing"]

    return base_font


def configure_section(doc: Document) -> None:
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    margin = PRESET["page"]["margins_in"]
    section.top_margin = Inches(margin)
    section.bottom_margin = Inches(margin)
    section.left_margin = Inches(margin)
    section.right_margin = Inches(margin)
    section.header_distance = Inches(PRESET["page"]["header_footer_in"])
    section.footer_distance = Inches(PRESET["page"]["header_footer_in"])
    section.start_type = WD_SECTION.NEW_PAGE


def add_running_header(doc: Document, title: str, base_font: str) -> None:
    section = doc.sections[0]
    header = section.header
    paragraph = header.paragraphs[0]
    paragraph.text = ""
    run = paragraph.add_run(title)
    set_run_font(run, name=base_font, size_pt=8.5, color="667085", bold=False)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    style_paragraph(paragraph, after_pt=2, line_spacing=1.0)

    footer = section.footer
    footer_paragraph = footer.paragraphs[0]
    footer_paragraph.text = ""
    run = footer_paragraph.add_run("Synthetic audit test data document")
    set_run_font(run, name=base_font, size_pt=8, color="667085", bold=False)
    footer_paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    style_paragraph(footer_paragraph, before_pt=2, after_pt=0, line_spacing=1.0)


def add_title(doc: Document, title: str, base_font: str) -> None:
    token = PRESET["headings"]["title"]
    paragraph = doc.add_paragraph()
    style_paragraph(paragraph, before_pt=token["before_pt"], after_pt=token["after_pt"], line_spacing=1.1)
    run = paragraph.add_run(title)
    set_run_font(run, name=base_font, size_pt=token["size_pt"], color=token["color"], bold=True)

    subtitle = doc.add_paragraph()
    style_paragraph(subtitle, after_pt=10, line_spacing=1.0)
    run = subtitle.add_run(f"Format: Word/PDF reference document | Style preset: {PRESET['name']}")
    set_run_font(run, name=base_font, size_pt=9, color="667085", bold=False)


def add_markdown_paragraph(doc: Document, text: str, *, base_font: str, style: str | None = None, indent_level: int = 0) -> None:
    paragraph = doc.add_paragraph(style=style)
    if indent_level:
        paragraph.paragraph_format.left_indent = Inches(0.375 + 0.18 * (indent_level - 1))
        paragraph.paragraph_format.first_line_indent = Inches(-0.188)
    style_paragraph(
        paragraph,
        after_pt=PRESET["lists"]["after_pt"] if style in {"List Bullet", "List Number"} else PRESET["typography"]["body_after_pt"],
        line_spacing=PRESET["typography"]["body_line_spacing"],
    )
    run = paragraph.add_run(text)
    set_run_font(run, name=base_font, size_pt=PRESET["typography"]["body_size_pt"], color="1F2937", bold=False)


def split_table_row(line: str) -> list[str]:
    stripped = line.strip().strip("|")
    return [cell.strip() for cell in stripped.split("|")]


def is_separator_row(cells: list[str]) -> bool:
    return all(re.fullmatch(r":?-{3,}:?", cell.strip()) is not None for cell in cells)


def table_widths_for(headers: list[str]) -> list[int]:
    count = len(headers)
    if count == 2:
        return [2700, 6660]
    if count == 3:
        return [2200, 2300, 4860]
    if count == 4:
        return [2300, 2200, 2300, 2560]
    width = PRESET["tables"]["width_dxa"] // count
    widths = [width for _ in range(count)]
    widths[-1] += PRESET["tables"]["width_dxa"] - sum(widths)
    return widths


def add_markdown_table(doc: Document, rows: list[list[str]], *, base_font: str) -> None:
    if not rows:
        return
    widths = table_widths_for(rows[0])
    table = doc.add_table(rows=len(rows), cols=len(rows[0]))
    table.style = "Table Grid"
    for row_idx, cells in enumerate(rows):
        row = table.rows[row_idx]
        for col_idx, value in enumerate(cells):
            cell = row.cells[col_idx]
            cell.text = ""
            paragraph = cell.paragraphs[0]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            style_paragraph(paragraph, after_pt=0, line_spacing=1.15)
            run = paragraph.add_run(value)
            set_run_font(
                run,
                name=base_font,
                size_pt=9.2 if len(value) > 70 else 9.5,
                color="1F2937",
                bold=(row_idx == 0),
            )
            if row_idx == 0:
                shade_cell(cell, PRESET["tables"]["header_fill"])
        if row_idx == 0:
            set_repeat_header(row)
    set_table_geometry(table, widths)
    after = doc.add_paragraph()
    style_paragraph(after, after_pt=2, line_spacing=1.0)


def extract_title(markdown: str) -> str:
    for line in markdown.splitlines():
        if line.startswith("# "):
            return line[2:].strip()
    return "Document"


def markdown_to_docx(markdown: str, output_path: Path, *, language: str) -> None:
    doc = Document()
    configure_section(doc)
    base_font = configure_styles(doc, language=language)

    title = extract_title(markdown)
    add_running_header(doc, title, base_font)
    add_title(doc, title, base_font)

    lines = markdown.splitlines()
    idx = 0
    in_table: list[list[str]] = []
    while idx < len(lines):
        raw = lines[idx]
        line = raw.rstrip()

        if not line.strip():
            if in_table:
                add_markdown_table(doc, in_table, base_font=base_font)
                in_table = []
            idx += 1
            continue

        if line.startswith("# "):
            idx += 1
            continue

        if line.lstrip().startswith("|") and line.rstrip().endswith("|"):
            cells = split_table_row(line)
            if not is_separator_row(cells):
                in_table.append(cells)
            idx += 1
            continue

        if in_table:
            add_markdown_table(doc, in_table, base_font=base_font)
            in_table = []

        if line.startswith("### "):
            paragraph = doc.add_paragraph(style="Heading 3")
            paragraph.add_run(line[4:].strip())
        elif line.startswith("## "):
            paragraph = doc.add_paragraph(style="Heading 2")
            paragraph.add_run(line[3:].strip())
        elif line.startswith("- "):
            add_markdown_paragraph(doc, line[2:].strip(), base_font=base_font, style="List Bullet", indent_level=1)
        elif line.startswith("  - "):
            add_markdown_paragraph(doc, line[4:].strip(), base_font=base_font, style="List Bullet", indent_level=2)
        else:
            add_markdown_paragraph(doc, line.strip(), base_font=base_font)
        idx += 1

    if in_table:
        add_markdown_table(doc, in_table, base_font=base_font)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output_path)


def build_documents() -> list[Path]:
    DOC_DIR.mkdir(parents=True, exist_ok=True)

    main_en_md = (POLICY_DIR / "employee_expense_policy.md").read_text(encoding="utf-8")
    addendum_en_md = (POLICY_DIR / "travel_expense_manual_japan_lodging_addendum.md").read_text(encoding="utf-8")

    ja_sources = {
        POLICY_DIR / "employee_expense_policy_ja.md": EMPLOYEE_EXPENSE_POLICY_JA_MD,
        POLICY_DIR / "travel_expense_manual_japan_lodging_addendum_ja.md": JAPAN_LODGING_ADDENDUM_JA_MD,
    }
    for path, content in ja_sources.items():
        path.write_text(content.strip() + "\n", encoding="utf-8")

    outputs = [
        (main_en_md, DOC_DIR / "employee_travel_and_expense_policy_en.docx", "en"),
        (EMPLOYEE_EXPENSE_POLICY_JA_MD, DOC_DIR / "employee_travel_and_expense_policy_ja.docx", "ja"),
        (addendum_en_md, DOC_DIR / "travel_expense_manual_japan_lodging_addendum_en.docx", "en"),
        (JAPAN_LODGING_ADDENDUM_JA_MD, DOC_DIR / "travel_expense_manual_japan_lodging_addendum_ja.docx", "ja"),
    ]

    created: list[Path] = []
    for markdown, output_path, language in outputs:
        markdown_to_docx(markdown, output_path, language=language)
        created.append(output_path)
    return created


GENERAL_POLICY_EN_MD = """# Employee Expense Reimbursement Policy

Document ID: FIN-EXP-2026-04
Owner: Finance Operations / Accounts Payable
Effective date: 2026-04-01
Applies to: Employees, contingent workers with reimbursement eligibility, delegates preparing expense reports, and approvers
System of record: Concur Expense

This policy governs employee business expenses submitted through Concur, whether paid with a corporate card or reimbursed to the employee.

## 1. Purpose and Policy Statement

The Company reimburses ordinary, necessary, reasonable, and properly approved business expenses that employees incur while performing Company duties. Employees should neither gain nor lose financially because they pay for approved Company business expenses.

The reimbursement program is intended to operate as an accountable reimbursement plan. Each expense must have a business connection, must be substantiated with adequate documentation within the required timeframe, and any advance or reimbursement in excess of substantiated cost must be returned promptly.

This policy establishes minimum requirements. A department, country addendum, client contract, grant, tax rule, or procurement standard may be more restrictive. When two requirements apply, the more restrictive requirement controls unless Finance Operations approves a written exception.

## 2. Scope

This policy applies to out-of-pocket reimbursements, corporate card charges, travel expenses, business meals, client entertainment, ground transportation, personal vehicle mileage, office supplies, employee-purchased IT equipment, training and conference fees, professional dues, telecom reimbursements, subscriptions, and other business expenses submitted through Concur.

This policy does not replace procurement policies for vendor contracts, purchase orders, inventory assets, software licenses, employee compensation, relocation packages, payroll allowances, or statutory benefits. Expenses that belong in those processes must not be routed through Concur only for convenience.

## 3. Roles and Responsibilities

- Employee: Incurs only reasonable business expenses, obtains required preapprovals before committing funds, submits complete and accurate expense reports on time, and separates personal amounts from business amounts.
- Delegate or preparer: Enters expense report information based on documentation provided by the employee and does not alter business facts or approvals.
- Approver: Reviews the business purpose, reasonableness, policy compliance, supporting documentation, accounting allocation, and budget availability before approval.
- Finance Operations / Accounts Payable: Reviews policy exceptions, payment readiness, tax-sensitive items, duplicate indicators, and documentation sufficiency.
- Procurement: Reviews purchases that may create assets, inventory, technology, security, vendor-risk, or contract obligations.
- Compliance / Legal: Reviews gifts, government official interactions, public-sector activity, charitable contributions, political activity, and other sensitive spend.

## 4. Accountable Plan and Timing Requirements

Expenses must be submitted within 30 calendar days after the transaction date, or within 30 calendar days after trip completion for travel-related reports. Finance Operations may reject late reports or require additional explanation. Reports submitted more than 60 calendar days after the expense was incurred may be treated as taxable or may be denied unless local law requires otherwise.

Cash advances and unused funds must be reconciled within 15 calendar days after the related trip or event. Amounts in excess of substantiated business expenses must be returned to the Company.

An expense report may be paid only after it is submitted, supported, approved by an authorized approver, and cleared for payment. Employees may not approve their own expenses or split expenses to avoid a threshold.

## 5. Documentation and Receipt Standards

Every expense line must identify the vendor, transaction date, amount, currency, expense type, business purpose, cost center, legal entity, and project or customer allocation when applicable. The business purpose must explain why the expense was incurred and how it relates to Company business.

Receipts must be itemized when the nature of the purchase matters. A valid receipt normally shows the transaction date, vendor name, item or service purchased, taxes and fees when applicable, total amount, and proof of payment. A card statement alone is not a substitute for an itemized receipt when the policy requires item detail.

Receipts are required for all airfare, rail, lodging, rental car, client entertainment, IT equipment, and training/conference fees. Receipts are also required for any other expense of USD 75 or more unless a country addendum sets a lower threshold. A missing receipt declaration may be used only when a required receipt cannot reasonably be obtained and must include the business purpose, amount, vendor, date, and reason the receipt is unavailable.

Receipts in a foreign language may be accepted if the expense type, vendor, date, and amount are understandable. Finance Operations may request translation or supplemental documentation for unclear receipts.

## 6. Approval and Exception Standards

Expense reports require approval by an authorized manager or budget owner. Certain expenses require preapproval before the purchase, booking, registration, or commitment is made. A policy exception must be documented before reimbursement and must identify the expense, reason for exception, amount, approver, and approval date.

| Situation | Required approval | Timing | Evidence required |
| --- | --- | --- | --- |
| Airfare above economy or coach class | Vice President or above | Before booking when practicable | Approval memo or Concur approval comment |
| Lodging above applicable nightly cap | Director or above and Finance Operations | Before reimbursement | Exception approval and itemized hotel folio |
| Personal vehicle mileage above supported route | Direct manager and Finance Operations | Before reimbursement | Route support, explanation, and approval |
| IT equipment over USD 500 | Procurement approval | Before purchase | Procurement approval, receipt, and asset or assignment note |
| Training or conference over USD 500 | Direct manager | Before registration | Preapproval memo, registration, and agenda |
| Client entertainment over USD 1,000 | Sales VP and Compliance | Before reimbursement | Attendee list, itemized receipt, and compliance approval |
| Gifts, charitable contributions, political events, public-sector entertainment | Compliance / Legal | Before commitment | Compliance approval and event or recipient detail |

## 7. Expense Category Rules

### 7.1 Airfare

Airfare should be booked at the lowest reasonable fare that meets business needs. Economy or coach class is required unless a Vice President approves a higher cabin class. Premium economy may be reimbursed only when the flight duration exceeds six hours, the incremental cost is no more than 25% above coach, and manager approval is documented.

The itinerary or e-ticket must show traveler name, origin, destination, travel dates, carrier, cabin class, ticket number, and total fare. Change fees are reimbursable only when supported by a business reason.

### 7.2 Lodging

Lodging is reimbursable for approved business travel. The standard domestic lodging cap for the United States and Canada is USD 250 per night excluding taxes and mandatory fees. The standard international lodging cap is USD 300 per night excluding taxes and mandatory fees unless a country addendum sets a different limit.

The hotel folio must show hotel name, guest name, stay dates, room rate, taxes, fees, non-room charges, and total amount. Personal charges such as movies, spa services, minibar, family guest charges, and laundry for trips shorter than five nights are not reimbursable unless separately approved for a documented business reason.

### 7.3 Individual Meals

Individual meals are reimbursable when incurred during approved business travel or while performing required business duties away from the normal work location. Individual meal reimbursement must not exceed USD 60 per person per day unless a country addendum is more restrictive or an exception is approved.

Tips are included in the meal cap. Alcohol for individual meals is not reimbursable unless the meal is an approved client entertainment event and the alcohol amount is itemized.

### 7.4 Business Meals and Client Entertainment

Business meals and client entertainment must have a clear business purpose, itemized receipt, and attendee information. Attendee support must identify attendee names, company, role, and business relationship. Generic descriptions such as "customer team" are not sufficient unless a meeting invite or attendee list identifies the participants.

Entertainment involving government officials, public-sector employees, healthcare professionals, charitable organizations, or regulated customers requires Compliance review before reimbursement. Adult entertainment, gambling, political fundraising, and expenses intended to influence improper business decisions are prohibited.

### 7.5 Ground Transportation and Rideshare

Taxi, rideshare, rail, shuttle, parking, and toll expenses are reimbursable when tied to business travel or a documented business need. For rides of USD 25 or more, the receipt must show date, vendor, amount, origin, destination, and business purpose. Tips may not exceed 20% of the fare unless a documented exception is approved.

Commuting from home to the normal work location is not reimbursable. Duplicate ride claims, including repeated receipt uploads for the same trip, are not permitted.

### 7.6 Personal Vehicle Mileage

Personal vehicle mileage is reimbursed at the approved mileage rate in effect on the transaction date. For this test period, the standard mileage rate is USD 0.67 per mile. Claimed miles must be supported by a route map, trip log, customer visit record, or equivalent support.

Fuel, maintenance, insurance, depreciation, and lease payments are not reimbursable when the mileage rate is used. Parking and tolls may be reimbursed separately when supported by receipts and related to reimbursable business travel.

### 7.7 Office Supplies and IT Equipment

Office supplies are reimbursable when purchased for Company business and supported by a receipt. Employee-purchased IT equipment over USD 500 requires Procurement approval before purchase. This includes monitors, laptops, tablets, docking stations, network equipment, phones, and other devices that may require security, inventory, or asset review.

Purchased equipment must be assigned to a Company user, asset record, or approved business location when applicable. Personal accessories, home office furniture, and decorative items are reimbursable only when covered by an approved remote-work, ergonomic, or accommodation program.

### 7.8 Training, Conferences, and Professional Development

Training or conference expenses over USD 500 require manager preapproval before registration. The preapproval must identify the event name, expected cost, business relevance, and approving manager. Registration confirmation, agenda, invoice, or attendance certificate must support the expense.

Optional social events, guest passes, recreational add-ons, and travel companion costs are not reimbursable unless approved as part of a documented business development activity.

### 7.9 Telecom, Subscriptions, and Professional Dues

Telecom and internet reimbursements are governed by the applicable monthly allowance or remote-work policy. Ad hoc reimbursement through Concur requires manager approval and a business need not already covered by an allowance.

Professional dues, certifications, publications, and subscriptions are reimbursable when directly related to the employee's role and approved by the budget owner. Software subscriptions and online services that create Company data, security, or contract risk must follow Procurement and IT review processes.

### 7.10 Gifts, Donations, and Restricted Expenses

Business gifts, charitable contributions, political activity, sponsorships, and expenses involving public officials require Compliance or Legal review before commitment. The expense report must identify the recipient, organization, business purpose, value, and approval.

The Company does not reimburse fines, penalties, personal entertainment, personal grooming, personal clothing, childcare, pet care, commuting, traffic violations, lost personal property, or costs incurred by family members or guests.

## 8. Corporate Card, Refunds, and Credits

Corporate cards must be used only for Company business expenses. Employees must submit card charges in Concur with the same documentation required for out-of-pocket expenses. Personal charges on a corporate card must be repaid promptly and may result in card suspension or disciplinary action.

Refunds, rebates, credits, loyalty reimbursements, and vendor credits related to Company-paid expenses belong to the Company unless a written program states otherwise. Employees must disclose credits and offset them against the related expense report when possible.

## 9. Foreign Currency, Tax, and Sales Tax

Foreign currency expenses should be reported using the exchange rate applied by Concur, the corporate card provider, or the actual exchange transaction when supported. Employees should not gain or lose financially because of exchange-rate differences.

Employees should use available tax-exempt purchasing methods when instructed by Finance Operations. Sales tax, VAT, GST, hotel tax, and similar taxes should be itemized when shown on the receipt.

## 10. Accounting Allocation

Expense reports must be charged to the correct legal entity, cost center, project, customer, grant, or allocation. The allocation should reflect the business purpose and the employee's role. When an expense benefits multiple departments or projects, it should be split using a reasonable and documented allocation method.

## 11. Records, Monitoring, and Compliance

Employees and approvers must retain or upload documentation sufficient to support the expense, business purpose, approval, and accounting allocation. Finance Operations may audit expense reports before or after payment and may request additional support.

Noncompliance may result in reimbursement denial, taxable treatment, repayment, corporate card suspension, disciplinary action, or escalation to Compliance, Legal, Human Resources, or Internal Audit.

## 12. Quick Reference Schedule

| Expense area | Key requirement | Threshold or limit | Required support |
| --- | --- | --- | --- |
| Airfare | Economy or coach class unless approved | Higher cabin requires VP approval | Itinerary or e-ticket; approval if non-economy |
| Lodging | Room rate must not exceed applicable cap | USD 250 domestic; USD 300 international unless addendum applies | Itemized hotel folio; exception approval if over cap |
| Individual meals | Must be reasonable and within daily cap | USD 60 per person per day | Receipt when required; business purpose |
| Client entertainment | Attendee detail and itemized receipt required | Compliance review for sensitive attendees | Itemized receipt; attendee list; approval when required |
| Rideshare/taxi | Route and business purpose required | Receipt required for rides USD 25 or more | Ride receipt showing date, amount, origin, destination |
| Personal vehicle mileage | Reimbursed at approved mileage rate | USD 0.67 per mile for this test period | Route map, trip log, or customer visit record |
| IT equipment | Procurement approval before purchase | Required over USD 500 | Receipt, approval, asset or assignment note |
| Training/conference | Manager preapproval before registration | Required over USD 500 | Preapproval, registration, agenda |

## 13. Change Log

| Version | Date | Change |
| --- | --- | --- |
| 2026.04 | 2026-04-01 | Annual refresh of submission timing, lodging caps, mileage rate, and approval thresholds. |
| 2026.02 | 2026-02-15 | Added corporate card refund and technology purchase language. |
| 2025.11 | 2025-11-01 | Clarified business meal attendee documentation and restricted expense categories. |
"""


GENERAL_POLICY_JA_MD = """# 従業員経費精算規程

文書ID: FIN-EXP-2026-04
文書オーナー: Finance Operations / Accounts Payable
適用開始日: 2026-04-01
適用対象: 従業員、精算対象となる外部要員、経費レポート作成代理者、承認者
記録システム: Concur Expense

本規程は、コーポレートカード利用分および従業員立替分を含め、Concurに提出される従業員の業務経費を対象とする。

## 1. 目的および基本方針

会社は、従業員が会社業務の遂行にあたり負担した、通常、必要、合理的、かつ適切に承認された業務経費を精算する。従業員は、会社業務のために支払った承認済経費によって、経済的な利益または損失を受けるべきではない。

本精算制度は、Accountable Planとして運用することを意図している。各経費には業務関連性が必要であり、定められた期限内に十分な証憑で裏付けられなければならない。また、証憑で裏付けられた金額を超える前払金または精算金は速やかに会社へ返還しなければならない。

本規程は最低要件を定める。部門ルール、国別アドオン、顧客契約、助成金、税務ルール、購買基準がより厳しい場合がある。複数の要件が適用される場合、Finance Operationsが書面で例外を承認しない限り、より厳しい要件を適用する。

## 2. 適用範囲

本規程は、立替精算、コーポレートカード利用、出張費、業務上の食事、顧客接待、地上交通、個人車マイレージ、オフィス用品、従業員が購入するIT機器、研修・カンファレンス費用、専門団体会費、通信費、サブスクリプション、その他Concurに提出される業務経費に適用される。

本規程は、 vendor contract、purchase order、棚卸資産、ソフトウェアライセンス、従業員報酬、転居制度、給与手当、法定福利に関する購買・人事・給与プロセスを置き換えるものではない。本来それらのプロセスで処理すべき支出を、便宜上Concurだけで処理してはならない。

## 3. 役割と責任

- 従業員: 合理的な業務経費のみを発生させ、必要な事前承認を取得し、期限内に正確で完全な経費レポートを提出し、個人負担分を業務経費から分離する。
- 作成代理者: 従業員から提供された証憑に基づいて経費レポートを作成し、業務事実または承認内容を変更しない。
- 承認者: 承認前に、業務目的、合理性、規程準拠、証憑、会計配賦、予算の有無を確認する。
- Finance Operations / Accounts Payable: 規程例外、支払可否、税務上注意すべき項目、重複兆候、証憑の十分性を確認する。
- Procurement: 資産、在庫、技術、セキュリティ、ベンダーリスク、契約義務が生じる可能性のある購入を確認する。
- Compliance / Legal: 贈答、政府関係者、公的部門、寄付、政治活動、その他センシティブな支出を確認する。

## 4. Accountable Planおよび提出期限

経費は、取引日から30暦日以内、出張関連レポートの場合は出張完了日から30暦日以内に提出しなければならない。Finance Operationsは、遅延レポートを差し戻す、または追加説明を求めることができる。発生日から60暦日を超えて提出されたレポートは、現地法で別段の要請がない限り、課税扱いまたは精算否認となる場合がある。

現金前払および未使用資金は、関連する出張またはイベント終了後15暦日以内に精算しなければならない。証憑で裏付けられた業務経費を超える金額は会社へ返還しなければならない。

経費レポートは、提出され、証憑が添付され、権限ある承認者に承認され、支払確認を通過した後にのみ支払可能となる。従業員は自己承認を行ってはならず、承認閾値を回避するために経費を分割してはならない。

## 5. 証憑および領収書基準

各経費明細には、ベンダー、取引日、金額、通貨、Expense Type、業務目的、コストセンター、法的事業体、必要に応じてプロジェクトまたは顧客配賦を記載しなければならない。業務目的は、なぜその経費が発生し、どのように会社業務に関連するかを説明しなければならない。

購入内容が重要な場合、領収書は明細付きでなければならない。有効な領収書は通常、取引日、ベンダー名、購入した物品またはサービス、必要に応じた税金・手数料、合計金額、支払証跡を示す。規程が明細を要求する場合、カード明細のみでは明細付き領収書の代替にならない。

航空券、鉄道、宿泊、レンタカー、顧客接待、IT機器、研修・カンファレンス費用については、金額にかかわらず領収書が必要である。その他の経費についても、国別アドオンがより低い閾値を設定していない限り、USD 75以上の場合は領収書が必要である。Missing Receipt Declarationは、必要領収書を合理的に入手できない場合に限り使用でき、業務目的、金額、ベンダー、日付、領収書がない理由を含めなければならない。

外国語の領収書は、Expense Type、ベンダー、日付、金額が理解できる場合に受け入れられる。内容が不明確な場合、Finance Operationsは翻訳または補足証憑を求めることができる。

## 6. 承認および例外基準

経費レポートには、権限ある管理者または予算責任者の承認が必要である。一部の経費は、購入、予約、登録、または契約前に事前承認が必要である。規程例外は精算前に文書化され、対象経費、例外理由、金額、承認者、承認日を明記しなければならない。

| 状況 | 必要承認 | タイミング | 必要証憑 |
| --- | --- | --- | --- |
| エコノミーまたはコーチクラスを超える航空券 | Vice President以上 | 可能な限り予約前 | 承認メモまたはConcur承認コメント |
| 適用される宿泊上限を超える宿泊費 | Director以上およびFinance Operations | 精算前 | 例外承認および明細付きホテルフォリオ |
| ルート証憑を超える個人車マイレージ | 直属管理者およびFinance Operations | 精算前 | ルート証憑、説明、承認 |
| USD 500超のIT機器 | Procurement承認 | 購入前 | Procurement承認、領収書、資産または貸与メモ |
| USD 500超の研修・カンファレンス | 直属管理者 | 登録前 | 事前承認メモ、登録確認、アジェンダ |
| USD 1,000超の顧客接待 | Sales VPおよびCompliance | 精算前 | 参加者リスト、明細付き領収書、Compliance承認 |
| 贈答、寄付、政治イベント、公的部門接待 | Compliance / Legal | コミットメント前 | Compliance承認およびイベント・受領者詳細 |

## 7. 経費カテゴリ別ルール

### 7.1 Airfare

航空券は、業務上の必要を満たす合理的な最低運賃で手配する。Vice Presidentが上位クラスを承認していない限り、エコノミーまたはコーチクラスを使用する。プレミアムエコノミーは、飛行時間が6時間を超え、コーチ料金との差額が25%以下であり、管理者承認が文書化されている場合のみ精算可能である。

旅程またはe-ticketには、旅行者名、出発地、目的地、旅行日、航空会社、搭乗クラス、チケット番号、合計運賃が表示されていなければならない。変更手数料は、業務上の理由が裏付けられる場合のみ精算可能である。

### 7.2 Lodging

宿泊費は、承認された業務出張に関連する場合に精算可能である。米国およびカナダの標準国内宿泊上限は、税金および必須手数料を除き1泊USD 250である。国別アドオンが別の上限を定める場合を除き、標準海外宿泊上限は税金および必須手数料を除き1泊USD 300である。

ホテルフォリオには、ホテル名、宿泊者名、宿泊日、客室料金、税金、手数料、客室外料金、合計金額が表示されていなければならない。映画、スパ、ミニバー、家族同伴者料金、5泊未満の出張におけるランドリー等の個人性の高い料金は、文書化された業務理由に基づき別途承認されない限り精算不可である。

### 7.3 Individual Meals

個人食事代は、承認された業務出張中、または通常勤務地を離れて必要な業務を行う際に発生した場合に精算可能である。国別アドオンがより厳しい上限を定める場合または例外承認がある場合を除き、個人食事代は1人1日あたりUSD 60を超えてはならない。

チップは食事上限に含まれる。個人食事におけるアルコールは、承認済の顧客接待イベントであり、アルコール金額が明細化されている場合を除き精算不可である。

### 7.4 Business Meals and Client Entertainment

業務上の食事および顧客接待には、明確な業務目的、明細付き領収書、参加者情報が必要である。参加者情報には、氏名、会社、役割、業務上の関係を含めなければならない。「customer team」などの一般的な記載は、会議招待または参加者リストで参加者が特定されていない限り不十分である。

政府関係者、公的部門職員、医療従事者、慈善団体、規制対象顧客を含む接待は、精算前にComplianceレビューが必要である。成人向け接待、賭博、政治資金イベント、不適切な意思決定に影響を与える目的の支出は禁止する。

### 7.5 Ground Transportation and Rideshare

タクシー、ライドシェア、鉄道、シャトル、駐車料金、通行料は、業務出張または文書化された業務上の必要に関連する場合に精算可能である。USD 25以上の乗車については、領収書に日付、ベンダー、金額、出発地、目的地、業務目的を表示しなければならない。チップは、文書化された例外承認がない限り、運賃の20%を超えてはならない。

自宅から通常勤務地への通勤費は精算不可である。同一乗車の領収書を重複提出するなど、重複請求は認められない。

### 7.6 Personal Vehicle Mileage

個人車マイレージは、取引日時点で有効な承認済マイレージレートで精算する。本テスト期間の標準マイレージレートは1マイルあたりUSD 0.67である。請求マイル数は、ルートマップ、走行ログ、顧客訪問記録、または同等の証憑で裏付けられなければならない。

マイレージレートを使用する場合、燃料、整備、保険、減価償却、リース料は別途精算しない。駐車料金および通行料は、領収書があり、精算可能な業務出張に関連する場合に別途精算できる。

### 7.7 Office Supplies and IT Equipment

オフィス用品は、会社業務のために購入され、領収書で裏付けられる場合に精算可能である。従業員が購入するUSD 500超のIT機器は、購入前にProcurement承認が必要である。対象には、モニター、ノートPC、タブレット、ドッキングステーション、ネットワーク機器、電話機、その他セキュリティ、在庫、資産レビューが必要となる可能性のある機器が含まれる。

購入機器は、該当する場合、会社ユーザー、資産記録、または承認済業務拠点に割り当てられなければならない。個人アクセサリ、ホームオフィス家具、装飾品は、承認済のリモートワーク、エルゴノミクス、または合理的配慮プログラムの対象である場合のみ精算可能である。

### 7.8 Training, Conferences, and Professional Development

USD 500超の研修またはカンファレンス費用は、登録前に管理者の事前承認が必要である。事前承認には、イベント名、見込費用、業務関連性、承認管理者を記載しなければならない。登録確認、アジェンダ、請求書、出席証明のいずれかにより経費を裏付ける必要がある。

任意参加の交流イベント、同伴者パス、娯楽オプション、同行者費用は、文書化された事業開発活動として承認されていない限り精算不可である。

### 7.9 Telecom, Subscriptions, and Professional Dues

通信費およびインターネット費用は、該当する月次手当またはリモートワーク規程に従う。Concurでの個別精算には、管理者承認および既存手当でカバーされない業務上の必要性が必要である。

専門団体会費、資格、出版物、サブスクリプションは、従業員の職務に直接関連し、予算責任者が承認した場合に精算可能である。会社データ、セキュリティ、契約リスクを生じさせるソフトウェアサブスクリプションおよびオンラインサービスは、ProcurementおよびITレビューに従わなければならない。

### 7.10 Gifts, Donations, and Restricted Expenses

業務上の贈答、寄付、政治活動、スポンサーシップ、公的機関関係者を含む支出は、コミットメント前にComplianceまたはLegalレビューが必要である。経費レポートには、受領者、組織、業務目的、価値、承認を記載しなければならない。

会社は、罰金、違約金、個人的娯楽、身だしなみ、私服、保育、ペットケア、通勤、交通違反、個人所有物の紛失、家族またはゲストの費用を精算しない。

## 8. コーポレートカード、返金、クレジット

コーポレートカードは会社業務経費のみに使用する。従業員は、立替経費と同じ証憑基準でカード利用をConcurに提出しなければならない。コーポレートカードの個人利用は速やかに会社へ返済しなければならず、カード停止または懲戒の対象となる場合がある。

会社が負担した経費に関連する返金、リベート、クレジット、ロイヤルティ還元、ベンダークレジットは、別途書面のプログラムがない限り会社に帰属する。従業員はクレジットを開示し、可能な限り関連する経費レポートと相殺しなければならない。

## 9. 外貨、税金、売上税

外貨建経費は、Concur、コーポレートカード会社、または証憑で裏付けられた実際の両替取引に基づく為替レートで報告する。為替差により従業員が利益または損失を受けないようにする。

Finance Operationsが指示する場合、従業員は利用可能な免税購入方法を使用する。Sales tax、VAT、GST、宿泊税等は、領収書に表示されている場合は明細化する。

## 10. 会計配賦

経費レポートは、正しい法的事業体、コストセンター、プロジェクト、顧客、助成金、または配賦先に計上しなければならない。配賦は、業務目的および従業員の職務と整合していなければならない。複数部門または複数プロジェクトに便益がある場合、合理的かつ文書化された方法で分割計上する。

## 11. 記録、モニタリング、コンプライアンス

従業員および承認者は、経費、業務目的、承認、会計配賦を裏付ける十分な証憑を保持またはアップロードしなければならない。Finance Operationsは、支払前後に経費レポートを確認し、追加証憑を求めることができる。

規程違反は、精算否認、課税扱い、返金、コーポレートカード停止、懲戒、Compliance、Legal、Human Resources、Internal Auditへのエスカレーションにつながる場合がある。

## 12. クイックリファレンス

| 経費領域 | 主要要件 | 閾値または上限 | 必要証憑 |
| --- | --- | --- | --- |
| Airfare | 承認がない限りエコノミーまたはコーチ | 上位クラスはVP承認 | 旅程またはe-ticket、非エコノミー時の承認 |
| Lodging | 客室料金は適用上限以内 | 国内USD 250、海外USD 300、アドオンがある場合はそちらを適用 | 明細付きホテルフォリオ、上限超過時の例外承認 |
| Individual meals | 合理的かつ日次上限以内 | 1人1日USD 60 | 必要な領収書、業務目的 |
| Client entertainment | 参加者情報および明細付き領収書が必要 | センシティブな参加者はComplianceレビュー | 明細付き領収書、参加者リスト、必要承認 |
| Rideshare/taxi | ルートおよび業務目的が必要 | USD 25以上は領収書が必要 | 日付、金額、出発地、目的地を示す乗車領収書 |
| Personal vehicle mileage | 承認済マイレージレートで精算 | 本テスト期間は1マイルUSD 0.67 | ルートマップ、走行ログ、顧客訪問記録 |
| IT equipment | 購入前のProcurement承認 | USD 500超で必要 | 領収書、承認、資産または貸与メモ |
| Training/conference | 登録前の管理者事前承認 | USD 500超で必要 | 事前承認、登録確認、アジェンダ |

## 13. 変更履歴

| バージョン | 日付 | 変更内容 |
| --- | --- | --- |
| 2026.04 | 2026-04-01 | 提出期限、宿泊上限、マイレージレート、承認閾値の年次更新。 |
| 2026.02 | 2026-02-15 | コーポレートカード返金および技術購入に関する文言を追加。 |
| 2025.11 | 2025-11-01 | 業務上の食事における参加者証憑および制限経費カテゴリを明確化。 |
"""


JAPAN_LODGING_ADDENDUM_EN_MD = """# Japan Lodging Expense Addendum

Document ID: JP-EXP-LODGE-2026-01
Owner: Japan Finance Operations
Effective date: 2026-01-01
Parent policy: Employee Expense Reimbursement Policy

This addendum supplements the Employee Expense Reimbursement Policy for lodging expenses incurred in Japan. It applies only to lodging and does not replace the broader expense reimbursement policy.

## 1. Local Lodging Caps

| City or area | Room rate cap excluding taxes | Currency presentation | Exception approver |
| --- | ---: | --- | --- |
| Tokyo 23 wards | USD 100 per night | USD equivalent or local JPY converted in Concur | Japan Finance Manager |
| Yokohama / Kawasaki | USD 95 per night | USD equivalent or local JPY converted in Concur | Japan Finance Manager |
| Osaka / Kyoto / Kobe | USD 90 per night | USD equivalent or local JPY converted in Concur | Japan Finance Manager |
| Other Japan locations | USD 80 per night | USD equivalent or local JPY converted in Concur | Japan Finance Manager |

For Tokyo lodging, room rate excluding taxes must be USD 100 or less per night unless exception approval is attached. If the room rate is within the applicable cap, exception approval is not required.

## 2. Local Evidence Requirements

The hotel folio must show hotel name, guest name, stay dates, room rate, taxes, service fees, and total amount. A credit card receipt alone is not sufficient. If the folio is in Japanese, an English booking confirmation may supplement the folio but may not replace it.

## 3. Relationship to Global Policy

All global requirements still apply, including business purpose, timely submission, report approval, payment readiness, accounting allocation, duplicate reimbursement prohibition, and separation of personal charges from business charges.
"""


JAPAN_LODGING_ADDENDUM_JA_V2_MD = """# 日本宿泊費アドオン

文書ID: JP-EXP-LODGE-2026-01
文書オーナー: Japan Finance Operations
適用開始日: 2026-01-01
親規程: 従業員経費精算規程

本アドオンは、日本国内で発生する宿泊費について従業員経費精算規程を補足する。宿泊費にのみ適用され、経費精算全般を定める親規程を置き換えるものではない。

## 1. ローカル宿泊上限

| 都市または地域 | 税抜客室料金上限 | 通貨表示 | 例外承認者 |
| --- | ---: | --- | --- |
| 東京23区 | 1泊USD 100 | USD換算額またはConcurで換算された現地JPY | Japan Finance Manager |
| 横浜 / 川崎 | 1泊USD 95 | USD換算額またはConcurで換算された現地JPY | Japan Finance Manager |
| 大阪 / 京都 / 神戸 | 1泊USD 90 | USD換算額またはConcurで換算された現地JPY | Japan Finance Manager |
| その他日本国内 | 1泊USD 80 | USD換算額またはConcurで換算された現地JPY | Japan Finance Manager |

東京の宿泊については、例外承認が添付されていない限り、税抜客室料金が1泊USD 100以下でなければならない。客室料金が適用上限内である場合、例外承認は不要である。

## 2. ローカル証憑要件

ホテルフォリオには、ホテル名、宿泊者名、宿泊日、客室料金、税金、サービス料、合計金額が表示されていなければならない。クレジットカード控えのみでは十分な証憑とはならない。フォリオが日本語で作成されている場合、英語の予約確認は補足証憑として使用できるが、フォリオの代替にはならない。

## 3. グローバル規程との関係

業務目的、期限内提出、レポート承認、支払可否、会計配賦、重複精算禁止、個人費用と業務費用の分離など、グローバル規程の要件は引き続き適用される。
"""


def build_documents() -> list[Path]:
    DOC_DIR.mkdir(parents=True, exist_ok=True)

    md_outputs = {
        POLICY_DIR / "employee_expense_policy.md": GENERAL_POLICY_EN_MD,
        POLICY_DIR / "employee_expense_policy_ja.md": GENERAL_POLICY_JA_MD,
        POLICY_DIR / "travel_expense_manual_japan_lodging_addendum.md": JAPAN_LODGING_ADDENDUM_EN_MD,
        POLICY_DIR / "travel_expense_manual_japan_lodging_addendum_ja.md": JAPAN_LODGING_ADDENDUM_JA_V2_MD,
    }
    for path, content in md_outputs.items():
        path.write_text(content.strip() + "\n", encoding="utf-8")

    outputs = [
        (GENERAL_POLICY_EN_MD, DOC_DIR / "employee_expense_reimbursement_policy_en.docx", "en"),
        (GENERAL_POLICY_JA_MD, DOC_DIR / "employee_expense_reimbursement_policy_ja.docx", "ja"),
        (JAPAN_LODGING_ADDENDUM_EN_MD, DOC_DIR / "japan_lodging_expense_addendum_en.docx", "en"),
        (JAPAN_LODGING_ADDENDUM_JA_V2_MD, DOC_DIR / "japan_lodging_expense_addendum_ja.docx", "ja"),
    ]

    created: list[Path] = []
    for markdown, output_path, language in outputs:
        markdown_to_docx(markdown, output_path, language=language)
        created.append(output_path)
    return created


def main() -> None:
    if DOC_DIR.exists():
        shutil.rmtree(DOC_DIR)
    created = build_documents()
    for path in created:
        print(path.relative_to(ROOT).as_posix())


if __name__ == "__main__":
    main()
