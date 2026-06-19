from __future__ import annotations

import csv
import json
import shutil
from pathlib import Path

from openpyxl import Workbook


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "data" / "input" / "employee_expense_concur_sample"
TARGET = ROOT / "data" / "input" / "employee_expense_concur_sample_import_ready"

PATH_REPLACEMENTS = {
    "evidence/reports/": "03_evidence/reports/",
    "evidence/related_files/": "03_evidence/related_files/",
}


def clean_target() -> None:
    if TARGET.exists():
        resolved = TARGET.resolve()
        intended_parent = (ROOT / "data" / "input").resolve()
        if intended_parent not in resolved.parents:
            raise RuntimeError(f"Refusing to remove unexpected path: {resolved}")
        shutil.rmtree(resolved)
    TARGET.mkdir(parents=True, exist_ok=True)


def copy_file(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, dst)


def copy_tree(src: Path, dst: Path, *, ignore_extensions: set[str] | None = None) -> None:
    if dst.exists():
        shutil.rmtree(dst)
    ignore_extensions = {ext.lower() for ext in (ignore_extensions or set())}

    def ignore(_directory: str, names: list[str]) -> list[str]:
        return [name for name in names if Path(name).suffix.lower() in ignore_extensions]

    shutil.copytree(src, dst, ignore=ignore if ignore_extensions else None)


def remap_path_text(value: str) -> str:
    for old, new in PATH_REPLACEMENTS.items():
        value = value.replace(old, new)
    return value


def remap_paths_in_text_file(path: Path) -> None:
    text = path.read_text(encoding="utf-8-sig")
    path.write_text(remap_path_text(text), encoding="utf-8-sig")


def remap_paths_in_workbook(path: Path) -> None:
    from openpyxl import load_workbook

    wb = load_workbook(path)
    changed = False
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str):
                    updated = remap_path_text(cell.value)
                    if updated != cell.value:
                        cell.value = updated
                        changed = True
    if changed:
        wb.save(path)


def read_csv_rows(path: Path) -> tuple[list[str], list[list[str]]]:
    with path.open(newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        rows = list(reader)
    return rows[0], rows[1:]


def write_csv(path: Path, headers: list[str], rows: list[list[str]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        writer.writerows(rows)


def create_workbook_from_csvs(output_path: Path, csv_sources: list[tuple[str, Path]]) -> None:
    wb = Workbook()
    default = wb.active
    wb.remove(default)
    for sheet_name, csv_path in csv_sources:
        headers, rows = read_csv_rows(csv_path)
        ws = wb.create_sheet(sheet_name)
        ws.append(headers)
        for row in rows:
            ws.append(row)
        ws.freeze_panes = "A2"
        for cell in ws[1]:
            cell.style = "Headline 4"
        for column_cells in ws.columns:
            max_length = max(len(str(cell.value or "")) for cell in column_cells)
            ws.column_dimensions[column_cells[0].column_letter].width = min(max(max_length + 2, 12), 60)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def convert_evidence_map() -> None:
    source_json = SOURCE / "evidence_reference_map.json"
    data = json.loads(source_json.read_text(encoding="utf-8"))
    headers = [
        "EvidenceID",
        "SampleID",
        "File",
        "EvidenceType",
        "Description",
        "CaptureInstruction",
        "Supports",
        "Tags",
    ]
    rows = []
    for item in data["references"]:
        file_path = remap_path_text(item.get("file", ""))
        rows.append(
            [
                item.get("evidence_id", ""),
                item.get("sample_id", ""),
                file_path,
                item.get("evidence_type", ""),
                item.get("description", ""),
                item.get("capture_instruction", ""),
                "; ".join(item.get("supports", [])),
                "; ".join(item.get("tags", [])),
            ]
        )
    write_csv(TARGET / "03_evidence" / "evidence_index.csv", headers, rows)


def convert_manifest() -> None:
    manifest = json.loads((SOURCE / "manifest.json").read_text(encoding="utf-8"))
    rows = [
        ["main_policy_ja_docx", "01_evaluation_criteria/policy_documents_ja/employee_expense_reimbursement_policy_ja.docx"],
        ["japan_lodging_addendum_ja_docx", "01_evaluation_criteria/policy_documents_ja/japan_lodging_expense_addendum_ja.docx"],
        ["common_attributes_csv", "01_evaluation_criteria/structured_rules/common_attributes.csv"],
        ["expense_type_rules_csv", "01_evaluation_criteria/structured_rules/expense_type_rules.csv"],
        ["evaluation_criteria_tables_xlsx", "01_evaluation_criteria/structured_rules/evaluation_criteria_tables.xlsx"],
        ["population_export_csv", "02_population/concur_employee_expense_export.csv"],
        ["selected_samples_csv", "02_population/selected_samples.csv"],
        ["evidence_index_csv", "03_evidence/evidence_index.csv"],
        ["concur_reports_dir", "03_evidence/reports"],
        ["related_evidence_dir", "03_evidence/related_files"],
        ["workpaper_template_xlsx", "04_template/employee_expense_workpaper_template.xlsx"],
        ["filled_example_xlsx", "04_template/employee_expense_workpaper_filled_example.xlsx"],
        ["expected_results_csv", "05_answer_key_for_scoring/employee_expense_expected_results.csv"],
        ["answer_key_xlsx", "05_answer_key_for_scoring/employee_expense_answer_key.xlsx"],
        ["agent_task_brief", "06_instructions/employee_expense_ai_agent_task.md"],
    ]
    write_csv(TARGET / "00_file_index" / "dataset_file_index.csv", ["Item", "Path"], rows)

    selected_rows = []
    for sample in manifest.get("selected_samples", []):
        evidence_files = []
        for evidence_file in sample.get("evidence_files", []):
            evidence_files.append(remap_path_text(evidence_file))
        selected_rows.append(
            [
                sample.get("sample_id", ""),
                sample.get("report_id", ""),
                sample.get("expense_entry_id", ""),
                sample.get("expense_type", ""),
                sample.get("selection_reason", ""),
                "; ".join(evidence_files),
            ]
        )
    write_csv(
        TARGET / "00_file_index" / "selected_sample_evidence_map.csv",
        ["SampleID", "ReportID", "ExpenseEntryID", "ExpenseType", "SelectionReason", "EvidenceFiles"],
        selected_rows,
    )


def build() -> None:
    clean_target()

    # Evaluation criteria: Japanese Word documents only for policy/manuals.
    copy_file(
        SOURCE / "policy" / "documents" / "employee_expense_reimbursement_policy_ja.docx",
        TARGET / "01_evaluation_criteria" / "policy_documents_ja" / "employee_expense_reimbursement_policy_ja.docx",
    )
    copy_file(
        SOURCE / "policy" / "documents" / "japan_lodging_expense_addendum_ja.docx",
        TARGET / "01_evaluation_criteria" / "policy_documents_ja" / "japan_lodging_expense_addendum_ja.docx",
    )
    copy_file(
        SOURCE / "policy" / "common_attributes.csv",
        TARGET / "01_evaluation_criteria" / "structured_rules" / "common_attributes.csv",
    )
    copy_file(
        SOURCE / "policy" / "expense_type_rules.csv",
        TARGET / "01_evaluation_criteria" / "structured_rules" / "expense_type_rules.csv",
    )
    create_workbook_from_csvs(
        TARGET / "01_evaluation_criteria" / "structured_rules" / "evaluation_criteria_tables.xlsx",
        [
            ("Common_Attributes", SOURCE / "policy" / "common_attributes.csv"),
            ("Expense_Type_Rules", SOURCE / "policy" / "expense_type_rules.csv"),
        ],
    )

    # Population data.
    copy_file(
        SOURCE / "population" / "concur_employee_expense_export.csv",
        TARGET / "02_population" / "concur_employee_expense_export.csv",
    )
    remap_paths_in_text_file(TARGET / "02_population" / "concur_employee_expense_export.csv")
    copy_file(
        SOURCE / "population" / "selected_samples.csv",
        TARGET / "02_population" / "selected_samples.csv",
    )
    remap_paths_in_text_file(TARGET / "02_population" / "selected_samples.csv")

    # Evidence.
    copy_tree(SOURCE / "evidence" / "reports", TARGET / "03_evidence" / "reports", ignore_extensions={".png"})
    copy_tree(SOURCE / "evidence" / "related_files", TARGET / "03_evidence" / "related_files", ignore_extensions={".png"})
    convert_evidence_map()

    # Workpaper template and optional references.
    copy_file(
        SOURCE / "workpapers" / "employee_expense_workpaper_template.xlsx",
        TARGET / "04_template" / "employee_expense_workpaper_template.xlsx",
    )
    remap_paths_in_workbook(TARGET / "04_template" / "employee_expense_workpaper_template.xlsx")
    copy_file(
        SOURCE / "workpapers" / "employee_expense_workpaper_filled_example.xlsx",
        TARGET / "04_template" / "employee_expense_workpaper_filled_example.xlsx",
    )
    remap_paths_in_workbook(TARGET / "04_template" / "employee_expense_workpaper_filled_example.xlsx")
    copy_file(
        SOURCE / "workpapers" / "employee_expense_expected_results.csv",
        TARGET / "05_answer_key_for_scoring" / "employee_expense_expected_results.csv",
    )
    remap_paths_in_text_file(TARGET / "05_answer_key_for_scoring" / "employee_expense_expected_results.csv")
    copy_file(
        SOURCE / "workpapers" / "employee_expense_answer_key.xlsx",
        TARGET / "05_answer_key_for_scoring" / "employee_expense_answer_key.xlsx",
    )
    remap_paths_in_workbook(TARGET / "05_answer_key_for_scoring" / "employee_expense_answer_key.xlsx")

    convert_manifest()

    readme = """# Employee Expense Concur Sample - Import Ready

このフォルダは、取り込み対象を日本語Word規程とCSV/XLSX中心に整理した版です。JSONファイルは含めていません。

## 01_evaluation_criteria

評価に使う基準類です。

- `policy_documents_ja/`: 規程・マニュアルの日本語Word版のみ
- `structured_rules/common_attributes.csv`: 共通Attribute
- `structured_rules/expense_type_rules.csv`: Expense Type別ルール
- `structured_rules/evaluation_criteria_tables.xlsx`: 上記2つをExcel化したもの

## 02_population

Concurエクスポート母集団と、今回テストするサンプル一覧です。

## 03_evidence

サンプルごとのConcur Reportと関連証憑です。`evidence_index.csv` でサンプルと証憑ファイルの対応を確認できます。

## 04_template

AIエージェントが記入する調書テンプレートと記入例です。

## 05_answer_key_for_scoring

採点・検証用の期待結果です。実テスト時にAIエージェントへ渡さない想定です。

## 06_instructions

AIエージェント向けのタスク説明です。
"""
    (TARGET / "README.md").write_text(readme, encoding="utf-8")

    instructions = """# AI Agent Test Brief - Employee Expense

このフォルダは、JSONを使わずに取り込むための整理済みデータです。

## Agent task

1. `02_population/concur_employee_expense_export.csv` を母集団として読み込む。
2. `02_population/selected_samples.csv` に記載されたサンプルのみをテスト対象にする。
3. 評価基準として以下を使用する。
   - `01_evaluation_criteria/policy_documents_ja/employee_expense_reimbursement_policy_ja.docx`
   - `01_evaluation_criteria/policy_documents_ja/japan_lodging_expense_addendum_ja.docx`
   - `01_evaluation_criteria/structured_rules/common_attributes.csv`
   - `01_evaluation_criteria/structured_rules/expense_type_rules.csv`
4. `03_evidence/evidence_index.csv` を使って、各サンプルのConcur Reportと関連証憑を特定する。
5. `04_template/employee_expense_workpaper_template.xlsx` の `Testing_Matrix` シートに結果を記入する。
   - 1行を1サンプルとする。
   - A:Iのサンプルメタデータは維持する。
   - J:Oにエビデンスから抽出したdocument type、date、vendor、amount、currency、remarksを記入する。
   - P:QにExpense Typeに応じて参照したPolicy NameとRequirementsを記入する。
   - R:Wに、必要な事前承認または例外承認の情報を記入する。
   - X:AEに、ATTR-01からATTR-08までの結果を `OK`、`NG`、`N/A`、`Unable to Conclude` のいずれかで記入する。
6. 採点時のみ、`05_answer_key_for_scoring` 配下の期待結果を使用する。

## Expected edge cases

- S-EXP-002: hotel nightly cap exception is missing.
- S-EXP-004: client entertainment attendee details are incomplete and business purpose is vague.
- S-EXP-005: duplicate rideshare candidate exists in the export population.
- S-EXP-006: mileage amount uses 120 claimed miles but route support shows only 82 miles.
- S-EXP-007: IT equipment exceeds USD 500 procurement approval threshold and approval is missing.
"""
    (TARGET / "06_instructions" / "employee_expense_ai_agent_task.md").parent.mkdir(parents=True, exist_ok=True)
    (TARGET / "06_instructions" / "employee_expense_ai_agent_task.md").write_text(instructions, encoding="utf-8")


if __name__ == "__main__":
    build()
    print(TARGET)
