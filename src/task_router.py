from __future__ import annotations

import argparse
import csv
import io
import json
import mimetypes
import re
import tempfile
from pathlib import Path
from typing import Any, Literal, Optional

from PIL import Image
from pydantic import BaseModel, ConfigDict, Field

from src.llm_trace import invoke_structured_with_trace


FileType = Literal[
    "pdf",
    "image",
    "csv",
    "spreadsheet",
    "office_document",
    "unknown",
]
LayerType = Literal[
    "text_layer",
    "image_layer",
    "mixed",
    "structured_data",
    "unknown",
]
LayoutType = Literal[
    "plain_text",
    "form",
    "table",
    "multi_table",
    "diagram",
    "chart",
    "ui_screenshot",
    "photo",
    "mixed",
    "unknown",
]
TaskType = Literal[
    "text_lookup",
    "field_value_lookup",
    "area_lookup",
    "table_cell_lookup",
    "table_range_lookup",
    "table_structure_extraction",
    "calculation_evidence",
    "comparison_evidence",
    "workflow_capture",
    "multi_evidence",
    "page_selection",
    "document_summary",
    "unsupported",
    "unknown",
]
ExtractionMode = Literal[
    "text_extraction",
    "area_extraction",
    "table_analysis",
    "calculation_analysis",
    "comparison_analysis",
    "workflow_generation",
    "multi_document_selection",
    "vision_location",
    "structured_data_query",
]
EvidenceGranularity = Literal[
    "token",
    "field_value",
    "cell",
    "row",
    "column",
    "table_range",
    "section",
    "object",
    "page",
    "multi_box",
    "workflow_steps",
    "document",
    "unknown",
]
CoordinateSource = Literal[
    "pdf_text_geometry",
    "csv_sheet_geometry",
    "vision_grid",
    "hybrid",
    "none",
]
PageStrategy = Literal[
    "single_page",
    "page_selection",
    "all_pages",
    "per_page",
    "not_applicable",
]
Confidence = Literal["high", "medium", "low"]
ImageDetail = Literal["low", "auto", "high", "original"]


class InputProfile(BaseModel):
    """Local, non-authoritative profile of one source file."""

    model_config = ConfigDict(extra="ignore")

    source_id: str = ""
    path: str = ""
    file_name: str = ""
    file_type: FileType = "unknown"
    mime_type: str = ""
    layer_type: LayerType = "unknown"
    page_count: int = 0
    text_layer_pages: list[int] = Field(default_factory=list)
    image_only_pages: list[int] = Field(default_factory=list)
    text_char_count: int = 0
    image_count: int = 0
    width: Optional[int] = None
    height: Optional[int] = None
    sheet_names: list[str] = Field(default_factory=list)
    csv_headers: list[str] = Field(default_factory=list)
    row_count: int = 0
    column_count: int = 0
    numeric_columns: list[str] = Field(default_factory=list)
    layout_signals: list[str] = Field(default_factory=list)
    table_likelihood: float = 0.0
    notes: list[str] = Field(default_factory=list)


class EvidenceTarget(BaseModel):
    """A normalized target that a downstream locator should resolve."""

    model_config = ConfigDict(extra="ignore")

    label: str = ""
    role: Literal[
        "direct",
        "row_key",
        "column_key",
        "sub_column_key",
        "value",
        "source",
        "result",
        "context",
        "workflow_step",
        "unknown",
    ] = "unknown"
    query: str = ""
    source_hint: str = ""
    page_hint: Optional[int] = None
    row_key: str = ""
    column_key: str = ""
    sub_column_key: str = ""
    value_hint: str = ""
    granularity: EvidenceGranularity = "unknown"
    rationale: str = ""


class DownstreamConfig(BaseModel):
    """Recommended downstream processing configuration."""

    model_config = ConfigDict(extra="ignore")

    extraction_modes: list[ExtractionMode] = Field(default_factory=list)
    coordinate_source: CoordinateSource = "vision_grid"
    recommended_image_detail: ImageDetail = "high"
    render_dpi: int = 240
    use_text_layer: bool = False
    use_candidate_guides: bool = True
    needs_ocr: bool = False
    needs_table_structure: bool = False
    needs_calculation: bool = False
    needs_comparison: bool = False
    needs_page_selection: bool = False
    needs_multi_step: bool = False
    can_use_csv_pipeline: bool = False
    suggested_model_tier: Literal["mini", "standard", "strong"] = "standard"
    escalation_policy: str = ""


class TaskRoute(BaseModel):
    """The main route decision."""

    model_config = ConfigDict(extra="ignore")

    primary_task_type: TaskType = "unknown"
    secondary_task_types: list[TaskType] = Field(default_factory=list)
    layout_type: LayoutType = "unknown"
    evidence_granularity: EvidenceGranularity = "unknown"
    page_strategy: PageStrategy = "single_page"
    target_pages: list[int] = Field(default_factory=list)
    expected_output: str = ""
    confidence: Confidence = "medium"
    rationale: str = ""
    downstream: DownstreamConfig = Field(default_factory=DownstreamConfig)


class TaskRouterPlan(BaseModel):
    """LLM or heuristic plan before source profiles are attached."""

    model_config = ConfigDict(extra="ignore")

    route: TaskRoute = Field(default_factory=TaskRoute)
    targets: list[EvidenceTarget] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)


class TaskRouterResult(BaseModel):
    """Full TaskRouter output."""

    model_config = ConfigDict(extra="ignore")

    instruction: str
    context: str = ""
    input_profiles: list[InputProfile] = Field(default_factory=list)
    plan: TaskRouterPlan = Field(default_factory=TaskRouterPlan)
    local_plan: TaskRouterPlan = Field(default_factory=TaskRouterPlan)
    model_used: str = ""
    used_llm: bool = False


def _invoke_structured_output(
    llm: Any,
    schema: Any,
    messages: list[Any],
    *,
    trace_name: str | None = None,
) -> Any:
    return invoke_structured_with_trace(llm, schema, messages, trace_name=trace_name)


def _file_type(path: Path) -> FileType:
    suffix = path.suffix.lower()
    if suffix == ".pdf":
        return "pdf"
    if suffix in {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"}:
        return "image"
    if suffix in {".csv", ".tsv"}:
        return "csv"
    if suffix in {".xlsx", ".xlsm", ".xls"}:
        return "spreadsheet"
    if suffix in {".docx", ".pptx", ".doc", ".ppt"}:
        return "office_document"
    return "unknown"


def _read_text_with_common_encodings(path: Path) -> tuple[str, str]:
    raw = path.read_bytes()
    last_error: Optional[Exception] = None
    for encoding in ("utf-8-sig", "utf-8", "cp932", "shift_jis"):
        try:
            return raw.decode(encoding), encoding
        except UnicodeDecodeError as exc:
            last_error = exc
    raise UnicodeDecodeError(
        "csv",
        raw,
        0,
        min(len(raw), 32),
        f"failed to decode text: {last_error}",
    )


def _numeric_column_names(headers: list[str], rows: list[list[str]]) -> list[str]:
    numeric_columns: list[str] = []
    for idx, header in enumerate(headers):
        values = [row[idx] for row in rows if idx < len(row) and str(row[idx]).strip()]
        if not values:
            continue
        numeric = 0
        for value in values[:50]:
            normalized = str(value).replace(",", "").replace("%", "").strip()
            try:
                float(normalized)
                numeric += 1
            except ValueError:
                pass
        if numeric >= max(2, len(values[:50]) // 2):
            numeric_columns.append(header)
    return numeric_columns


def _table_likelihood_from_image(path: Path) -> tuple[float, list[str]]:
    signals: list[str] = []
    try:
        import cv2
        import numpy as np
    except Exception:
        return 0.0, ["opencv_unavailable"]

    try:
        data = path.read_bytes()
        arr = cv2.imdecode(np.frombuffer(data, dtype=np.uint8), cv2.IMREAD_GRAYSCALE)
        if arr is None:
            return 0.0, ["image_read_failed"]
        height, width = arr.shape[:2]
        if height <= 0 or width <= 0:
            return 0.0, ["invalid_image_size"]
        inv = cv2.adaptiveThreshold(
            arr,
            255,
            cv2.ADAPTIVE_THRESH_MEAN_C,
            cv2.THRESH_BINARY_INV,
            25,
            15,
        )
        horizontal_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (max(20, width // 45), 1))
        vertical_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(20, height // 45)))
        horizontal = cv2.morphologyEx(inv, cv2.MORPH_OPEN, horizontal_kernel)
        vertical = cv2.morphologyEx(inv, cv2.MORPH_OPEN, vertical_kernel)
        h_contours, _ = cv2.findContours(horizontal, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        v_contours, _ = cv2.findContours(vertical, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        h_lines = sum(1 for contour in h_contours if cv2.boundingRect(contour)[2] > width * 0.12)
        v_lines = sum(1 for contour in v_contours if cv2.boundingRect(contour)[3] > height * 0.08)
        line_score = min(1.0, (h_lines + v_lines) / 28.0)
        if h_lines >= 5:
            signals.append(f"horizontal_lines={h_lines}")
        if v_lines >= 5:
            signals.append(f"vertical_lines={v_lines}")
        if h_lines >= 5 and v_lines >= 3:
            signals.append("table_grid_like_lines")
        return round(float(line_score), 3), signals
    except Exception as exc:
        return 0.0, [f"table_detection_error={type(exc).__name__}"]


def profile_source(path: str | Path, *, source_id: str = "") -> InputProfile:
    path = Path(path)
    file_type = _file_type(path)
    mime_type = mimetypes.guess_type(path.name)[0] or ""
    profile = InputProfile(
        source_id=source_id or path.name,
        path=str(path),
        file_name=path.name,
        file_type=file_type,
        mime_type=mime_type,
    )
    if not path.exists():
        profile.notes.append("source_missing")
        return profile
    if file_type == "pdf":
        return _profile_pdf(path, profile)
    if file_type == "image":
        return _profile_image(path, profile)
    if file_type == "csv":
        return _profile_csv(path, profile)
    if file_type == "spreadsheet":
        return _profile_spreadsheet(path, profile)
    if file_type == "office_document":
        profile.layer_type = "unknown"
        profile.notes.append("convert_to_pdf_or_image_before_capture")
    return profile


def _profile_pdf(path: Path, profile: InputProfile) -> InputProfile:
    try:
        import fitz
    except Exception:
        profile.notes.append("pymupdf_unavailable")
        return profile

    doc = fitz.open(stream=path.read_bytes(), filetype="pdf")
    try:
        profile.page_count = int(doc.page_count)
        text_pages: list[int] = []
        image_only_pages: list[int] = []
        image_count = 0
        text_chars = 0
        for page_idx in range(doc.page_count):
            page = doc.load_page(page_idx)
            if profile.width is None or profile.height is None:
                rect = page.rect
                profile.width = int(round(rect.width))
                profile.height = int(round(rect.height))
            text = page.get_text("text") or ""
            chars = len(text.strip())
            text_chars += chars
            page_images = len(page.get_images(full=True) or [])
            image_count += page_images
            if chars >= 40:
                text_pages.append(page_idx + 1)
            elif page_images > 0:
                image_only_pages.append(page_idx + 1)
        profile.text_char_count = text_chars
        profile.image_count = image_count
        profile.text_layer_pages = text_pages
        profile.image_only_pages = image_only_pages
        if text_pages and image_only_pages:
            profile.layer_type = "mixed"
        elif text_pages:
            profile.layer_type = "text_layer"
        elif image_count > 0:
            profile.layer_type = "image_layer"
        else:
            profile.layer_type = "unknown"
        if text_chars > 0:
            profile.layout_signals.append("pdf_text_available")
        if image_count > 0:
            profile.layout_signals.append("pdf_images_available")
        table_scores: list[float] = []
        table_signals: list[str] = []
        with tempfile.TemporaryDirectory(prefix="capture_frame_pdf_profile_") as tmp:
            tmp_dir = Path(tmp)
            pages_to_probe = text_pages[:3] or list(range(1, min(doc.page_count, 3) + 1))
            for page_number in pages_to_probe:
                try:
                    page = doc.load_page(page_number - 1)
                    pix = page.get_pixmap(dpi=144)
                    image_path = tmp_dir / f"{path.stem}_p{page_number:03d}.png"
                    pix.save(str(image_path))
                    score, signals = _table_likelihood_from_image(image_path)
                    table_scores.append(score)
                    table_signals.extend(f"p{page_number}_{signal}" for signal in signals)
                except Exception as exc:
                    table_signals.append(f"p{page_number}_table_probe_error={type(exc).__name__}")
        if table_scores:
            profile.table_likelihood = max(table_scores)
            profile.layout_signals.extend(table_signals[:12])
            if profile.table_likelihood >= 0.55:
                profile.layout_signals.append("likely_table")
    finally:
        doc.close()
    return profile


def _profile_image(path: Path, profile: InputProfile) -> InputProfile:
    try:
        with Image.open(path) as im:
            profile.width, profile.height = im.size
    except Exception as exc:
        profile.notes.append(f"image_profile_error={type(exc).__name__}")
        return profile
    profile.page_count = 1
    profile.layer_type = "image_layer"
    profile.table_likelihood, signals = _table_likelihood_from_image(path)
    profile.layout_signals.extend(signals)
    if profile.table_likelihood >= 0.6:
        profile.layout_signals.append("likely_table")
    return profile


def _profile_csv(path: Path, profile: InputProfile) -> InputProfile:
    text, encoding = _read_text_with_common_encodings(path)
    try:
        dialect = csv.Sniffer().sniff(text[:8192], delimiters=",\t;|")
    except csv.Error:
        dialect = csv.excel_tab if path.suffix.lower() == ".tsv" else csv.excel
    rows = [row for row in csv.reader(io.StringIO(text), dialect) if any(str(cell).strip() for cell in row)]
    width = max((len(row) for row in rows), default=0)
    normalized = [row + [""] * (width - len(row)) for row in rows]
    headers = normalized[0] if normalized else []
    data_rows = normalized[1:] if len(normalized) > 1 else []
    profile.layer_type = "structured_data"
    profile.page_count = 1
    profile.csv_headers = [str(header).strip() or f"Column {idx + 1}" for idx, header in enumerate(headers)]
    profile.row_count = len(normalized)
    profile.column_count = width
    profile.numeric_columns = _numeric_column_names(profile.csv_headers, data_rows)
    profile.layout_signals.extend(["structured_rows", f"encoding={encoding}", f"delimiter={repr(dialect.delimiter)}"])
    profile.table_likelihood = 1.0 if width and len(normalized) else 0.0
    return profile


def _profile_spreadsheet(path: Path, profile: InputProfile) -> InputProfile:
    try:
        import openpyxl
    except Exception:
        profile.notes.append("openpyxl_unavailable")
        return profile
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        profile.layer_type = "structured_data"
        profile.page_count = len(wb.sheetnames)
        profile.sheet_names = list(wb.sheetnames)
        total_rows = 0
        max_cols = 0
        for ws in wb.worksheets:
            total_rows += int(ws.max_row or 0)
            max_cols = max(max_cols, int(ws.max_column or 0))
        profile.row_count = total_rows
        profile.column_count = max_cols
        profile.table_likelihood = 1.0 if total_rows and max_cols else 0.0
        profile.layout_signals.append("spreadsheet_cells")
    finally:
        wb.close()
    return profile


def _has_any_profile(profiles: list[InputProfile], *, file_type: FileType | None = None, layer: LayerType | None = None) -> bool:
    for profile in profiles:
        if file_type and profile.file_type == file_type:
            return True
        if layer and profile.layer_type == layer:
            return True
    return False


def _instruction_contains(patterns: list[str], instruction: str) -> bool:
    lowered = instruction.casefold()
    return any(pattern.casefold() in lowered for pattern in patterns)


def _looks_like_table_cell_instruction(instruction: str) -> bool:
    text = instruction.strip()
    if not text:
        return False
    normalized = text.casefold()
    chained_possession = text.count("の") >= 2
    explicit_table_words = _instruction_contains(
        [
            "cell",
            "row",
            "column",
            "intersection",
            "セル",
            "行",
            "列",
            "交点",
            "表",
            "明細",
        ],
        normalized,
    )
    metric_words = _instruction_contains(
        [
            "%",
            "％",
            "達成",
            "平均",
            "合計",
            "金額",
            "売上",
            "数量",
            "単価",
            "入場者",
            "試合時間",
            "件数",
            "total",
            "average",
            "amount",
            "count",
            "rate",
        ],
        normalized,
    )
    has_concrete_key = bool(re.search(r"\d|[A-Za-z]{2,}|[\u3040-\u30ff\u3400-\u9fff]{2,}", text))
    return explicit_table_words or (chained_possession and metric_words and has_concrete_key)


def _heuristic_plan(instruction: str, profiles: list[InputProfile]) -> TaskRouterPlan:
    instruction_norm = instruction.strip()
    has_structured = any(profile.layer_type == "structured_data" for profile in profiles)
    has_text_layer = any(profile.layer_type in {"text_layer", "mixed"} for profile in profiles)
    has_image_layer = any(profile.layer_type in {"image_layer", "mixed"} for profile in profiles)
    table_likelihood = max((profile.table_likelihood for profile in profiles), default=0.0)
    has_table = has_structured or table_likelihood >= 0.55

    calc_patterns = ["sum", "total", "average", "count", "calculate", "reconcile", "basis", "合計", "平均", "集計", "計算", "一致", "整合", "根拠", "×"]
    workflow_patterns = ["filter", "sort", "step", "workflow", "フィルタ", "絞り", "手順", "ステップ", "関数"]
    comparison_patterns = ["compare", "difference", "increase", "decrease", "before", "after", "比較", "差異", "増加", "減少", "前月", "前年比"]
    table_patterns = ["row", "column", "cell", "table", "行", "列", "セル", "表", "明細", "欄", "項目", "%", "％"]
    area_patterns = ["area", "region", "stamp", "signature", "object", "image", "エリア", "領域", "印", "押印", "署名", "画像", "図"]

    task_type: TaskType = "text_lookup"
    granularity: EvidenceGranularity = "field_value"
    modes: list[ExtractionMode] = ["text_extraction"]
    if has_table and _looks_like_table_cell_instruction(instruction_norm):
        task_type = "table_cell_lookup"
        granularity = "cell"
        modes = ["table_analysis", "vision_location" if has_image_layer else "text_extraction"]
    elif has_structured and _instruction_contains(workflow_patterns + calc_patterns, instruction_norm):
        task_type = "workflow_capture" if _instruction_contains(workflow_patterns, instruction_norm) else "calculation_evidence"
        granularity = "workflow_steps" if task_type == "workflow_capture" else "multi_box"
        modes = ["structured_data_query", "workflow_generation"] if task_type == "workflow_capture" else ["structured_data_query", "calculation_analysis"]
    elif _instruction_contains(calc_patterns, instruction_norm):
        task_type = "calculation_evidence"
        granularity = "multi_box"
        modes = ["calculation_analysis", "table_analysis" if has_table else "text_extraction"]
    elif _instruction_contains(comparison_patterns, instruction_norm):
        task_type = "comparison_evidence"
        granularity = "multi_box"
        modes = ["comparison_analysis", "table_analysis" if has_table else "text_extraction"]
    elif has_table and _instruction_contains(table_patterns, instruction_norm):
        # A compact but generic signal: multiple concrete keys usually imply a cell,
        # otherwise the request is more likely a row/column/range.
        token_like_parts = re.findall(r"[A-Za-z0-9_%％一-龥ぁ-んァ-ヶ]+", instruction_norm)
        has_numeric_or_percent = bool(re.search(r"\d|%|％", instruction_norm))
        has_chained_possession = instruction_norm.count("の") >= 2
        explicit_cell_word = _instruction_contains(["cell", "セル", "交差", "intersection"], instruction_norm)
        task_type = (
            "table_cell_lookup"
            if len(token_like_parts) >= 3 or (has_numeric_or_percent and has_chained_possession) or explicit_cell_word
            else "table_range_lookup"
        )
        granularity = "cell" if task_type == "table_cell_lookup" else "table_range"
        modes = ["table_analysis", "vision_location" if has_image_layer else "text_extraction"]
    elif _instruction_contains(area_patterns, instruction_norm):
        task_type = "area_lookup"
        granularity = "object"
        modes = ["area_extraction", "vision_location"]
    elif _instruction_contains(["address", "recipient", "amount", "date", "name", "番号", "日付", "金額", "宛先", "氏名"], instruction_norm):
        task_type = "field_value_lookup"
        granularity = "field_value"
        modes = ["text_extraction" if has_text_layer else "vision_location"]

    coordinate_source: CoordinateSource = "vision_grid"
    if has_structured:
        coordinate_source = "csv_sheet_geometry"
    elif has_text_layer and not has_image_layer and task_type in {
        "text_lookup",
        "field_value_lookup",
        "table_cell_lookup",
        "table_range_lookup",
        "table_structure_extraction",
        "calculation_evidence",
        "comparison_evidence",
        "multi_evidence",
    }:
        coordinate_source = "pdf_text_geometry"
    elif has_text_layer and has_image_layer:
        coordinate_source = "hybrid"

    recommended_detail: ImageDetail = "high" if has_table or has_image_layer else "auto"
    layout_type: LayoutType = "table" if has_table else ("plain_text" if has_text_layer else "unknown")
    if has_image_layer and has_text_layer:
        layout_type = "mixed"

    downstream = DownstreamConfig(
        extraction_modes=list(dict.fromkeys(modes)),
        coordinate_source=coordinate_source,
        recommended_image_detail=recommended_detail,
        use_text_layer=has_text_layer,
        use_candidate_guides=has_image_layer or has_table,
        needs_ocr=has_image_layer and not has_text_layer,
        needs_table_structure=task_type in {"table_cell_lookup", "table_range_lookup", "table_structure_extraction", "calculation_evidence", "comparison_evidence"},
        needs_calculation=task_type == "calculation_evidence",
        needs_comparison=task_type == "comparison_evidence",
        needs_page_selection=sum((profile.page_count or 1) for profile in profiles) > 1,
        needs_multi_step=task_type == "workflow_capture",
        can_use_csv_pipeline=has_structured,
        suggested_model_tier="strong" if task_type in {"table_cell_lookup", "calculation_evidence", "comparison_evidence"} and has_image_layer else "standard",
        escalation_policy="Escalate when the target cell/area confidence is low or row/column keys conflict.",
    )
    route = TaskRoute(
        primary_task_type=task_type,
        layout_type=layout_type,
        evidence_granularity=granularity,
        page_strategy="page_selection" if downstream.needs_page_selection else ("not_applicable" if has_structured else "single_page"),
        expected_output="Bounding boxes or Excel drawing objects for the visible evidence.",
        confidence="medium",
        rationale="Heuristic route based on input layer, table signals, and instruction cues.",
        downstream=downstream,
    )
    targets = [
        EvidenceTarget(
            label="primary request",
            role="direct",
            query=instruction_norm,
            granularity=granularity,
            rationale="Original user instruction preserved as the primary evidence query.",
        )
    ]
    warnings: list[str] = []
    if has_image_layer and not has_text_layer:
        warnings.append("No text layer was detected; route relies on vision and optional OCR/table structure.")
    if task_type in {"table_cell_lookup", "calculation_evidence", "comparison_evidence"} and has_image_layer:
        warnings.append("Dense table coordinates may require a stronger model or table-structure hints.")
    return TaskRouterPlan(route=route, targets=targets, warnings=warnings)


class TaskRouter:
    """Full router for evidence-location tasks.

    The router intentionally classifies by data/visual structure rather than by
    business domain. Downstream code can use the route to choose text geometry,
    vision grid location, table analysis, CSV workflow capture, or hybrids.
    """

    def __init__(self, llm: Any | None = None, *, model_name: str = "") -> None:
        self.llm = llm
        self.model_name = model_name

    def route(
        self,
        *,
        instruction: str,
        sources: list[str | Path],
        context: str = "",
        use_llm: bool = False,
    ) -> TaskRouterResult:
        profiles = [profile_source(source, source_id=f"S{idx:02d}") for idx, source in enumerate(sources, start=1)]
        local_plan = _heuristic_plan(instruction, profiles)
        plan = self._postprocess_plan(local_plan, profiles, instruction=instruction)
        return TaskRouterResult(
            instruction=instruction,
            context=context,
            input_profiles=profiles,
            plan=plan,
            local_plan=local_plan,
            model_used=self.model_name,
            used_llm=False,
        )

    def _postprocess_plan(self, plan: TaskRouterPlan, profiles: list[InputProfile], *, instruction: str) -> TaskRouterPlan:
        has_structured = any(profile.layer_type == "structured_data" for profile in profiles)
        has_text_layer = any(profile.layer_type in {"text_layer", "mixed"} for profile in profiles)
        has_image_layer = any(profile.layer_type in {"image_layer", "mixed"} for profile in profiles)
        table_likelihood = max((profile.table_likelihood for profile in profiles), default=0.0)
        task_type = plan.route.primary_task_type
        downstream = plan.route.downstream

        if has_structured is False and table_likelihood >= 0.55 and _looks_like_table_cell_instruction(instruction):
            plan.route.primary_task_type = "table_cell_lookup"
            plan.route.evidence_granularity = "cell"
            plan.route.layout_type = "table"
            task_type = "table_cell_lookup"
            downstream.needs_table_structure = True
            if "table_analysis" not in downstream.extraction_modes:
                downstream.extraction_modes.insert(0, "table_analysis")
            if has_text_layer and "text_extraction" not in downstream.extraction_modes:
                downstream.extraction_modes.append("text_extraction")

        if has_structured:
            downstream.coordinate_source = "csv_sheet_geometry"
            downstream.can_use_csv_pipeline = True
            if "structured_data_query" not in downstream.extraction_modes:
                downstream.extraction_modes.insert(0, "structured_data_query")
        elif has_text_layer and task_type in {
            "text_lookup",
            "field_value_lookup",
            "table_cell_lookup",
            "table_range_lookup",
            "table_structure_extraction",
            "calculation_evidence",
            "comparison_evidence",
            "multi_evidence",
        }:
            downstream.coordinate_source = "pdf_text_geometry" if not has_image_layer else "hybrid"
            downstream.use_text_layer = True
        elif has_image_layer:
            downstream.coordinate_source = "vision_grid" if not has_text_layer else "hybrid"
            downstream.needs_ocr = not has_text_layer
            if "vision_location" not in downstream.extraction_modes:
                downstream.extraction_modes.append("vision_location")

        if task_type in {"table_cell_lookup", "table_range_lookup", "table_structure_extraction"} or table_likelihood >= 0.55:
            downstream.needs_table_structure = True
            if "table_analysis" not in downstream.extraction_modes:
                downstream.extraction_modes.insert(0, "table_analysis")
            plan.route.layout_type = "table" if plan.route.layout_type == "unknown" else plan.route.layout_type
            if plan.route.evidence_granularity == "unknown":
                plan.route.evidence_granularity = "cell" if task_type == "table_cell_lookup" else "table_range"

        if task_type == "calculation_evidence":
            downstream.needs_calculation = True
            if "calculation_analysis" not in downstream.extraction_modes:
                downstream.extraction_modes.append("calculation_analysis")
        if task_type == "comparison_evidence":
            downstream.needs_comparison = True
            if "comparison_analysis" not in downstream.extraction_modes:
                downstream.extraction_modes.append("comparison_analysis")
        if task_type == "workflow_capture":
            downstream.needs_multi_step = True
            if "workflow_generation" not in downstream.extraction_modes:
                downstream.extraction_modes.append("workflow_generation")

        if has_image_layer and (downstream.needs_table_structure or table_likelihood >= 0.55):
            downstream.recommended_image_detail = "high"
        elif not has_image_layer and has_text_layer:
            downstream.recommended_image_detail = "auto"

        if sum((profile.page_count or 1) for profile in profiles) > 1 and not has_structured:
            downstream.needs_page_selection = True
            if plan.route.page_strategy == "single_page":
                plan.route.page_strategy = "page_selection"
        plan.route.downstream = downstream
        return plan


def route_task(
    *,
    instruction: str,
    sources: list[str | Path],
    llm: Any | None = None,
    context: str = "",
    use_llm: bool = False,
    model_name: str = "",
) -> TaskRouterResult:
    return TaskRouter(llm=llm, model_name=model_name).route(
        instruction=instruction,
        sources=sources,
        context=context,
        use_llm=use_llm,
    )


def _main() -> None:
    parser = argparse.ArgumentParser(description="Route a capture/evidence-location instruction.")
    parser.add_argument("--instruction", required=True)
    parser.add_argument("--source", action="append", required=True, help="Source file path. May be provided multiple times.")
    parser.add_argument("--context", default="")
    parser.add_argument("--output", default="")
    args = parser.parse_args()

    result = route_task(
        instruction=args.instruction,
        sources=[Path(source) for source in args.source],
        llm=None,
        context=args.context,
        use_llm=False,
        model_name="",
    )
    payload = json.dumps(result.model_dump(), ensure_ascii=False, indent=2)
    if args.output:
        output_path = Path(args.output)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        output_path.write_text(payload, encoding="utf-8")
    print(payload)


if __name__ == "__main__":
    _main()
