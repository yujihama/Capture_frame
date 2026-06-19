from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import time
import unicodedata
import uuid
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Any, Optional

import openpyxl
from langchain_core.messages import HumanMessage, SystemMessage
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pydantic import BaseModel, ConfigDict, Field

from src.capture_poc import (
    _add_annotation_capture_sheets_to_workbook,
    _add_csv_capture_sheets_to_workbook,
    _add_sheet_shapes_to_excel,
    _annotation_display_text,
    _estimate_textbox_rows,
    _pixel_y_to_excel_row,
)
from src.llm_trace import LLMTraceCollector, get_current_llm_trace, reset_current_llm_trace, set_current_llm_trace
from src.task_router import _invoke_structured_output, route_task
from src.utils import build_llm
from src.vision_target_probe import (
    DEFAULT_REFINEMENT_MODES,
    _expand_capture_sources,
    _join_item_instructions,
    _normalize_instruction_value,
    _json_dump,
    annotate_source_with_vision_targets,
    capture_entries_from_vision_result,
    re_safe,
    resolve_instructions_for_item,
)


SUPPORTED_CAPTURE_SUFFIXES = {".pdf", ".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff", ".csv", ".tsv"}
EMU_PER_PX = 9525

COLOR_DARK_GREEN = "0B3D2E"
COLOR_GREEN = "1F5E49"
COLOR_HEADER_GREEN = "D9E8DF"
COLOR_PALE_GREEN = "F3F8F5"
COLOR_OK_FILL = "DCEFE2"
COLOR_NG_FILL = "F4D6CF"
COLOR_FOLLOW_FILL = "FFF0C2"
COLOR_NA_FILL = "E8ECE8"
COLOR_GRID = "B7CDBF"
COLOR_TEXT = "183127"
COLOR_LINK = "146C43"


class AuditEvidenceReference(BaseModel):
    """Flexible evidence reference from the upstream agent."""

    model_config = ConfigDict(extra="allow")

    evidence_id: str = ""
    file: str = ""
    locator: dict[str, Any] = Field(default_factory=dict)
    description: str = ""
    capture_instruction: str = ""
    supports: list[str] = Field(default_factory=list)
    tags: list[str] = Field(default_factory=list)
    priority: str = ""


class AuditStoryBlock(BaseModel):
    """Narrative block. Role and tags are intentionally free-form."""

    model_config = ConfigDict(extra="allow")

    id: str = ""
    title: str = ""
    body: str = ""
    role: str = ""
    tags: list[str] = Field(default_factory=list)
    evidence_ids: list[str] = Field(default_factory=list)
    children: list["AuditStoryBlock"] = Field(default_factory=list)
    importance: str = "medium"
    tone: str = ""
    warning: str = ""
    layout_hint: dict[str, Any] = Field(default_factory=dict)


class AuditStoryPlan(BaseModel):
    """Story-first workpaper plan. It is a graph-like outline, not a fixed template."""

    model_config = ConfigDict(extra="allow")

    title: str = "監査調書"
    subtitle: str = ""
    narrative_summary: str = ""
    layout_intent: str = ""
    blocks: list[AuditStoryBlock] = Field(default_factory=list)
    evidence: list[AuditEvidenceReference] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)
    original_result_summary: str = ""
    original_evidence_detail: str = ""


class AuditStoryBlockDraft(BaseModel):
    id: str = ""
    title: str = ""
    body: str = ""
    role: str = ""
    tags: list[str] = Field(default_factory=list)
    evidence_ids: list[str] = Field(default_factory=list)
    children: list["AuditStoryBlockDraft"] = Field(default_factory=list)
    importance: str = "medium"
    tone: str = ""
    warning: str = ""
    layout_hint: str = ""


class AuditStoryPlanDraft(BaseModel):
    title: str = "監査調書"
    subtitle: str = ""
    narrative_summary: str = ""
    layout_intent: str = ""
    blocks: list[AuditStoryBlockDraft] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)


class WorkpaperWarning(BaseModel):
    severity: str = "info"
    code: str = ""
    message: str = ""
    evidence_id: str = ""
    file: str = ""


class WorkpaperEvaluationResult(BaseModel):
    overall_status: str = ""
    overall_conclusion: str = ""
    evaluation_scope: str = ""
    primary_evidence_ids: list[str] = Field(default_factory=list)
    additional_confirmation: str = ""


class WorkpaperFinding(BaseModel):
    id: str = ""
    category: str = ""
    severity: str = "info"
    finding: str = ""
    impact: str = ""
    recommended_action: str = ""
    source_excerpt: str = ""
    evidence_ids: list[str] = Field(default_factory=list)
    detail_id: str = ""


class WorkpaperMatrixRow(BaseModel):
    id: str = ""
    evaluation_target: str = ""
    viewpoint: str = ""
    result: str = ""
    rationale: str = ""
    evidence_ids: list[str] = Field(default_factory=list)
    finding_ids: list[str] = Field(default_factory=list)
    detail_id: str = ""


class WorkpaperDetailSection(BaseModel):
    id: str = ""
    title: str = ""
    split_axis: str = ""
    evaluation_target: str = ""
    viewpoint: str = ""
    result: str = ""
    judgment_reason: str = ""
    confirmed_points: list[str] = Field(default_factory=list)
    unconfirmed_points: list[str] = Field(default_factory=list)
    evidence_ids: list[str] = Field(default_factory=list)
    finding_ids: list[str] = Field(default_factory=list)


class AuditWorkpaperViewPlan(BaseModel):
    title: str = "監査調書"
    subtitle: str = ""
    scope_label: str = ""
    evaluation_targets: list[str] = Field(default_factory=list)
    evaluation_result: WorkpaperEvaluationResult = Field(default_factory=WorkpaperEvaluationResult)
    findings: list[WorkpaperFinding] = Field(default_factory=list)
    matrix_rows: list[WorkpaperMatrixRow] = Field(default_factory=list)
    notes: list[str] = Field(default_factory=list)
    detail_sections: list[WorkpaperDetailSection] = Field(default_factory=list)


class WorkpaperReviewIssue(BaseModel):
    code: str = ""
    severity: str = "info"
    message: str = ""


class WorkpaperConsistencyReview(BaseModel):
    needs_revision: bool = False
    issues: list[WorkpaperReviewIssue] = Field(default_factory=list)
    revised_view_plan: AuditWorkpaperViewPlan | None = None


def _is_summary_matrix_viewpoint(viewpoint: str) -> bool:
    text = unicodedata.normalize("NFKC", str(viewpoint or "")).strip().lower()
    normalized = re.sub(r"[\s　:：/／\\\-_・,，.。()\[\]（）【】「」『』]+", "", text)
    summary_labels = {
        "総括評価",
        "総合評価",
        "総評",
        "総括結果",
        "総合結果",
        "総括判定",
        "総合判定",
        "最終評価",
        "最終判定",
        "最終結果",
        "overallresult",
        "overallstatus",
        "overallconclusion",
        "overallassessment",
        "summary",
        "finalresult",
        "finalassessment",
        "finalconclusion",
    }
    return normalized in summary_labels


def _remove_summary_matrix_viewpoints(view_plan: AuditWorkpaperViewPlan) -> None:
    view_plan.matrix_rows = [
        row for row in view_plan.matrix_rows if not _is_summary_matrix_viewpoint(row.viewpoint)
    ]


def _runtime_now_iso() -> str:
    return time.strftime("%Y-%m-%dT%H:%M:%S%z")


def _begin_timing_step(name: str, **metadata: Any) -> tuple[dict[str, Any], float]:
    step = {
        "name": name,
        "started_at": _runtime_now_iso(),
        **{key: value for key, value in metadata.items() if value is not None},
    }
    return step, time.perf_counter()


def _finish_timing_step(
    timing_steps: list[dict[str, Any]] | None,
    step: dict[str, Any],
    started_perf: float,
    **metadata: Any,
) -> None:
    step.update({key: value for key, value in metadata.items() if value is not None})
    step["finished_at"] = _runtime_now_iso()
    step["elapsed_ms"] = int(round((time.perf_counter() - started_perf) * 1000))
    if timing_steps is not None:
        timing_steps.append(step)


def _timings_payload(
    *,
    run_id: str,
    started_at: str,
    started_perf: float,
    timing_steps: list[dict[str, Any]],
) -> dict[str, Any]:
    return {
        "run_id": run_id,
        "started_at": started_at,
        "finished_at": _runtime_now_iso(),
        "elapsed_ms": int(round((time.perf_counter() - started_perf) * 1000)),
        "steps": timing_steps,
    }


def _coerce_json(value: str | dict[str, Any] | list[Any] | None) -> Any:
    if value is None:
        return {}
    if isinstance(value, (dict, list)):
        return value
    text = str(value or "").strip()
    if not text:
        return {}
    if text.startswith("{") or text.startswith("["):
        return json.loads(text)
    path = Path(text)
    if path.exists():
        return json.loads(path.read_text(encoding="utf-8"))
    return json.loads(text)


def _first_present(payload: dict[str, Any], keys: list[str]) -> Any:
    for key in keys:
        value = payload.get(key)
        if value not in (None, ""):
            return value
    return None


def _normalize_reference_payload(reference_payload: Any) -> list[AuditEvidenceReference]:
    """Accept a structured reference list or an instruction-map-like object."""
    if isinstance(reference_payload, dict) and isinstance(reference_payload.get("references"), list):
        raw_refs = reference_payload.get("references") or []
    elif isinstance(reference_payload, dict) and isinstance(reference_payload.get("evidence"), list):
        raw_refs = reference_payload.get("evidence") or []
    elif isinstance(reference_payload, list):
        raw_refs = reference_payload
    elif isinstance(reference_payload, dict):
        raw_refs = []
        for file_key, value in reference_payload.items():
            instructions = _normalize_instruction_value(value)
            if not instructions and isinstance(value, dict):
                instructions = _normalize_instruction_value(
                    value.get("capture_instruction") or value.get("description") or value.get("instruction")
                )
            if not instructions:
                instructions = [str(value)]
            for idx, instruction in enumerate(instructions, start=1):
                raw_refs.append(
                    {
                        "file": file_key,
                        "description": instruction,
                        "capture_instruction": instruction,
                        "evidence_id": f"E-{len(raw_refs) + 1:03d}",
                    }
                )
    else:
        raw_refs = []

    refs: list[AuditEvidenceReference] = []
    for idx, item in enumerate(raw_refs, start=1):
        if isinstance(item, str):
            raw = {"description": item, "capture_instruction": item}
        elif isinstance(item, dict):
            raw = dict(item)
        else:
            raw = {"description": str(item), "capture_instruction": str(item)}

        locator = dict(raw.get("locator") or {})
        for key in ("page", "sheet", "range", "cell", "row", "column", "query"):
            if key in raw and key not in locator:
                locator[key] = raw[key]
        evidence_id = str(
            _first_present(raw, ["evidence_id", "id", "ref_id", "reference_id", "key"])
            or f"E-{idx:03d}"
        ).strip()
        file_name = str(_first_present(raw, ["file", "source", "path", "filename", "document"]) or "").strip()
        description = str(_first_present(raw, ["description", "summary", "what_it_supports", "reason"]) or "").strip()
        capture_instruction = str(
            _first_present(raw, ["capture_instruction", "instruction", "query", "target"]) or description
        ).strip()
        if not description:
            description = capture_instruction
        refs.append(
            AuditEvidenceReference(
                **{
                    **raw,
                    "evidence_id": evidence_id,
                    "file": file_name,
                    "locator": locator,
                    "description": description,
                    "capture_instruction": capture_instruction,
                    "supports": [str(v) for v in raw.get("supports") or raw.get("supporting_blocks") or []],
                    "tags": [str(v) for v in raw.get("tags") or []],
                    "priority": str(raw.get("priority") or ""),
                }
            )
        )
    return refs


def load_audit_references(reference_json: str | dict[str, Any] | list[Any] | None) -> list[AuditEvidenceReference]:
    return _normalize_reference_payload(_coerce_json(reference_json))


def _reference_key(ref: AuditEvidenceReference) -> str:
    file_name = Path(ref.file).name if ref.file else ref.file
    page = ref.locator.get("page")
    if page not in (None, ""):
        try:
            return f"{file_name}#page={int(page)}"
        except (TypeError, ValueError):
            return f"{file_name}#page={page}"
    return file_name


def build_instruction_map_from_references(refs: list[AuditEvidenceReference]) -> dict[str, list[str]]:
    instruction_map: dict[str, list[str]] = {}
    for ref in refs:
        if not ref.file:
            continue
        instruction = ref.capture_instruction or ref.description
        if not instruction:
            continue
        text = f"{ref.evidence_id}: {instruction}"
        key = _reference_key(ref)
        instruction_map.setdefault(key, []).append(text)
        bare_key = Path(ref.file).name
        if bare_key != key and bare_key not in instruction_map:
            instruction_map.setdefault(bare_key, [])
    return {key: value for key, value in instruction_map.items() if value}


def _file_profiles_for_prompt(source_paths: list[Path]) -> list[dict[str, Any]]:
    profiles = []
    for path in source_paths:
        profiles.append(
            {
                "file": path.name,
                "suffix": path.suffix.lower(),
                "exists": path.exists(),
                "size_bytes": path.stat().st_size if path.exists() else 0,
            }
        )
    return profiles


def _fallback_story_plan(
    *,
    result_summary: str,
    evidence_detail: str,
    refs: list[AuditEvidenceReference],
    warnings: list[str] | None = None,
) -> AuditStoryPlan:
    blocks: list[AuditStoryBlock] = []
    if result_summary.strip():
        blocks.append(
            AuditStoryBlock(
                id="B-001",
                title="評価結果の要約",
                body=result_summary.strip(),
                role="summary",
                tags=["result_summary"],
                evidence_ids=[ref.evidence_id for ref in refs[:4]],
                importance="high",
                layout_hint={"placement": "lead"},
            )
        )
    if evidence_detail.strip():
        blocks.append(
            AuditStoryBlock(
                id="B-002",
                title="根拠詳細から読む確認過程",
                body=evidence_detail.strip(),
                role="evidence_narrative",
                tags=["evidence_detail"],
                evidence_ids=[ref.evidence_id for ref in refs],
                importance="medium",
                layout_hint={"placement": "body"},
            )
        )
    for idx, ref in enumerate(refs, start=1):
        blocks.append(
            AuditStoryBlock(
                id=f"B-E{idx:03d}",
                title=ref.description or ref.evidence_id,
                body=ref.capture_instruction or ref.description,
                role="linked evidence",
                tags=ref.tags,
                evidence_ids=[ref.evidence_id],
                importance=ref.priority or "medium",
                layout_hint={"placement": "evidence_card"},
            )
        )
    return AuditStoryPlan(
        title="監査調書",
        subtitle="上流評価結果から自動構成",
        narrative_summary=result_summary.strip() or evidence_detail.strip(),
        layout_intent="入力された長文を保持しながら、根拠リンクを中心に確認結果の流れを構成する。",
        blocks=blocks,
        evidence=refs,
        warnings=warnings or [],
        original_result_summary=result_summary,
        original_evidence_detail=evidence_detail,
    )


def _draft_block_to_story(block: AuditStoryBlockDraft) -> AuditStoryBlock:
    return AuditStoryBlock(
        id=block.id,
        title=block.title,
        body=block.body,
        role=block.role,
        tags=list(block.tags),
        evidence_ids=list(block.evidence_ids),
        children=[_draft_block_to_story(child) for child in block.children],
        importance=block.importance,
        tone=block.tone,
        warning=block.warning,
        layout_hint={"note": block.layout_hint} if block.layout_hint else {},
    )


def build_audit_story_plan(
    *,
    llm: Any | None,
    result_summary: str,
    evidence_detail: str,
    refs: list[AuditEvidenceReference],
    source_paths: list[Path],
) -> AuditStoryPlan:
    """Ask the model to design a story graph. Fallback keeps the original long text intact."""
    if llm is None:
        return _fallback_story_plan(result_summary=result_summary, evidence_detail=evidence_detail, refs=refs)

    system = SystemMessage(
        content=(
            "You design audit workpaper narratives from upstream agent output. "
            "This is a workpaper drafting task, not a second audit evaluation. "
            "Do not add professional judgments, risks, exceptions, missing procedures, or recommended actions that are not explicitly stated in the input. "
            "Do not force the content into a fixed procedure/result/evidence template. "
            "Keep roles and tags free-form, preserve long-form nuance, and build a story graph that helps a reviewer understand "
            "what the upstream result concluded, which stated claims are supported, which evidence belongs to each claim, and which limitations were explicitly stated. "
            "Use the supplied evidence IDs exactly when linking evidence."
            "Write titles, block titles, bodies, tags, and warnings in the primary language of the input text. "
            "If the input is Japanese, use Japanese except for file names, IDs, and literal source values. "
            "Warnings must be copied or faithfully condensed from limitations explicitly written in the input; do not infer weak evidence, missing support, or positive confirmations such as that files exist."
        )
    )
    human_payload = {
        "result_summary": result_summary,
        "evidence_detail": evidence_detail,
        "references": [ref.model_dump(mode="json") for ref in refs],
        "source_files": _file_profiles_for_prompt(source_paths),
        "renderer_contract": {
            "blocks": "Use any number of narrative blocks. Role/tag/layout_hint are free-form.",
            "evidence_ids": "Link each block to the evidence IDs that support it.",
            "warnings": "Only include limitations or caveats explicitly stated in result_summary or evidence_detail. Leave empty if none are explicitly stated.",
            "layout_intent": "Describe the story layout that fits the content, e.g. narrative, comparison, timeline, exception-focused, or another natural phrase.",
        },
    }
    human = HumanMessage(
        content=(
            "Create a flexible story plan for an Excel audit workpaper. "
            "Avoid a rigid template; choose the structure that best fits this input.\n\n"
            f"{json.dumps(human_payload, ensure_ascii=False, indent=2)}"
        )
    )
    try:
        raw = _invoke_structured_output(llm, AuditStoryPlanDraft, [system, human], trace_name="audit_story_plan")
        if isinstance(raw, BaseModel):
            draft = AuditStoryPlanDraft.model_validate(raw.model_dump())
        elif isinstance(raw, dict):
            draft = AuditStoryPlanDraft.model_validate(raw)
        else:
            draft = AuditStoryPlanDraft.model_validate(json.loads(str(raw)))
        source_text = _source_text_from_parts(result_summary=result_summary, evidence_detail=evidence_detail, refs=refs)
        plan = AuditStoryPlan(
            title=draft.title,
            subtitle=draft.subtitle,
            narrative_summary=draft.narrative_summary,
            layout_intent=draft.layout_intent,
            blocks=[_draft_block_to_story(block) for block in draft.blocks],
            evidence=refs,
            warnings=[warning for warning in draft.warnings if _is_explicitly_in_source(source_text, warning)],
        )
    except Exception as exc:
        plan = _fallback_story_plan(
            result_summary=result_summary,
            evidence_detail=evidence_detail,
            refs=refs,
            warnings=[f"story_plan_fallback: {type(exc).__name__}: {exc}"],
        )

    evidence_by_id = {ref.evidence_id: ref for ref in refs}
    merged_evidence: list[AuditEvidenceReference] = []
    seen: set[str] = set()
    for ref in plan.evidence:
        if ref.evidence_id in evidence_by_id:
            base = evidence_by_id[ref.evidence_id]
            merged_evidence.append(
                AuditEvidenceReference(
                    **{
                        **base.model_dump(),
                        **{k: v for k, v in ref.model_dump().items() if v not in ("", [], {})},
                    }
                )
            )
            seen.add(ref.evidence_id)
        elif ref.evidence_id:
            merged_evidence.append(ref)
            seen.add(ref.evidence_id)
    for ref in refs:
        if ref.evidence_id not in seen:
            merged_evidence.append(ref)
    plan.evidence = merged_evidence
    plan.original_result_summary = result_summary
    plan.original_evidence_detail = evidence_detail
    return plan


def _fallback_workpaper_view_plan(
    *,
    story_plan: AuditStoryPlan,
    warnings: list[WorkpaperWarning],
) -> AuditWorkpaperViewPlan:
    refs = story_plan.evidence
    evidence_ids = [ref.evidence_id for ref in refs if ref.evidence_id]
    matrix_rows: list[WorkpaperMatrixRow] = []
    detail_sections: list[WorkpaperDetailSection] = []
    for idx, ref in enumerate(refs, start=1):
        detail_id = f"D-{idx:03d}"
        target = ref.description or ref.evidence_id or f"評価対象{idx}"
        viewpoint = ", ".join(ref.tags) if ref.tags else (ref.capture_instruction or ref.description or "根拠確認")
        matrix_rows.append(
            WorkpaperMatrixRow(
                id=f"M-{idx:03d}",
                evaluation_target=target,
                viewpoint=_short_text(viewpoint, 80),
                result="",
                rationale=ref.capture_instruction or ref.description,
                evidence_ids=[ref.evidence_id] if ref.evidence_id else [],
                detail_id=detail_id,
            )
        )
        detail_sections.append(
            WorkpaperDetailSection(
                id=detail_id,
                title=target,
                split_axis="evidence",
                evaluation_target=target,
                viewpoint=_short_text(viewpoint, 80),
                result="",
                judgment_reason=ref.capture_instruction or ref.description,
                confirmed_points=[ref.description or ref.capture_instruction],
                unconfirmed_points=[],
                evidence_ids=[ref.evidence_id] if ref.evidence_id else [],
            )
        )
    return AuditWorkpaperViewPlan(
        title=story_plan.title or "監査調書",
        subtitle=story_plan.subtitle or "評価結果と根拠の一覧",
        evaluation_result=WorkpaperEvaluationResult(
            overall_status="",
            overall_conclusion=story_plan.narrative_summary or story_plan.original_result_summary,
            evaluation_scope=story_plan.original_evidence_detail,
            primary_evidence_ids=evidence_ids[:8],
            additional_confirmation="",
        ),
        findings=[],
        matrix_rows=matrix_rows,
        notes=[],
        detail_sections=detail_sections,
    )


def _validate_workpaper_view_plan(
    view_plan: AuditWorkpaperViewPlan,
    *,
    story_plan: AuditStoryPlan,
    warnings: list[WorkpaperWarning],
) -> AuditWorkpaperViewPlan:
    valid_ids = {ref.evidence_id for ref in story_plan.evidence if ref.evidence_id}
    if not view_plan.title:
        view_plan.title = story_plan.title or "監査調書"
    if not view_plan.subtitle:
        view_plan.subtitle = story_plan.subtitle or "評価結果と根拠の一覧"
    if not view_plan.scope_label:
        view_plan.scope_label = story_plan.title or view_plan.title or ""
    if not view_plan.evaluation_result.overall_conclusion:
        view_plan.evaluation_result.overall_conclusion = (
            story_plan.narrative_summary or story_plan.original_result_summary or story_plan.original_evidence_detail
        )
    if not view_plan.evaluation_result.primary_evidence_ids:
        view_plan.evaluation_result.primary_evidence_ids = [ref.evidence_id for ref in story_plan.evidence if ref.evidence_id]
    view_plan.evaluation_result.primary_evidence_ids = [
        evidence_id for evidence_id in view_plan.evaluation_result.primary_evidence_ids if evidence_id in valid_ids
    ]
    view_plan.notes = [
        note
        for note in view_plan.notes
        if note and "source_files" not in note and "ファイルの存在" not in note and "存在は確認" not in note
    ]
    view_plan.evaluation_targets = _clean_unique_texts(view_plan.evaluation_targets)

    for idx, finding in enumerate(view_plan.findings, start=1):
        if not finding.id:
            finding.id = f"F-{idx:03d}"
        finding.evidence_ids = [evidence_id for evidence_id in finding.evidence_ids if evidence_id in valid_ids]

    detail_ids: set[str] = set()
    for idx, detail in enumerate(view_plan.detail_sections, start=1):
        if not detail.id:
            detail.id = f"D-{idx:03d}"
        detail_ids.add(detail.id)
        if not detail.title:
            detail.title = detail.evaluation_target or detail.viewpoint or detail.id
        detail.evidence_ids = [evidence_id for evidence_id in detail.evidence_ids if evidence_id in valid_ids]

    for idx, row in enumerate(view_plan.matrix_rows, start=1):
        if not row.id:
            row.id = f"M-{idx:03d}"
        row.evidence_ids = [evidence_id for evidence_id in row.evidence_ids if evidence_id in valid_ids]
        if row.detail_id and row.detail_id not in detail_ids:
            row.detail_id = ""

    if not view_plan.matrix_rows:
        fallback = _fallback_workpaper_view_plan(story_plan=story_plan, warnings=warnings)
        view_plan.matrix_rows = fallback.matrix_rows

    _filter_input_grounded_view_plan(view_plan, story_plan)
    _remove_summary_matrix_viewpoints(view_plan)
    inferred_targets = _infer_canonical_evaluation_targets(story_plan)
    row_targets = _clean_unique_texts([row.evaluation_target for row in view_plan.matrix_rows if row.evaluation_target])
    if not view_plan.evaluation_targets:
        view_plan.evaluation_targets = inferred_targets or row_targets
    else:
        view_plan.evaluation_targets = _clean_unique_texts(view_plan.evaluation_targets)
    if len(view_plan.evaluation_targets) == 1:
        for row in view_plan.matrix_rows:
            if not str(row.evaluation_target or "").strip():
                row.evaluation_target = view_plan.evaluation_targets[0]
        for detail in view_plan.detail_sections:
            if not str(detail.evaluation_target or "").strip():
                detail.evaluation_target = view_plan.evaluation_targets[0]
    for row in view_plan.matrix_rows:
        row.detail_id = ""
    view_plan.detail_sections = []
    return view_plan


def _workpaper_review_signals(view_plan: AuditWorkpaperViewPlan) -> list[dict[str, Any]]:
    """Return lightweight review prompts. These are hints, not automatic corrections."""
    signals: list[dict[str, Any]] = []
    matrix_rows = view_plan.matrix_rows or []
    row_targets = [str(row.evaluation_target or "").strip() for row in matrix_rows if str(row.evaluation_target or "").strip()]
    unique_targets = _clean_unique_texts(row_targets)
    target_like_viewpoints = [
        row.viewpoint
        for row in matrix_rows
        if re.search(r"\bS\d{2,}\b|\b[A-Z][A-Z0-9]{1,10}-\d{4}-\d{3,}\b", str(row.viewpoint or ""))
    ]
    if len(unique_targets) == 1 and len(target_like_viewpoints) >= 2:
        signals.append(
            {
                "code": "single_target_with_target_like_viewpoints",
                "severity": "warning",
                "message": (
                    "All matrix rows have the same evaluation_target, but viewpoints contain sample or business IDs. "
                    "Review whether those IDs should be evaluation targets and the remaining text should be viewpoints."
                ),
                "target_count": len(unique_targets),
                "target_like_viewpoint_count": len(target_like_viewpoints),
            }
        )
    summary_viewpoints = [
        {"id": row.id, "evaluation_target": row.evaluation_target, "viewpoint": row.viewpoint}
        for row in matrix_rows
        if _is_summary_matrix_viewpoint(row.viewpoint)
    ]
    if summary_viewpoints:
        signals.append(
            {
                "code": "summary_like_viewpoint_rows",
                "severity": "warning",
                "message": (
                    "Overall or summary results should not be emitted as matrix viewpoints. "
                    "Keep them in evaluation_result or narrative summary, and leave the matrix for substantive check viewpoints."
                ),
                "rows": summary_viewpoints,
            }
        )
    if not view_plan.findings:
        ng_rows = [
            {
                "id": row.id,
                "evaluation_target": row.evaluation_target,
                "viewpoint": row.viewpoint,
                "result": row.result,
            }
            for row in matrix_rows
            if _display_result_status(row.result, row.rationale) == "NG"
        ]
        if ng_rows:
            signals.append(
                {
                    "code": "ng_rows_without_findings",
                    "severity": "warning",
                    "message": (
                        "The matrix contains NG-like upstream results, but findings is empty. "
                        "Review whether the input explicitly states a finding, deficiency, exception, issue, or inconsistency."
                    ),
                    "ng_rows": ng_rows[:20],
                    "ng_row_count": len(ng_rows),
                }
            )
    rows_without_evidence = [
        {"id": row.id, "evaluation_target": row.evaluation_target, "viewpoint": row.viewpoint}
        for row in matrix_rows
        if not row.evidence_ids
    ]
    if rows_without_evidence:
        signals.append(
            {
                "code": "matrix_rows_without_evidence",
                "severity": "info",
                "message": "Some matrix rows do not have evidence IDs. Review traceability.",
                "rows": rows_without_evidence[:20],
                "row_count": len(rows_without_evidence),
            }
        )
    return signals


def review_audit_workpaper_view_plan(
    *,
    llm: Any | None,
    story_plan: AuditStoryPlan,
    refs: list[AuditEvidenceReference],
    candidate_view_plan: AuditWorkpaperViewPlan,
    review_output_path: Path | None = None,
    timing_steps: list[dict[str, Any]] | None = None,
) -> AuditWorkpaperViewPlan:
    if llm is None:
        return candidate_view_plan

    step, started = _begin_timing_step("audit_workpaper_view_plan_review")
    source_text = _input_source_text(story_plan)
    review_signals = _workpaper_review_signals(candidate_view_plan)
    system = SystemMessage(
        content=(
            "You are a consistency reviewer for an audit workpaper view plan. "
            "This is not a second audit evaluation. Review whether the generated workpaper structure faithfully represents the upstream input. "
            "If the candidate is already faithful, set needs_revision=false and leave revised_view_plan empty. "
            "If it is not faithful, set needs_revision=true and return a complete revised_view_plan. "
            "Use only result_summary, evidence_detail, and supplied references as sources. Do not add findings, impacts, actions, risks, or conclusions that are not grounded in the input. "
            "Treat scope_label as the overall population or engagement scope. Treat evaluation_targets as the concrete objects that carry evaluation results, such as samples, transactions, invoices, documents, or applications. "
            "When the input contains multiple samples or IDs with separate results, put those objects in evaluation_targets and in each matrix row's evaluation_target. Put substantive check perspectives such as CSV reconciliation, approval, amount agreement, or criteria satisfaction in viewpoint. "
            "Do not put overall, summary, final, 総括評価, 総合評価, 総評, or equivalent target-level conclusions in matrix row viewpoints; keep those conclusions in evaluation_result or the narrative summary. "
            "If the input explicitly says a result is a deficiency, exception, issue, inconsistency, mismatch, problem, or uses equivalent wording such as 不備あり or 不一致, it may be a finding even when the exact word 発見事項 is not used. "
            "If the input says 判断できない, 判読不能, evidence is insufficient, or a conclusion cannot be made, treat it as a limitation or note, not as a finding unless the input itself labels it as a finding or exception. "
            "For every finding, use source_excerpt as an exact phrase or sentence copied from the input. Leave impact and recommended_action blank unless explicitly written in the input. "
            "For every substantive matrix row, preserve evidence_ids and keep the result faithful to the upstream wording."
        )
    )
    human_payload = {
        "result_summary": story_plan.original_result_summary,
        "evidence_detail": story_plan.original_evidence_detail,
        "candidate_view_plan": candidate_view_plan.model_dump(mode="json"),
        "references": [ref.model_dump(mode="json") for ref in refs],
        "automatic_review_signals": review_signals,
        "source_grounding_note": "Automatic review signals are hints only. Revise only when the input text supports the revision.",
    }
    human = HumanMessage(
        content=(
            "Review the candidate audit workpaper view plan and return a consistency review. "
            "If you revise, return the full revised_view_plan object, not a patch.\n\n"
            f"{json.dumps(human_payload, ensure_ascii=False, indent=2)}"
        )
    )
    review_payload: dict[str, Any]
    try:
        raw = _invoke_structured_output(
            llm,
            WorkpaperConsistencyReview,
            [system, human],
            trace_name="audit_workpaper_view_plan_review",
        )
        if isinstance(raw, WorkpaperConsistencyReview):
            review = raw
        elif isinstance(raw, BaseModel):
            review = WorkpaperConsistencyReview.model_validate(raw.model_dump())
        elif isinstance(raw, dict):
            review = WorkpaperConsistencyReview.model_validate(raw)
        else:
            review = WorkpaperConsistencyReview.model_validate(json.loads(str(raw)))
        review_payload = review.model_dump(mode="json")
        selected = review.revised_view_plan if review.needs_revision and review.revised_view_plan is not None else candidate_view_plan
        review_payload["selected"] = "revised_view_plan" if selected is not candidate_view_plan else "candidate_view_plan"
        if review_output_path:
            _json_dump(review_output_path, review_payload)
        _finish_timing_step(
            timing_steps,
            step,
            started,
            success=True,
            needs_revision=review.needs_revision,
            issue_count=len(review.issues),
            signal_count=len(review_signals),
        )
        return selected
    except Exception as exc:
        review_payload = {
            "needs_revision": False,
            "issues": [
                {
                    "code": "review_fallback",
                    "severity": "warning",
                    "message": f"workpaper_view_plan_review_fallback: {type(exc).__name__}: {exc}",
                }
            ],
            "selected": "candidate_view_plan",
            "automatic_review_signals": review_signals,
        }
        if review_output_path:
            _json_dump(review_output_path, review_payload)
        _finish_timing_step(
            timing_steps,
            step,
            started,
            success=False,
            error_type=type(exc).__name__,
            error=str(exc),
            signal_count=len(review_signals),
        )
        return candidate_view_plan


def build_audit_workpaper_view_plan(
    *,
    llm: Any | None,
    story_plan: AuditStoryPlan,
    refs: list[AuditEvidenceReference],
    source_paths: list[Path],
    warnings: list[WorkpaperWarning],
    review_output_path: Path | None = None,
    timing_steps: list[dict[str, Any]] | None = None,
) -> AuditWorkpaperViewPlan:
    """Ask the model to fill the fixed, user-facing workpaper layout."""
    if llm is None:
        return _validate_workpaper_view_plan(
            _fallback_workpaper_view_plan(story_plan=story_plan, warnings=warnings),
            story_plan=story_plan,
            warnings=warnings,
        )

    step, started = _begin_timing_step("audit_workpaper_view_plan_generate")
    source_text = _input_source_text(story_plan)
    story_plan_payload = story_plan.model_dump(mode="json")
    story_plan_payload["warnings"] = [
        warning for warning in story_plan.warnings if _is_explicitly_in_source(source_text, warning)
    ]
    input_grounded_warnings = [
        warning for warning in warnings if _is_explicitly_in_source(source_text, warning.message)
    ]
    system = SystemMessage(
        content=(
            "You fill a fixed user-facing audit workpaper schema. "
            "This is not an audit evaluation step. Your job is to faithfully restate and organize the upstream evaluation result and evidence for readability. "
            "Do not add, infer, or expand findings, risks, deficiencies, missing procedures, impacts, recommendations, caveats, or evaluation results beyond the input text. "
            "You may improve structure and wording, but every substantive statement must be traceable to result_summary, evidence_detail, or the supplied references. "
            "Do not expose internal planning terms such as story block, tag, layout intent, renderer, or prompt. "
            "Use these sections: evaluation result, findings, evaluation matrix, and notes. "
            "First separate the overall scope from evaluated objects. Put the overall population or engagement scope in scope_label. "
            "Put concrete objects with their own stated evaluation results in evaluation_targets, such as samples, transactions, invoices, applications, documents, employees, or accounts. "
            "If the input evaluates one document, transaction, invoice, sample, or other object, use exactly one evaluation target and repeat that exact target in every matrix row. "
            "If the input evaluates multiple samples or IDs with separate results, each sample or ID should be an evaluation target. Do not use only the aggregate scope as every row's evaluation_target. "
            "Put sub-checks, evidence locations, procedures, or substantive perspectives such as CSV reconciliation, amount agreement, approval, criteria satisfaction, or recalculation in viewpoint, not in evaluation_target. "
            "Do not put overall, summary, final, 総括評価, 総合評価, 総評, or equivalent target-level conclusions in matrix row viewpoints; keep those conclusions in evaluation_result or the narrative summary. "
            "Every matrix row should have a clear evaluation target, viewpoint, result, rationale, and exact evidence IDs. "
            "Findings are only for items that the upstream input itself evaluates as a finding, exception, deficiency, issue, inconsistency, mismatch, problem, or equivalent wording such as 不備あり or 不一致. "
            "Do not convert judgment limitations, unreadable evidence, scope limitations, or omitted procedures into findings unless the input labels them as findings/issues/exceptions. "
            "For each finding, set source_excerpt to an exact source sentence or phrase from the input. "
            "Only fill impact or recommended_action when the input explicitly provides that impact or action; otherwise leave them blank. "
            "Notes are only for scope limitations, assumptions, judgment limitations, or context explicitly written in the input. "
            "Do not add notes that merely say source files exist or were provided. "
            "Write in the primary language of the input; keep IDs, file names, and literal source values unchanged."
        )
    )
    human_payload = {
        "result_summary": story_plan.original_result_summary,
        "evidence_detail": story_plan.original_evidence_detail,
        "story_plan": story_plan_payload,
        "references": [ref.model_dump(mode="json") for ref in refs],
        "source_files": _file_profiles_for_prompt(source_paths),
        "explicit_input_warnings": [warning.model_dump(mode="json") for warning in input_grounded_warnings],
        "fixed_layout_contract": {
            "scope_label": "Overall evaluated population or engagement scope, for example 請求申請書10件.",
            "evaluation_targets": "Concrete evaluated objects that carry results. These are not evidence areas, viewpoints, or aggregate scope labels. If multiple samples or IDs have separate results, list each sample or ID.",
            "evaluation_result": "Faithful restatement of the upstream overall status, conclusion, scope, primary evidence IDs, and explicitly stated additional confirmation only.",
            "findings": "Only upstream-stated findings/issues/exceptions/deficiencies/inconsistencies, including wording such as 不備あり or 不一致. Include exact source_excerpt. Do not include 判断できない unless labeled as an issue/finding.",
            "matrix_rows": "Rows for each evaluation target/substantive viewpoint combination, using only upstream-stated conclusions and evidence. Exclude overall/summary/final viewpoints such as 総括評価, 総合評価, or 総評.",
            "detail_sections": "Legacy field. Leave empty unless a downstream consumer explicitly needs structured detail data; the Excel workbook will not create separate detail sheets.",
            "notes": "Only explicitly stated scope, assumptions, judgment limitations, and residual limitations. Do not infer.",
        },
    }
    human = HumanMessage(
        content=(
            "Fill the fixed audit workpaper schema for Excel. "
            "Prioritize reviewer readability and traceability from matrix row to evidence ID.\n\n"
            f"{json.dumps(human_payload, ensure_ascii=False, indent=2)}"
        )
    )
    try:
        raw = _invoke_structured_output(
            llm,
            AuditWorkpaperViewPlan,
            [system, human],
            trace_name="audit_workpaper_view_plan",
        )
        if isinstance(raw, AuditWorkpaperViewPlan):
            view_plan = raw
        elif isinstance(raw, BaseModel):
            view_plan = AuditWorkpaperViewPlan.model_validate(raw.model_dump())
        elif isinstance(raw, dict):
            view_plan = AuditWorkpaperViewPlan.model_validate(raw)
        else:
            view_plan = AuditWorkpaperViewPlan.model_validate(json.loads(str(raw)))
        _finish_timing_step(timing_steps, step, started, success=True)
    except Exception as exc:
        fallback_warning = WorkpaperWarning(
            severity="warning",
            code="view_plan_fallback",
            message=f"workpaper_view_plan_fallback: {type(exc).__name__}: {exc}",
        )
        view_plan = _fallback_workpaper_view_plan(story_plan=story_plan, warnings=[*warnings, fallback_warning])
        _finish_timing_step(
            timing_steps,
            step,
            started,
            success=False,
            error_type=type(exc).__name__,
            error=str(exc),
        )

    candidate = _validate_workpaper_view_plan(view_plan, story_plan=story_plan, warnings=warnings)
    reviewed = review_audit_workpaper_view_plan(
        llm=llm,
        story_plan=story_plan,
        refs=refs,
        candidate_view_plan=candidate,
        review_output_path=review_output_path,
        timing_steps=timing_steps,
    )
    return _validate_workpaper_view_plan(reviewed, story_plan=story_plan, warnings=warnings)


def _resolve_source_by_reference(ref: AuditEvidenceReference, source_paths: list[Path]) -> Optional[Path]:
    if not ref.file:
        return None
    needle = Path(ref.file).name.lower()
    for path in source_paths:
        if path.name.lower() == needle:
            return path
    ref_norm = str(ref.file).replace("\\", "/").lower()
    for path in source_paths:
        if path.as_posix().lower().endswith(ref_norm):
            return path
    return None


def validate_audit_inputs(
    *,
    refs: list[AuditEvidenceReference],
    source_paths: list[Path],
    plan: AuditStoryPlan | None = None,
) -> list[WorkpaperWarning]:
    warnings: list[WorkpaperWarning] = []
    source_names = {path.name.lower(): path for path in source_paths}
    used_files: set[str] = set()
    for ref in refs:
        if not ref.file:
            warnings.append(
                WorkpaperWarning(
                    severity="warning",
                    code="reference_missing_file",
                    evidence_id=ref.evidence_id,
                    message=f"{ref.evidence_id} has no file field.",
                )
            )
            continue
        resolved = _resolve_source_by_reference(ref, source_paths)
        used_files.add(Path(ref.file).name.lower())
        if resolved is None:
            warnings.append(
                WorkpaperWarning(
                    severity="error",
                    code="reference_file_not_found",
                    evidence_id=ref.evidence_id,
                    file=ref.file,
                    message=f"Referenced file was not uploaded or provided: {ref.file}",
                )
            )
            continue
        if resolved.suffix.lower() not in SUPPORTED_CAPTURE_SUFFIXES:
            warnings.append(
                WorkpaperWarning(
                    severity="warning",
                    code="unsupported_extension",
                    evidence_id=ref.evidence_id,
                    file=ref.file,
                    message=f"Unsupported capture extension for current scope: {resolved.suffix}",
                )
            )
    for source_name, source_path in source_names.items():
        if source_name not in used_files:
            warnings.append(
                WorkpaperWarning(
                    severity="info",
                    code="uploaded_file_not_referenced",
                    file=source_path.name,
                    message=f"Uploaded file is not referenced by evidence JSON: {source_path.name}",
                )
            )
    if plan:
        linked_ids: set[str] = set()

        def visit(blocks: list[AuditStoryBlock]) -> None:
            for block in blocks:
                linked_ids.update(block.evidence_ids)
                visit(block.children)

        visit(plan.blocks)
        ref_ids = {ref.evidence_id for ref in refs}
        for ref_id in sorted(ref_ids - linked_ids):
            warnings.append(
                WorkpaperWarning(
                    severity="warning",
                    code="evidence_not_used_in_story",
                    evidence_id=ref_id,
                    message=f"Evidence reference is not linked to any story block: {ref_id}",
                )
            )
        if not refs:
            warnings.append(
                WorkpaperWarning(
                    severity="error",
                    code="no_evidence_references",
                    message="No evidence references were supplied.",
                )
            )
    return warnings


def _is_non_warning_text(text: str) -> bool:
    lowered = re.sub(r"\s+", " ", str(text or "").strip().lower())
    if not lowered:
        return True
    non_warning_markers = [
        "no missing",
        "no issue",
        "no unsupported",
        "none detected",
        "not detected",
        "問題なし",
        "警告なし",
    ]
    return any(marker in lowered for marker in non_warning_markers)


def _short_text(text: str, length: int = 120) -> str:
    text = re.sub(r"\s+", " ", str(text or "")).strip()
    if len(text) <= length:
        return text
    return text[: length - 1] + "…"


def _sheet_title(value: str, fallback: str = "Sheet") -> str:
    value = re.sub(r"[\[\]\*:/\\?：]+", "_", str(value or "")).strip()
    return (value or fallback)[:31]


def _unique_sheet_title(wb: openpyxl.Workbook, title: str) -> str:
    title = _sheet_title(title)
    if title not in wb.sheetnames:
        return title
    stem = title[:27]
    idx = 2
    while True:
        candidate = f"{stem}_{idx}"
        if candidate not in wb.sheetnames:
            return candidate
        idx += 1


def _clean_unique_texts(values: list[str]) -> list[str]:
    cleaned: list[str] = []
    seen: set[str] = set()
    for value in values:
        text = re.sub(r"\s+", " ", str(value or "")).strip()
        if text and text not in seen:
            cleaned.append(text)
            seen.add(text)
    return cleaned


def _source_text_from_parts(
    *,
    result_summary: str = "",
    evidence_detail: str = "",
    refs: list[AuditEvidenceReference] | None = None,
    extra: list[str] | None = None,
) -> str:
    parts = [result_summary, evidence_detail, *(extra or [])]
    for ref in refs or []:
        parts.extend([ref.description, ref.capture_instruction, " ".join(ref.tags)])
    return "\n".join(str(part or "") for part in parts if str(part or "").strip())


def _input_source_text(story_plan: AuditStoryPlan) -> str:
    return _source_text_from_parts(
        result_summary=story_plan.original_result_summary,
        evidence_detail=story_plan.original_evidence_detail,
        refs=story_plan.evidence,
        extra=[story_plan.narrative_summary],
    )


def _normalized_source_text(text: str) -> str:
    return re.sub(r"\s+", "", str(text or ""))


def _is_explicitly_in_source(source_text: str, candidate: str, *, min_chars: int = 4) -> bool:
    candidate_text = str(candidate or "").strip()
    if len(candidate_text) < min_chars:
        return False
    return _normalized_source_text(candidate_text) in _normalized_source_text(source_text)


def _filter_input_grounded_view_plan(view_plan: AuditWorkpaperViewPlan, story_plan: AuditStoryPlan) -> None:
    source_text = _input_source_text(story_plan)
    refs_by_id = {ref.evidence_id: ref for ref in story_plan.evidence if ref.evidence_id}

    def evidence_rationale(evidence_ids: list[str]) -> str:
        if story_plan.original_result_summary and set(evidence_ids or []) == {
            evidence_id for evidence_id in view_plan.evaluation_result.primary_evidence_ids if evidence_id
        }:
            return story_plan.original_result_summary
        parts: list[str] = []
        for evidence_id in evidence_ids:
            ref = refs_by_id.get(evidence_id)
            if not ref:
                continue
            if ref.description:
                parts.append(f"{evidence_id}: {ref.description}")
            if ref.capture_instruction:
                parts.append(f"{evidence_id}: {ref.capture_instruction}")
        return "\n".join(_clean_unique_texts(parts))

    if story_plan.original_result_summary:
        view_plan.evaluation_result.overall_conclusion = story_plan.original_result_summary
    if story_plan.original_evidence_detail:
        view_plan.evaluation_result.evaluation_scope = story_plan.original_evidence_detail
    if view_plan.evaluation_result.overall_status and not _is_explicitly_in_source(
        source_text,
        view_plan.evaluation_result.overall_status,
    ):
        view_plan.evaluation_result.overall_status = ""

    grounded_findings: list[WorkpaperFinding] = []
    for finding in view_plan.findings:
        source_excerpt = str(finding.source_excerpt or "").strip()
        is_grounded = _is_explicitly_in_source(source_text, source_excerpt) or _is_explicitly_in_source(source_text, finding.finding)
        if not is_grounded:
            continue
        if finding.impact and not _is_explicitly_in_source(source_text, finding.impact):
            finding.impact = ""
        if finding.recommended_action and not _is_explicitly_in_source(source_text, finding.recommended_action):
            finding.recommended_action = ""
        grounded_findings.append(finding)
    view_plan.findings = grounded_findings

    valid_finding_ids = {finding.id for finding in view_plan.findings if finding.id}
    for row in view_plan.matrix_rows:
        row.finding_ids = [finding_id for finding_id in row.finding_ids if finding_id in valid_finding_ids]
        if row.result and not _is_explicitly_in_source(source_text, row.result):
            row.result = ""
        if row.rationale and not _is_explicitly_in_source(source_text, row.rationale):
            row.rationale = evidence_rationale(row.evidence_ids)
    for detail in view_plan.detail_sections:
        detail.finding_ids = [finding_id for finding_id in detail.finding_ids if finding_id in valid_finding_ids]
        if detail.result and not _is_explicitly_in_source(source_text, detail.result):
            detail.result = ""
        if detail.judgment_reason and not _is_explicitly_in_source(source_text, detail.judgment_reason):
            detail.judgment_reason = evidence_rationale(detail.evidence_ids)
        grounded_confirmed = [
            point for point in detail.confirmed_points if _is_explicitly_in_source(source_text, point)
        ]
        if not grounded_confirmed:
            grounded_confirmed = [
                ref.description
                for evidence_id in detail.evidence_ids
                if (ref := refs_by_id.get(evidence_id)) and ref.description
            ]
        detail.confirmed_points = _clean_unique_texts(grounded_confirmed)
        detail.unconfirmed_points = [
            point for point in detail.unconfirmed_points if _is_explicitly_in_source(source_text, point)
        ]

    if view_plan.evaluation_result.additional_confirmation and not _is_explicitly_in_source(
        source_text,
        view_plan.evaluation_result.additional_confirmation,
    ):
        view_plan.evaluation_result.additional_confirmation = ""
    view_plan.notes = [note for note in view_plan.notes if _is_explicitly_in_source(source_text, note)]


def _story_input_text(story_plan: AuditStoryPlan) -> str:
    return "\n".join(
        text
        for text in [
            story_plan.title,
            story_plan.subtitle,
            story_plan.narrative_summary,
            story_plan.original_result_summary,
            story_plan.original_evidence_detail,
        ]
        if text
    )


def _infer_canonical_evaluation_targets(story_plan: AuditStoryPlan) -> list[str]:
    """Infer a single audited object only when the input clearly identifies one."""
    text = _story_input_text(story_plan)
    if not text:
        return []

    source_files = {Path(ref.file).name for ref in story_plan.evidence if ref.file}
    same_source = len(source_files) <= 1
    business_ids = _clean_unique_texts(re.findall(r"\b[A-Z][A-Z0-9]{1,10}-\d{4}-\d{3,}\b", text))
    single_markers = ("単一", "1件", "一件", "1枚", "一枚", "同一")

    if same_source and len(business_ids) == 1:
        business_id = business_ids[0]
        invoice_match = re.search(rf"請求書\s*{re.escape(business_id)}", text)
        if invoice_match:
            return [re.sub(r"\s+", "", invoice_match.group(0))]
        if business_id.startswith("INV-") or "請求書" in text:
            return [f"請求書{business_id}"]
        return [business_id]

    if same_source and any(marker in text for marker in single_markers) and story_plan.title:
        title_head = re.split(r"[ 　]", story_plan.title.strip(), maxsplit=1)[0]
        title_head = re.sub(r"(の)?(確認|評価|レビュー)$", "", title_head).strip()
        if 2 <= len(title_head) <= 40:
            return [title_head]

    return []


def _normalize_single_evaluation_target(view_plan: AuditWorkpaperViewPlan, target: str) -> None:
    target = re.sub(r"\s+", " ", str(target or "")).strip()
    if not target:
        return
    previous_targets = {
        text
        for text in [row.evaluation_target for row in view_plan.matrix_rows]
        if text and text != target
    }
    view_plan.evaluation_targets = [target]
    for row in view_plan.matrix_rows:
        row.evaluation_target = target
    for detail in view_plan.detail_sections:
        previous_target = detail.evaluation_target
        detail.evaluation_target = target
        if detail.viewpoint:
            detail.split_axis = "viewpoint"
            if (
                not detail.title
                or detail.title == previous_target
                or detail.title in previous_targets
                or detail.title.startswith("評価対象別詳細")
            ):
                detail.title = f"評価観点別詳細：{detail.viewpoint}"


def _style_range(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    cell_range: str,
    *,
    fill: str | None = None,
    font: Font | None = None,
    alignment: Alignment | None = None,
    border: Border | None = None,
) -> None:
    for row in ws[cell_range]:
        for cell in row:
            if fill:
                cell.fill = PatternFill("solid", fgColor=fill)
            if font:
                cell.font = font
            if alignment:
                cell.alignment = alignment
            if border:
                cell.border = border


def _thin_grid_border() -> Border:
    return Border(
        left=Side(style="thin", color=COLOR_GRID),
        right=Side(style="thin", color=COLOR_GRID),
        top=Side(style="thin", color=COLOR_GRID),
        bottom=Side(style="thin", color=COLOR_GRID),
    )


def _apply_hyperlink_style(cell: openpyxl.cell.cell.Cell) -> None:
    cell.font = Font(color=COLOR_LINK, underline="single")


def _internal_sheet_link(sheet: Any, row: Any = 1) -> str:
    sheet_name = str(sheet or "").replace("'", "''")
    try:
        row_number = max(1, int(row or 1))
    except (TypeError, ValueError):
        row_number = 1
    return f"#'{sheet_name}'!A{row_number}"


def _merge_text(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    cell_range: str,
    text: str,
    *,
    fill: str = "FFFFFF",
    font: Font | None = None,
    alignment: Alignment | None = None,
) -> None:
    ws.merge_cells(cell_range)
    start = cell_range.split(":")[0]
    cell = ws[start]
    cell.value = text
    _style_range(
        ws,
        cell_range,
        fill=fill,
        font=font or Font(color=COLOR_TEXT),
        alignment=alignment or Alignment(wrap_text=True, vertical="top"),
        border=_thin_grid_border(),
    )


def _importance_fill(block: AuditStoryBlock) -> str:
    joined = " ".join([block.importance, block.role, *block.tags, block.warning]).lower()
    if any(key in joined for key in ["error", "exception", "warning", "追加", "不足", "例外", "注意"]):
        return COLOR_FOLLOW_FILL
    if any(key in joined for key in ["high", "summary", "conclusion", "結論", "総括"]):
        return COLOR_OK_FILL
    return COLOR_PALE_GREEN


def _flatten_blocks(blocks: list[AuditStoryBlock], depth: int = 0) -> list[tuple[AuditStoryBlock, int]]:
    flattened: list[tuple[AuditStoryBlock, int]] = []
    for block in blocks:
        flattened.append((block, depth))
        flattened.extend(_flatten_blocks(block.children, depth + 1))
    return flattened


def _text_rows(text: str, width_chars: int, min_rows: int = 2, max_rows: int = 8) -> int:
    lines = str(text or "").splitlines() or [""]
    estimated = sum(max(1, (len(line) // max(width_chars, 1)) + 1) for line in lines)
    return max(min_rows, min(max_rows, estimated))


def _add_thumbnail(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    image_path: Path,
    anchor: str,
    *,
    max_width_px: int,
) -> tuple[int, int]:
    img = XLImage(str(image_path))
    width = int(getattr(img, "width", 0) or 0)
    height = int(getattr(img, "height", 0) or 0)
    if width > max_width_px and width > 0:
        scale = max_width_px / width
        img.width = int(width * scale)
        img.height = int(height * scale)
    ws.add_image(img, anchor)
    return int(img.width), int(img.height)


def _write_title(ws: openpyxl.worksheet.worksheet.Worksheet, plan: AuditStoryPlan) -> None:
    ws.sheet_view.showGridLines = False
    for idx, width in enumerate([5, 18, 22, 22, 18, 4, 20, 20, 20, 20, 18, 18], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 22
    _merge_text(
        ws,
        "A1:L1",
        plan.title or "監査調書",
        fill=COLOR_DARK_GREEN,
        font=Font(bold=True, color="FFFFFF", size=16),
        alignment=Alignment(wrap_text=True, vertical="center"),
    )
    subtitle = plan.subtitle or plan.layout_intent or "上流評価結果から自動構成"
    _merge_text(
        ws,
        "A2:L2",
        subtitle,
        fill=COLOR_HEADER_GREEN,
        font=Font(color=COLOR_TEXT, size=10),
        alignment=Alignment(wrap_text=True, vertical="center"),
    )


def _write_story_sheet(
    wb: openpyxl.Workbook,
    *,
    plan: AuditStoryPlan,
    warnings: list[WorkpaperWarning],
    capture_map: dict[str, list[str]],
    thumbnail_map: dict[str, Path],
) -> openpyxl.worksheet.worksheet.Worksheet:
    ws = wb.create_sheet(_unique_sheet_title(wb, "監査調書"), 0)
    _write_title(ws, plan)
    ws.freeze_panes = "A4"
    narrative = plan.narrative_summary or plan.original_result_summary or plan.original_evidence_detail
    _merge_text(
        ws,
        "A4:L5",
        f"確認結果の要約\n{narrative}",
        fill=COLOR_OK_FILL if not any(w.severity == "error" for w in warnings) else COLOR_NG_FILL,
        font=Font(bold=True, color=COLOR_GREEN if not any(w.severity == "error" for w in warnings) else "B42318"),
    )
    ws.row_dimensions[4].height = 52
    ws.row_dimensions[5].height = 52

    blocks = _flatten_blocks(plan.blocks)
    if not blocks:
        blocks = _flatten_blocks(_fallback_story_plan(
            result_summary=plan.original_result_summary,
            evidence_detail=plan.original_evidence_detail,
            refs=plan.evidence,
        ).blocks)

    header_fill = COLOR_HEADER_GREEN
    row = 7
    headers = ["#", "確認内容", "観点/分類", "参照根拠", "補足", "留意事項"]
    for col, value in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=col, value=value)
        cell.fill = PatternFill("solid", fgColor=header_fill)
        cell.font = Font(bold=True, color=COLOR_TEXT)
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    row += 1

    for idx, (block, depth) in enumerate(blocks, start=1):
        body = f"{'  ' * depth}{block.title}\n{block.body}".strip()
        role = "\n".join(filter(None, [block.role, ", ".join(block.tags)]))
        evidence_texts = []
        for evidence_id in block.evidence_ids:
            sheets = capture_map.get(evidence_id) or []
            if sheets:
                evidence_texts.append(f"{evidence_id} -> {sheets[0]}")
            else:
                evidence_texts.append(evidence_id)
        hint = block.layout_hint.get("placement") or block.layout_hint.get("layout") or block.layout_hint.get("emphasis") or ""
        values = [idx, body, role, "\n".join(evidence_texts), str(hint), block.warning]
        for col, value in enumerate(values, start=1):
            cell = ws.cell(row=row, column=col, value=value)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = _thin_grid_border()
            if col == 1:
                cell.font = Font(bold=True, color=COLOR_TEXT)
            if col == 6 and block.warning:
                cell.fill = PatternFill("solid", fgColor=COLOR_FOLLOW_FILL)
                cell.font = Font(color="A14A00", bold=True)
            elif col in {2, 3, 4, 5}:
                cell.fill = PatternFill("solid", fgColor=_importance_fill(block))
        ws.row_dimensions[row].height = max(42, _text_rows(body, 48, min_rows=2, max_rows=5) * 18)
        row += 1

    right_col = 7
    card_row = 7
    _merge_text(
        ws,
        f"{get_column_letter(right_col)}{card_row}:{get_column_letter(12)}{card_row}",
        "使用した根拠",
        fill=COLOR_DARK_GREEN,
        font=Font(bold=True, color="FFFFFF"),
        alignment=Alignment(wrap_text=True, vertical="center"),
    )
    card_row += 1
    for ref in plan.evidence[:8]:
        sheet_names = capture_map.get(ref.evidence_id) or []
        link_text = sheet_names[0] if sheet_names else "未取得"
        text = (
            f"{ref.evidence_id}  {ref.description or ref.capture_instruction}\n"
            f"参照: {ref.file} {json.dumps(ref.locator, ensure_ascii=False) if ref.locator else ''}\n"
            f"証跡: {link_text}"
        )
        _merge_text(
            ws,
            f"{get_column_letter(right_col)}{card_row}:{get_column_letter(12)}{card_row + 2}",
            text,
            fill=COLOR_PALE_GREEN,
            font=Font(color=COLOR_TEXT),
        )
        if sheet_names:
            ws.cell(card_row, right_col).hyperlink = _internal_sheet_link(sheet_names[0], 1)
            _apply_hyperlink_style(ws.cell(card_row, right_col))
        thumb = thumbnail_map.get(ref.evidence_id)
        if thumb and thumb.exists():
            try:
                _add_thumbnail(ws, thumb, f"{get_column_letter(right_col)}{card_row + 3}", max_width_px=420)
                card_row += 14
            except Exception:
                card_row += 4
        else:
            card_row += 4

    warn_start = max(row + 2, 22)
    _merge_text(
        ws,
        f"A{warn_start}:F{warn_start}",
        "留意事項・追加確認事項",
        fill=COLOR_DARK_GREEN,
        font=Font(bold=True, color="FFFFFF"),
        alignment=Alignment(vertical="center"),
    )
    warn_row = warn_start + 1
    merged_warnings: list[WorkpaperWarning] = []
    seen_warning_messages: set[tuple[str, str]] = set()
    for warning in [*warnings, *[WorkpaperWarning(severity="warning", code="story_warning", message=w) for w in plan.warnings]]:
        key = (warning.severity, warning.message.strip())
        if key in seen_warning_messages:
            continue
        seen_warning_messages.add(key)
        merged_warnings.append(warning)
    if not merged_warnings:
        merged_warnings = [WorkpaperWarning(severity="info", code="no_warnings", message="明示的な警告はありません。")]
    for warning in merged_warnings[:12]:
        fill = COLOR_NG_FILL if warning.severity == "error" else (COLOR_FOLLOW_FILL if warning.severity == "warning" else COLOR_PALE_GREEN)
        _merge_text(
            ws,
            f"A{warn_row}:F{warn_row + 1}",
            f"[{warning.severity}] {warning.code}\n{warning.message}",
            fill=fill,
            font=Font(color="B42318" if warning.severity == "error" else "A14A00" if warning.severity == "warning" else COLOR_TEXT),
        )
        warn_row += 2
    return ws


def _dedup_workpaper_warnings(
    warnings: list[WorkpaperWarning],
    plan_warnings: list[str] | None = None,
) -> list[WorkpaperWarning]:
    merged: list[WorkpaperWarning] = []
    seen: set[tuple[str, str]] = set()
    candidates = [
        *warnings,
        *[WorkpaperWarning(severity="warning", code="story_warning", message=message) for message in (plan_warnings or [])],
    ]
    for warning in candidates:
        if not warning.message or _is_non_warning_text(warning.message):
            continue
        key = (warning.severity, warning.message.strip())
        if key in seen:
            continue
        seen.add(key)
        merged.append(warning)
    return merged


def _write_workpaper_title(ws: openpyxl.worksheet.worksheet.Worksheet, title: str, subtitle: str = "") -> None:
    ws.sheet_view.showGridLines = False
    widths = [12, 26, 30, 18, 48, 18, 32, 28, 14, 14, 14, 14]
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 22
    _merge_text(
        ws,
        "A1:L1",
        title or "監査調書",
        fill=COLOR_DARK_GREEN,
        font=Font(bold=True, color="FFFFFF", size=16),
        alignment=Alignment(wrap_text=True, vertical="center"),
    )
    _merge_text(
        ws,
        "A2:L2",
        subtitle or "評価結果、発見事項、評価マトリクス、備考",
        fill=COLOR_HEADER_GREEN,
        font=Font(color=COLOR_TEXT, size=10),
        alignment=Alignment(wrap_text=True, vertical="center"),
    )


def _section_header(ws: openpyxl.worksheet.worksheet.Worksheet, row: int, title: str, cell_range: str) -> None:
    _merge_text(
        ws,
        cell_range.format(row=row),
        title,
        fill=COLOR_DARK_GREEN,
        font=Font(bold=True, color="FFFFFF"),
        alignment=Alignment(vertical="center"),
    )
    ws.row_dimensions[row].height = 22


def _write_header_row(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    row: int,
    headers: list[str],
    *,
    start_col: int = 1,
) -> None:
    for offset, value in enumerate(headers):
        cell = ws.cell(row=row, column=start_col + offset, value=value)
        cell.fill = PatternFill("solid", fgColor=COLOR_HEADER_GREEN)
        cell.font = Font(bold=True, color=COLOR_TEXT)
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        cell.border = _thin_grid_border()


def _write_wrapped_cell(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    row: int,
    col: int,
    value: Any,
    *,
    fill: str | None = None,
    bold: bool = False,
    font_color: str = COLOR_TEXT,
) -> openpyxl.cell.cell.Cell:
    cell = ws.cell(row=row, column=col, value=value)
    cell.alignment = Alignment(wrap_text=True, vertical="top")
    cell.border = _thin_grid_border()
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    if bold:
        cell.font = Font(bold=True, color=font_color)
    else:
        cell.font = Font(color=font_color)
    return cell


def _evidence_by_id(refs: list[AuditEvidenceReference]) -> dict[str, AuditEvidenceReference]:
    return {ref.evidence_id: ref for ref in refs if ref.evidence_id}


def _capture_sheets_for_ids(evidence_ids: list[str], capture_map: dict[str, list[str]]) -> list[str]:
    sheets: list[str] = []
    seen: set[str] = set()
    for evidence_id in evidence_ids:
        for sheet in capture_map.get(evidence_id) or []:
            if sheet not in seen:
                sheets.append(sheet)
                seen.add(sheet)
    return sheets


def _preferred_capture_sheet(sheets: list[str]) -> str:
    for sheet in sheets:
        if "_Raw" not in sheet:
            return sheet
    return sheets[0] if sheets else ""


def _preferred_anchor(anchors: list[dict[str, Any]]) -> dict[str, Any] | None:
    if not anchors:
        return None
    for anchor in anchors:
        if "_Raw" not in str(anchor.get("sheet") or ""):
            return anchor
    return anchors[0]


def _evidence_anchor_label(evidence_id: str, capture_map: dict[str, list[str]], evidence_anchor_map: dict[str, list[dict[str, Any]]]) -> str:
    anchor = _preferred_anchor(evidence_anchor_map.get(evidence_id) or [])
    if anchor:
        return f"{evidence_id} -> {anchor.get('sheet')}!A{anchor.get('row', 1)}"
    sheets = capture_map.get(evidence_id) or []
    if sheets:
        preferred = _preferred_capture_sheet(sheets)
        rest = [sheet for sheet in sheets if sheet != preferred]
        sheet_text = preferred if not rest else f"{preferred} / {', '.join(rest[:2])}"
        return f"{evidence_id} -> {sheet_text}!A1"
    return evidence_id


def _evidence_display(
    evidence_ids: list[str],
    capture_map: dict[str, list[str]],
    evidence_anchor_map: dict[str, list[dict[str, Any]]] | None = None,
) -> str:
    if not evidence_ids:
        return ""
    evidence_anchor_map = evidence_anchor_map or {}
    parts = []
    for evidence_id in evidence_ids:
        parts.append(_evidence_anchor_label(evidence_id, capture_map, evidence_anchor_map))
    return "\n".join(parts)


def _evidence_link_targets(
    evidence_id: str,
    capture_map: dict[str, list[str]],
    evidence_anchor_map: dict[str, list[dict[str, Any]]] | None = None,
) -> list[dict[str, Any]]:
    evidence_anchor_map = evidence_anchor_map or {}
    anchors = [
        anchor for anchor in evidence_anchor_map.get(evidence_id) or []
        if str(anchor.get("sheet") or "")
    ]
    non_raw_anchors = [
        anchor for anchor in anchors
        if "_Raw" not in str(anchor.get("sheet") or "")
    ]
    selected_anchors = non_raw_anchors or anchors
    links: list[dict[str, Any]] = []
    seen: set[tuple[str, str, int]] = set()

    for anchor in selected_anchors:
        sheet = str(anchor.get("sheet") or "")
        try:
            row = max(1, int(anchor.get("row") or 1))
        except (TypeError, ValueError):
            row = 1
        key = (evidence_id, sheet, row)
        if key in seen:
            continue
        seen.add(key)
        links.append(
            {
                "evidence_id": evidence_id,
                "sheet": sheet,
                "row": row,
                "label": f"{evidence_id} -> {sheet}!A{row}",
                "target": _internal_sheet_link(sheet, row),
            }
        )

    if links:
        return links

    sheets = capture_map.get(evidence_id) or []
    non_raw_sheets = [sheet for sheet in sheets if "_Raw" not in sheet]
    selected_sheets = non_raw_sheets or sheets
    for sheet in selected_sheets:
        key = (evidence_id, sheet, 1)
        if key in seen:
            continue
        seen.add(key)
        links.append(
            {
                "evidence_id": evidence_id,
                "sheet": sheet,
                "row": 1,
                "label": f"{evidence_id} -> {sheet}!A1",
                "target": _internal_sheet_link(sheet, 1),
            }
        )

    if not links:
        links.append(
            {
                "evidence_id": evidence_id,
                "sheet": "",
                "row": "",
                "label": evidence_id,
                "target": "",
            }
        )
    return links


def _evidence_links_for_ids(
    evidence_ids: list[str],
    capture_map: dict[str, list[str]],
    evidence_anchor_map: dict[str, list[dict[str, Any]]] | None = None,
) -> list[dict[str, Any]]:
    links: list[dict[str, Any]] = []
    seen: set[tuple[str, str, Any]] = set()
    for evidence_id in evidence_ids:
        for link in _evidence_link_targets(evidence_id, capture_map, evidence_anchor_map):
            key = (str(link.get("evidence_id") or ""), str(link.get("sheet") or ""), link.get("row") or "")
            if key in seen:
                continue
            seen.add(key)
            links.append(link)
    return links


def _capture_status_text(status: Any) -> str:
    if isinstance(status, dict):
        sheet_count = status.get("sheet_count", "")
        match_count = status.get("match_count", "")
        parts = []
        if sheet_count not in ("", None):
            parts.append(f"{sheet_count} sheet(s)")
        if match_count not in ("", None):
            parts.append(f"{match_count} box(es)")
        return " / ".join(parts) or "requested"
    return str(status or "")


def _set_first_capture_hyperlink(
    cell: openpyxl.cell.cell.Cell,
    evidence_ids: list[str],
    capture_map: dict[str, list[str]],
    evidence_anchor_map: dict[str, list[dict[str, Any]]] | None = None,
) -> None:
    evidence_anchor_map = evidence_anchor_map or {}
    for evidence_id in evidence_ids:
        anchor = _preferred_anchor(evidence_anchor_map.get(evidence_id) or [])
        if anchor:
            cell.hyperlink = _internal_sheet_link(anchor.get("sheet"), anchor.get("row", 1))
            _apply_hyperlink_style(cell)
            return
    sheets = _capture_sheets_for_ids(evidence_ids, capture_map)
    if sheets:
        cell.hyperlink = _internal_sheet_link(_preferred_capture_sheet(sheets), 1)
        _apply_hyperlink_style(cell)


def _anchor_text_for_annotation(annotation: Any) -> str:
    return " ".join(
        str(value or "")
        for value in [
            getattr(annotation, "phrase", ""),
            getattr(annotation, "reason", ""),
            getattr(annotation, "evidence_role", ""),
            getattr(annotation, "confidence", ""),
        ]
    )


_GENERIC_EVIDENCE_TERMS = {
    "the",
    "and",
    "for",
    "with",
    "evidence",
    "target",
    "請求書",
    "表示",
    "表示された",
    "表示されている",
    "示す",
    "箇所",
    "領域",
    "全体",
    "行",
    "列",
}


def _normalize_evidence_match_text(value: Any) -> str:
    text = unicodedata.normalize("NFKC", str(value or "")).casefold()
    return re.sub(r"[¥￥円,\s\"'「」『』（）()\[\]{}:：、。/・\\_-]+", "", text)


def _split_evidence_terms(text: str) -> list[str]:
    normalized = unicodedata.normalize("NFKC", str(text or ""))
    readable = re.sub(
        r"(表示されている|表示された|表示|示す|箇所|領域|全体|確認できる|確認|同一)",
        " ",
        normalized,
    )
    terms = [
        chunk.strip()
        for chunk in re.split(
            r"[\s,、。・/／:：;；()（）\[\]「」『』]+|の|に|が|を|と|で|は|として|ある|いる",
            readable,
        )
        if chunk and chunk.strip()
    ]
    terms.extend(number.replace(",", "") for number in re.findall(r"\d[\d,]*", normalized))
    terms.extend(re.findall(r"[A-Za-z]+-[A-Za-z0-9-]+|[A-Za-z0-9_%.-]+", normalized))
    return terms


def _evidence_terms(ref: AuditEvidenceReference) -> list[str]:
    text = " ".join(
        [
            ref.evidence_id,
            ref.description,
            ref.capture_instruction,
            " ".join(ref.tags),
        ]
    )
    terms: list[str] = []
    seen: set[str] = set()
    for term in _split_evidence_terms(text):
        term = term.strip()
        normalized_term = _normalize_evidence_match_text(term)
        if len(normalized_term) < 2:
            continue
        if normalized_term in seen:
            continue
        if term.lower() in _GENERIC_EVIDENCE_TERMS or normalized_term in _GENERIC_EVIDENCE_TERMS:
            continue
        seen.add(normalized_term)
        terms.append(term)
    return terms


def _score_annotation_for_ref(ref: AuditEvidenceReference, annotation_text: str) -> int:
    haystack = annotation_text.casefold()
    normalized_haystack = _normalize_evidence_match_text(annotation_text)
    score = 0
    for term in _evidence_terms(ref):
        needle = term.casefold()
        normalized_needle = _normalize_evidence_match_text(term)
        if not needle or not normalized_needle:
            continue
        term_score = max(2, min(len(normalized_needle), 12))
        if needle in haystack:
            score += term_score
        elif normalized_needle in normalized_haystack:
            score += term_score
    return score


def _capture_annotation_anchor_rows(
    capture: dict[str, Any],
    *,
    use_textbox_annotation: bool = True,
) -> list[dict[str, Any]]:
    annotation_result = capture.get("annotation_result")
    if annotation_result is None or not getattr(annotation_result, "annotations", None):
        return []
    image_path = Path(capture.get("image_path") or getattr(annotation_result, "original_image_path", "") or getattr(annotation_result, "image_path", ""))
    if not image_path.exists():
        return []
    img = XLImage(str(image_path))
    original_width = int(getattr(annotation_result, "image_width", 0) or 0)
    original_height = int(getattr(annotation_result, "image_height", 0) or 0)
    if original_width <= 0:
        original_width = int(getattr(img, "width", 0) or 0)
    if original_height <= 0:
        original_height = int(getattr(img, "height", 0) or 0)

    max_width_px = 900
    if getattr(img, "width", None) and img.width > max_width_px:
        scale = max_width_px / float(img.width)
        img.height = int(img.height * scale)
    height_px = int(getattr(img, "height", 0) or 0)
    row_height_pt = 15.0
    margin_rows = 2
    height_pt = (height_px * 72.0) / 96.0 if height_px > 0 else 300.0
    rows_needed = max(1, int((height_pt / row_height_pt) + margin_rows))

    anchors: list[dict[str, Any]] = []
    next_annotation_row = 3
    sorted_annotations = sorted(
        annotation_result.annotations,
        key=lambda item: (item.box.y1, item.box.x1),
    )
    for index, annotation in enumerate(sorted_annotations, start=1):
        target_row = _pixel_y_to_excel_row(
            pixel_y=int(annotation.box.y1),
            image_start_row=1,
            image_height_px=original_height,
            rows_for_image=max(1, rows_needed - margin_rows),
        )
        annotation_text = _annotation_display_text(annotation)
        if use_textbox_annotation:
            textbox_rows = _estimate_textbox_rows(annotation_text, width_px=420, min_rows=4)
            target_row = max(target_row, next_annotation_row)
            next_annotation_row = target_row + textbox_rows + 1
        anchors.append(
            {
                "annotation_index": index,
                "row": target_row,
                "text": _anchor_text_for_annotation(annotation),
            }
        )
    return anchors


def _map_evidence_to_anchor_rows(
    *,
    captures: list[dict[str, Any]],
    sheet_names: list[str],
    evidence_ids: list[str],
    refs: list[AuditEvidenceReference],
    use_textbox_annotation: bool = True,
) -> dict[str, list[dict[str, Any]]]:
    refs_by_id = {ref.evidence_id: ref for ref in refs}
    result: dict[str, list[dict[str, Any]]] = {evidence_id: [] for evidence_id in evidence_ids}
    for capture, sheet_name in zip(captures, sheet_names):
        anchors = _capture_annotation_anchor_rows(capture, use_textbox_annotation=use_textbox_annotation)
        if not anchors:
            for evidence_id in evidence_ids:
                result.setdefault(evidence_id, []).append({"sheet": sheet_name, "row": 1})
            continue
        for evidence_index, evidence_id in enumerate(evidence_ids, start=1):
            ref = refs_by_id.get(evidence_id)
            matched: list[dict[str, Any]] = []
            if ref is not None:
                scored = [
                    (_score_annotation_for_ref(ref, str(anchor.get("text") or "")), anchor)
                    for anchor in anchors
                ]
                max_score = max([score for score, _anchor in scored] or [0])
                matched = [anchor for score, anchor in scored if score > 0 and score == max_score]
            if not matched and len(anchors) == len(evidence_ids):
                matched = [anchors[evidence_index - 1]]
            if not matched:
                matched = anchors[:1]
            for anchor in matched:
                result.setdefault(evidence_id, []).append(
                    {
                        "sheet": sheet_name,
                        "row": int(anchor.get("row") or 1),
                        "annotation_index": anchor.get("annotation_index"),
                    }
                )
    return {key: value for key, value in result.items() if value}


def _status_match_text(*values: Any) -> str:
    return unicodedata.normalize("NFKC", " ".join(str(value or "") for value in values)).casefold()


def _display_result_status(result: Any, *context: Any) -> str:
    text = _status_match_text(result, *context)
    primary = _status_match_text(result)
    if not text.strip():
        return "N/A"

    follow_keywords = [
        "need follow-up",
        "need follow",
        "要フォロー",
        "判断できない",
        "判断不能",
        "判定できない",
        "判定不能",
        "結論付けられない",
        "結論づけられない",
        "確認できない",
        "未確認",
        "未判断",
        "未判定",
        "根拠不足",
        "証憑不足",
        "資料不足",
        "情報不足",
        "不明",
        "要確認",
        "追加確認",
        "cannot determine",
        "unable to determine",
        "inconclusive",
        "insufficient",
        "pending",
    ]
    na_keywords = ["n/a", "not applicable", "該当なし", "対象外", "非該当", "適用なし"]
    ok_negated_issue_keywords = [
        "不備なし",
        "不備無し",
        "不備はない",
        "不備はありません",
        "不備は認められない",
        "不備は認められなかった",
        "不備を認めない",
        "不一致なし",
        "不一致無し",
        "不一致はない",
        "差異なし",
        "差異無し",
        "差異はない",
        "問題なし",
        "問題はない",
        "問題はありません",
        "発見事項はない",
        "発見事項なし",
    ]
    ok_keywords = [
        "確認済",
        "確認済み",
        "良好",
        "整合",
        "一致",
        "適切",
        "承認済",
        "充足",
    ]
    ng_keywords = [
        "不備あり",
        "不備有り",
        "不備がある",
        "不備を認め",
        "不一致",
        "差異",
        "例外",
        "逸脱",
        "否認",
        "不適切",
        "エラー",
        "誤り",
        "問題あり",
        "発見事項あり",
    ]

    if any(key in primary for key in follow_keywords):
        return "Need Follow-up"
    if any(key in primary for key in na_keywords):
        return "N/A"
    if any(key in primary for key in ok_negated_issue_keywords):
        return "OK"
    if any(key in primary for key in ng_keywords):
        return "NG"
    if re.search(r"(^|[^a-z])ng([^a-z]|$)", primary) or any(key in primary for key in ["fail", "failed"]):
        return "NG"
    if re.search(r"(^|[^a-z])ok([^a-z]|$)", primary) or any(key in primary for key in ["pass", "passed"]):
        return "OK"
    if any(key in primary for key in ok_keywords):
        return "OK"

    if any(key in text for key in follow_keywords):
        return "Need Follow-up"
    if any(key in text for key in ok_negated_issue_keywords):
        return "OK"
    if any(key in text for key in ng_keywords):
        return "NG"
    if re.search(r"(^|[^a-z])ng([^a-z]|$)", text) or any(key in text for key in ["fail", "failed"]):
        return "NG"
    if re.search(r"(^|[^a-z])ok([^a-z]|$)", text) or any(key in text for key in ["pass", "passed"]):
        return "OK"
    if any(key in text for key in ok_keywords):
        return "OK"
    return "N/A"


def _result_fill(result: Any, *context: Any) -> str:
    status = _display_result_status(result, *context)
    if status == "OK":
        return COLOR_OK_FILL
    if status == "NG":
        return COLOR_NG_FILL
    if status == "Need Follow-up":
        return COLOR_FOLLOW_FILL
    return COLOR_NA_FILL


def _workpaper_note_text(view_plan: AuditWorkpaperViewPlan) -> str:
    notes = _clean_unique_texts(view_plan.notes)
    if notes:
        return "\n".join(f"・{note}" for note in notes)
    return "入力に明示された統括的な補足事項はありません。"


def _write_detail_sheets(
    wb: openpyxl.Workbook,
    *,
    view_plan: AuditWorkpaperViewPlan,
    refs: list[AuditEvidenceReference],
    capture_map: dict[str, list[str]],
    evidence_anchor_map: dict[str, list[dict[str, Any]]],
) -> tuple[list[openpyxl.worksheet.worksheet.Worksheet], dict[str, str]]:
    evidence_lookup = _evidence_by_id(refs)
    findings_by_id = {finding.id: finding for finding in view_plan.findings}
    sheets: list[openpyxl.worksheet.worksheet.Worksheet] = []
    detail_sheet_map: dict[str, str] = {}

    for detail in view_plan.detail_sections:
        sheet_name = _unique_sheet_title(wb, f"詳細_{detail.title or detail.id}")
        ws = wb.create_sheet(sheet_name)
        detail_sheet_map[detail.id] = sheet_name
        sheets.append(ws)
        ws.sheet_view.showGridLines = False
        for idx, width in enumerate([16, 22, 22, 28, 28, 24, 24, 24], start=1):
            ws.column_dimensions[get_column_letter(idx)].width = width
        _merge_text(
            ws,
            "A1:H1",
            detail.title or detail.id,
            fill=COLOR_DARK_GREEN,
            font=Font(bold=True, color="FFFFFF", size=14),
            alignment=Alignment(vertical="center"),
        )
        ws["A2"] = "監査調書へ戻る"
        ws["A2"].hyperlink = "#'監査調書'!A1"
        _apply_hyperlink_style(ws["A2"])

        row = 4
        _section_header(ws, row, "評価結果", "A{row}:H{row}")
        row += 1
        fields = [
            ("評価対象", detail.evaluation_target),
            ("評価観点", detail.viewpoint),
            ("評価結果", _display_result_status(detail.result, detail.judgment_reason)),
            ("判断理由", detail.judgment_reason),
        ]
        for label, value in fields:
            _write_wrapped_cell(ws, row, 1, label, fill=COLOR_HEADER_GREEN, bold=True)
            _merge_text(
                ws,
                f"B{row}:H{row}",
                str(value or ""),
                fill=_result_fill(detail.result, detail.judgment_reason) if label == "評価結果" else "FFFFFF",
            )
            ws.row_dimensions[row].height = max(24, _text_rows(str(value or ""), 95, min_rows=1, max_rows=4) * 16)
            row += 1

        row += 1
        _section_header(ws, row, "使用した根拠", "A{row}:H{row}")
        row += 1
        _write_header_row(ws, row, ["根拠ID", "説明", "ファイル", "証跡シート", "確認指示"], start_col=1)
        row += 1
        for evidence_id in detail.evidence_ids:
            ref = evidence_lookup.get(evidence_id)
            sheets_for_evidence = capture_map.get(evidence_id) or []
            values = [
                evidence_id,
                ref.description if ref else "",
                ref.file if ref else "",
                _evidence_anchor_label(evidence_id, capture_map, evidence_anchor_map),
                ref.capture_instruction if ref else "",
            ]
            for col, value in enumerate(values, start=1):
                cell = _write_wrapped_cell(ws, row, col, value)
                if col == 4:
                    _set_first_capture_hyperlink(cell, [evidence_id], capture_map, evidence_anchor_map)
            ws.row_dimensions[row].height = 42
            row += 1

        row += 1
        _section_header(ws, row, "確認できたこと", "A{row}:H{row}")
        row += 1
        confirmed_text = "\n".join(f"・{point}" for point in detail.confirmed_points) or "記載なし"
        _merge_text(ws, f"A{row}:H{row + 1}", confirmed_text, fill=COLOR_OK_FILL)
        row += 3
        _section_header(ws, row, "確認できていないこと・追加確認事項", "A{row}:H{row}")
        row += 1
        unconfirmed_points = list(detail.unconfirmed_points)
        for finding_id in detail.finding_ids:
            finding = findings_by_id.get(finding_id)
            if finding and finding.finding:
                unconfirmed_points.append(finding.finding)
        unconfirmed_text = "\n".join(f"・{point}" for point in unconfirmed_points) or "明示的な追加確認事項はありません。"
        _merge_text(ws, f"A{row}:H{row + 1}", unconfirmed_text, fill=COLOR_FOLLOW_FILL if unconfirmed_points else COLOR_PALE_GREEN)
    return sheets, detail_sheet_map


def _write_main_workpaper_sheet(
    wb: openpyxl.Workbook,
    *,
    view_plan: AuditWorkpaperViewPlan,
    story_plan: AuditStoryPlan,
    warnings: list[WorkpaperWarning],
    capture_map: dict[str, list[str]],
    evidence_anchor_map: dict[str, list[dict[str, Any]]],
) -> openpyxl.worksheet.worksheet.Worksheet:
    ws = wb.create_sheet(_unique_sheet_title(wb, "監査調書"), 0)
    _write_workpaper_title(ws, view_plan.title or story_plan.title, view_plan.subtitle or story_plan.subtitle)
    evidence_lookup = _evidence_by_id(story_plan.evidence)

    row = 4
    _section_header(ws, row, "評価結果", "A{row}:L{row}")
    row += 1
    evaluation = view_plan.evaluation_result
    overall_display_status = _display_result_status(
        evaluation.overall_status,
        evaluation.overall_conclusion,
        evaluation.evaluation_scope,
        evaluation.additional_confirmation,
    )
    _write_wrapped_cell(ws, row, 1, "総合評価", fill=COLOR_HEADER_GREEN, bold=True)
    _merge_text(
        ws,
        f"B{row}:D{row}",
        overall_display_status,
        fill=_result_fill(
            evaluation.overall_status,
            evaluation.overall_conclusion,
            evaluation.evaluation_scope,
            evaluation.additional_confirmation,
        ),
    )
    _merge_text(ws, f"E{row}:L{row}", "", fill=COLOR_PALE_GREEN)
    row += 1
    scope_text = evaluation.evaluation_scope or story_plan.subtitle or ""
    _write_wrapped_cell(ws, row, 1, "評価範囲", fill=COLOR_HEADER_GREEN, bold=True)
    _merge_text(ws, f"B{row}:L{row}", scope_text, fill="FFFFFF")
    ws.row_dimensions[row].height = max(48, _text_rows(scope_text, 120, min_rows=2, max_rows=6) * 16)
    row += 1
    summary_text = evaluation.overall_conclusion or story_plan.narrative_summary
    _write_wrapped_cell(ws, row, 1, "評価結果の要約", fill=COLOR_HEADER_GREEN, bold=True)
    _merge_text(ws, f"B{row}:L{row}", summary_text, fill=COLOR_PALE_GREEN)
    ws.row_dimensions[row].height = max(64, _text_rows(summary_text, 120, min_rows=3, max_rows=8) * 16)
    row += 1
    row += 1
    _section_header(ws, row, "主な根拠", "A{row}:L{row}")
    row += 1
    _write_header_row(ws, row, ["根拠ID", "リンク先", "ファイル"], start_col=1)
    _merge_text(
        ws,
        f"D{row}:L{row}",
        "根拠の説明",
        fill=COLOR_HEADER_GREEN,
        font=Font(bold=True, color=COLOR_TEXT),
        alignment=Alignment(wrap_text=True, vertical="center"),
    )
    row += 1
    primary_links = _evidence_links_for_ids(evaluation.primary_evidence_ids, capture_map, evidence_anchor_map)
    if not primary_links:
        _merge_text(ws, f"A{row}:L{row}", "主な根拠IDは明示されていません。", fill=COLOR_PALE_GREEN)
        row += 1
    else:
        for link in primary_links:
            evidence_id = str(link.get("evidence_id") or "")
            ref = evidence_lookup.get(evidence_id)
            description = ref.description or ref.capture_instruction if ref else ""
            values = [
                evidence_id,
                str(link.get("label") or evidence_id),
                ref.file if ref else "",
            ]
            for col, value in enumerate(values, start=1):
                cell = _write_wrapped_cell(ws, row, col, value, fill="FFFFFF")
                if col == 2 and link.get("target"):
                    cell.hyperlink = str(link["target"])
                    _apply_hyperlink_style(cell)
            _merge_text(ws, f"D{row}:L{row}", description, fill="FFFFFF")
            ws.row_dimensions[row].height = max(30, _text_rows(description, 95, min_rows=1, max_rows=3) * 16)
            row += 1

    row += 2
    _section_header(ws, row, "発見事項", "A{row}:L{row}")
    row += 1
    _write_header_row(ws, row, ["No"], start_col=1)
    _merge_text(
        ws,
        f"B{row}:L{row}",
        "発見事項",
        fill=COLOR_HEADER_GREEN,
        font=Font(bold=True, color=COLOR_TEXT),
        alignment=Alignment(wrap_text=True, vertical="center"),
    )
    row += 1
    findings = view_plan.findings
    if not findings:
        _write_wrapped_cell(ws, row, 1, "", fill=COLOR_OK_FILL)
        _merge_text(ws, f"B{row}:L{row}", "明示的な発見事項はありません。", fill=COLOR_OK_FILL)
        row += 1
    else:
        for idx, finding in enumerate(findings, start=1):
            if isinstance(finding, WorkpaperWarning):
                finding_text = finding.message
            else:
                finding_text = finding.finding
            _write_wrapped_cell(ws, row, 1, idx, fill=COLOR_PALE_GREEN, bold=True)
            _merge_text(ws, f"B{row}:L{row}", finding_text, fill=COLOR_NG_FILL)
            ws.row_dimensions[row].height = max(42, _text_rows(finding_text, 110, min_rows=2, max_rows=5) * 16)
            row += 1

    row += 2
    _section_header(ws, row, "観点ごと・評価対象ごとの評価結果", "A{row}:L{row}")
    row += 1
    _write_header_row(ws, row, ["No", "評価対象", "評価観点", "評価結果", "判断理由", "根拠ID", "リンク先", "ファイル"], start_col=1)
    row += 1
    if not view_plan.matrix_rows:
        _merge_text(ws, f"A{row}:L{row}", "入力に明示された評価マトリクス行はありません。", fill=COLOR_PALE_GREEN)
        row += 1
    else:
        for idx, matrix_row in enumerate(view_plan.matrix_rows, start=1):
            matrix_links = _evidence_links_for_ids(matrix_row.evidence_ids, capture_map, evidence_anchor_map) or [
                {"evidence_id": "", "label": "", "target": ""}
            ]
            for link in matrix_links:
                evidence_id = str(link.get("evidence_id") or "")
                ref = evidence_lookup.get(evidence_id)
                result_status = _display_result_status(matrix_row.result, matrix_row.rationale)
                values = [
                    idx,
                    matrix_row.evaluation_target,
                    matrix_row.viewpoint,
                    result_status,
                    matrix_row.rationale,
                    evidence_id,
                    str(link.get("label") or ""),
                    ref.file if ref else "",
                ]
                for col, value in enumerate(values, start=1):
                    cell = _write_wrapped_cell(
                        ws,
                        row,
                        col,
                        value,
                        fill=_result_fill(matrix_row.result, matrix_row.rationale) if col == 4 else None,
                        bold=col == 4,
                    )
                    if col == 7 and link.get("target"):
                        cell.hyperlink = str(link["target"])
                        _apply_hyperlink_style(cell)
                ws.row_dimensions[row].height = max(42, _text_rows(matrix_row.rationale, 58, min_rows=2, max_rows=5) * 16)
                row += 1

    row += 2
    _section_header(ws, row, "備考", "A{row}:L{row}")
    row += 1
    note_text = _workpaper_note_text(view_plan)
    _merge_text(ws, f"A{row}:L{row + 2}", note_text, fill=COLOR_PALE_GREEN)
    return ws


def _write_raw_input_sheet(
    wb: openpyxl.Workbook,
    *,
    plan: AuditStoryPlan,
    reference_payload: Any,
) -> openpyxl.worksheet.worksheet.Worksheet:
    ws = wb.create_sheet(_unique_sheet_title(wb, "原文入力"))
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 120
    _merge_text(
        ws,
        "A1:B1",
        "上流エージェント出力",
        fill=COLOR_DARK_GREEN,
        font=Font(bold=True, color="FFFFFF", size=14),
        alignment=Alignment(vertical="center"),
    )
    rows = [
        ("結果概要", plan.original_result_summary),
        ("根拠詳細", plan.original_evidence_detail),
        ("参照JSON", json.dumps(reference_payload, ensure_ascii=False, indent=2)),
        ("Story Plan", json.dumps(plan.model_dump(mode="json"), ensure_ascii=False, indent=2)),
    ]
    for idx, (label, text) in enumerate(rows, start=3):
        ws.cell(idx, 1, label)
        ws.cell(idx, 2, text)
        ws.cell(idx, 1).font = Font(bold=True, color=COLOR_TEXT)
        ws.cell(idx, 1).fill = PatternFill("solid", fgColor=COLOR_HEADER_GREEN)
        ws.cell(idx, 2).alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[idx].height = min(220, max(40, _text_rows(text, 120, max_rows=12) * 16))
    _style_range(
        ws,
        f"A3:B{len(rows) + 2}",
        border=_thin_grid_border(),
    )
    return ws


def _write_evidence_index_sheet(
    wb: openpyxl.Workbook,
    *,
    plan: AuditStoryPlan,
    capture_map: dict[str, list[str]],
    evidence_anchor_map: dict[str, list[dict[str, Any]]],
    capture_status: dict[str, Any],
) -> openpyxl.worksheet.worksheet.Worksheet:
    ws = wb.create_sheet(_unique_sheet_title(wb, "根拠一覧"))
    ws.sheet_view.showGridLines = False
    widths = [16, 28, 28, 48, 48, 10, 34, 20]
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    _merge_text(
        ws,
        "A1:H1",
        "根拠一覧",
        fill=COLOR_DARK_GREEN,
        font=Font(bold=True, color="FFFFFF", size=14),
    )
    headers = ["Evidence ID", "File", "Locator", "Description", "Capture Instruction", "Link No", "Capture Link", "Status"]
    for col, value in enumerate(headers, start=1):
        cell = ws.cell(3, col, value)
        cell.fill = PatternFill("solid", fgColor=COLOR_HEADER_GREEN)
        cell.font = Font(bold=True, color=COLOR_TEXT)
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        cell.border = _thin_grid_border()
    row_idx = 4
    for ref in plan.evidence:
        status = capture_status.get(ref.evidence_id, "not_requested")
        links = _evidence_link_targets(ref.evidence_id, capture_map, evidence_anchor_map)
        for link_no, link in enumerate(links, start=1):
            values = [
                ref.evidence_id,
                ref.file,
                json.dumps(ref.locator, ensure_ascii=False) if ref.locator else "",
                ref.description,
                ref.capture_instruction,
                link_no if link.get("target") else "",
                str(link.get("label") or ref.evidence_id),
                _capture_status_text(status),
            ]
            for col, value in enumerate(values, start=1):
                cell = ws.cell(row_idx, col, value)
                cell.alignment = Alignment(wrap_text=True, vertical="top")
                cell.border = _thin_grid_border()
                if col == 7 and link.get("target"):
                    cell.hyperlink = str(link["target"])
                    _apply_hyperlink_style(cell)
            ws.row_dimensions[row_idx].height = 46
            row_idx += 1
    return ws


def create_audit_workpaper_workbook(
    *,
    output_excel_path: str | Path,
    plan: AuditStoryPlan,
    view_plan: AuditWorkpaperViewPlan | None = None,
    reference_payload: Any,
    workbook_items: list[dict[str, Any]],
    warnings: list[WorkpaperWarning],
    thumbnail_map: dict[str, Path],
    csv_interpretation_llm: Any = None,
) -> Path:
    output_path = Path(output_excel_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    if wb.sheetnames:
        wb.remove(wb[wb.sheetnames[0]])
    sheet_drawings: dict[str, dict[str, list[dict[str, Any]]]] = {}
    capture_map: dict[str, list[str]] = {}
    evidence_anchor_map: dict[str, list[dict[str, Any]]] = {}
    capture_status: dict[str, Any] = {}

    for item in workbook_items:
        before = list(wb.sheetnames)
        item_type = str(item.get("type") or "").lower()
        if item_type == "csv":
            _add_csv_capture_sheets_to_workbook(
                wb,
                csv_path=item["csv_path"],
                instructions=item.get("instructions") or item.get("instruction") or "",
                sheet_drawings=sheet_drawings,
                output_excel_sheet_prefix=str(item.get("sheet_prefix") or "CSV"),
                csv_interpretation_llm=csv_interpretation_llm,
                plan_output_dir=output_path.parent / "csv_plans",
                include_raw_sheet=False,
            )
        elif item_type in {"image", "vision"}:
            captures = item.get("captures") or []
            if isinstance(captures, dict):
                captures = [captures]
            _add_annotation_capture_sheets_to_workbook(
                wb,
                captures=list(captures),
                sheet_drawings=sheet_drawings,
                sheet_name_prefix=str(item.get("sheet_name_prefix") or "Evidence"),
                use_shape_overlay=True,
                use_textbox_annotation=True,
            )
        after = [name for name in wb.sheetnames if name not in before]
        for evidence_id in item.get("evidence_ids") or []:
            capture_map.setdefault(str(evidence_id), []).extend(after)
            capture_status[str(evidence_id)] = {
                "sheet_count": len(after),
                "sheets": after,
                "match_count": item.get("match_count", ""),
            }
        if item_type in {"image", "vision"} and after:
            captures_for_anchors = item.get("captures") or []
            if isinstance(captures_for_anchors, dict):
                captures_for_anchors = [captures_for_anchors]
            anchor_map = _map_evidence_to_anchor_rows(
                captures=list(captures_for_anchors),
                sheet_names=after,
                evidence_ids=[str(evidence_id) for evidence_id in item.get("evidence_ids") or []],
                refs=plan.evidence,
                use_textbox_annotation=True,
            )
            for evidence_id, anchors in anchor_map.items():
                evidence_anchor_map.setdefault(evidence_id, []).extend(anchors)
        elif item_type == "csv" and after:
            for evidence_id in item.get("evidence_ids") or []:
                preferred = _preferred_capture_sheet(after)
                evidence_anchor_map.setdefault(str(evidence_id), []).append({"sheet": preferred, "row": 1})

    workpaper_view = _validate_workpaper_view_plan(
        view_plan or _fallback_workpaper_view_plan(story_plan=plan, warnings=warnings),
        story_plan=plan,
        warnings=warnings,
    )
    story_ws = _write_main_workpaper_sheet(
        wb,
        view_plan=workpaper_view,
        story_plan=plan,
        warnings=warnings,
        capture_map=capture_map,
        evidence_anchor_map=evidence_anchor_map,
    )
    index_ws = _write_evidence_index_sheet(
        wb,
        plan=plan,
        capture_map=capture_map,
        evidence_anchor_map=evidence_anchor_map,
        capture_status=capture_status,
    )
    raw_ws = _write_raw_input_sheet(wb, plan=plan, reference_payload=reference_payload)
    prelude = [story_ws, index_ws, raw_ws]
    wb._sheets = prelude + [ws for ws in wb._sheets if ws not in prelude]

    if not wb.sheetnames:
        wb.create_sheet("監査調書")
    wb.save(output_path)
    if sheet_drawings:
        _add_sheet_shapes_to_excel(output_path, sheet_drawings, output_path)
    return output_path


def _refs_by_key(refs: list[AuditEvidenceReference]) -> dict[str, list[AuditEvidenceReference]]:
    by_key: dict[str, list[AuditEvidenceReference]] = {}
    for ref in refs:
        if not ref.file:
            continue
        by_key.setdefault(_reference_key(ref), []).append(ref)
        if ref.locator.get("page") in (None, ""):
            by_key.setdefault(Path(ref.file).name, []).append(ref)
    return by_key


def _matching_refs_for_item(item: dict[str, Any], refs_by_key: dict[str, list[AuditEvidenceReference]]) -> list[AuditEvidenceReference]:
    matched: list[AuditEvidenceReference] = []
    seen: set[str] = set()
    # Use the same candidate resolver as instruction_map routing by trying a temporary map.
    for key, refs in refs_by_key.items():
        instructions = resolve_instructions_for_item(
            global_instruction="",
            instruction_map={key: ["x"]},
            item=item,
        )
        if not instructions:
            continue
        for ref in refs:
            if ref.evidence_id not in seen:
                matched.append(ref)
                seen.add(ref.evidence_id)
    return matched


def _source_paths_for_capture(refs: list[AuditEvidenceReference], source_paths: list[Path]) -> list[Path]:
    selected: list[Path] = []
    seen: set[Path] = set()
    for ref in refs:
        path = _resolve_source_by_reference(ref, source_paths)
        if path and path.suffix.lower() in SUPPORTED_CAPTURE_SUFFIXES and path not in seen:
            selected.append(path)
            seen.add(path)
    return selected


def run_audit_workpaper(
    *,
    sources: list[Path],
    result_summary: str,
    evidence_detail: str,
    reference_json: str | dict[str, Any] | list[Any] | None,
    output_dir: Path,
    model: str = "gpt-5.4",
    image_detail: str = "high",
    dpi: int = 240,
    use_table_structure_overlay: bool = True,
    thin_table_structure_guides: bool = False,
    use_refinement_comparison: bool = True,
    refinement_modes: list[str] | None = None,
    use_draft_box_review: bool = False,
    capture_max_workers: int = 1,
    trace_llm: bool = True,
) -> dict[str, Any]:
    run_started_at = _runtime_now_iso()
    run_started_perf = time.perf_counter()
    timing_steps: list[dict[str, Any]] = []
    try:
        capture_max_workers = int(capture_max_workers)
    except (TypeError, ValueError):
        capture_max_workers = 1
    capture_max_workers = max(1, capture_max_workers)
    output_dir.mkdir(parents=True, exist_ok=True)
    prepare_step, prepare_started = _begin_timing_step("prepare_inputs")
    source_paths = [Path(source) for source in sources]
    for source in source_paths:
        if not source.exists():
            raise FileNotFoundError(source)
    reference_payload = _coerce_json(reference_json)
    refs = load_audit_references(reference_payload)
    llm = build_llm(model)
    _finish_timing_step(
        timing_steps,
        prepare_step,
        prepare_started,
        source_count=len(source_paths),
        evidence_reference_count=len(refs),
        model=model,
        capture_max_workers=capture_max_workers,
    )

    llm_trace_token = None
    llm_trace_path = output_dir / "llm_trace.json"
    timings_path = output_dir / "timings.json"
    review_output_path = output_dir / "workpaper_view_plan_review.json"
    if trace_llm:
        llm_trace = LLMTraceCollector(run_id=output_dir.name)
        llm_trace_token = set_current_llm_trace(llm_trace)
    else:
        llm_trace = None
    active_llm_trace = llm_trace or get_current_llm_trace()

    try:
        step, started = _begin_timing_step("audit_story_plan")
        plan = build_audit_story_plan(
            llm=llm,
            result_summary=result_summary,
            evidence_detail=evidence_detail,
            refs=refs,
            source_paths=source_paths,
        )
        _finish_timing_step(
            timing_steps,
            step,
            started,
            block_count=len(plan.blocks),
            evidence_count=len(plan.evidence),
        )
        step, started = _begin_timing_step("validate_audit_inputs")
        warnings = validate_audit_inputs(refs=refs, source_paths=source_paths, plan=plan)
        for warning_text in plan.warnings:
            if _is_non_warning_text(warning_text):
                continue
            warnings.append(WorkpaperWarning(severity="warning", code="story_plan_warning", message=warning_text))
        _finish_timing_step(timing_steps, step, started, warning_count=len(warnings))
        view_plan = build_audit_workpaper_view_plan(
            llm=llm,
            story_plan=plan,
            refs=plan.evidence,
            source_paths=source_paths,
            warnings=warnings,
            review_output_path=review_output_path,
            timing_steps=timing_steps,
        )

        step, started = _begin_timing_step("expand_capture_sources")
        instruction_map = build_instruction_map_from_references(plan.evidence)
        capture_sources = _source_paths_for_capture(plan.evidence, source_paths)
        expanded_items = _expand_capture_sources(capture_sources, output_dir=output_dir, dpi=dpi)
        _json_dump(output_dir / "expanded_inputs.json", [
            {key: str(value) if isinstance(value, Path) else value for key, value in item.items()}
            for item in expanded_items
        ])
        _json_dump(output_dir / "story_plan.json", plan)
        _json_dump(output_dir / "workpaper_view_plan.json", view_plan)
        _json_dump(output_dir / "reference_payload.json", reference_payload)
        _finish_timing_step(
            timing_steps,
            step,
            started,
            capture_source_count=len(capture_sources),
            expanded_item_count=len(expanded_items),
        )

        workbook_items: list[dict[str, Any]] = []
        item_payloads: list[dict[str, Any]] = []
        thumbnail_map: dict[str, Path] = {}
        refs_by_key = _refs_by_key(plan.evidence)

        def _serializable_capture_item(item: dict[str, Any]) -> dict[str, Any]:
            return {key: str(value) if isinstance(value, Path) else value for key, value in item.items()}

        def _process_capture_item(item_index: int, item: dict[str, Any]) -> dict[str, Any]:
            item_step, item_started = _begin_timing_step(
                f"capture_item_{item_index:03d}",
                item_type=str(item.get("type") or ""),
                path=str(item.get("path") or ""),
                source_name=str(item.get("source_name") or ""),
                page_number=item.get("page_number"),
            )
            result: dict[str, Any] = {
                "item_index": item_index,
                "workbook_items": [],
                "item_payloads": [],
                "thumbnail_map": {},
                "warnings": [],
                "timing_step": item_step,
            }
            trace_token = set_current_llm_trace(active_llm_trace) if active_llm_trace is not None else None
            item_type = str(item.get("type") or "")
            item_path = Path(item["path"])
            try:
                matched_refs = _matching_refs_for_item(item, refs_by_key)
                item_instructions = resolve_instructions_for_item(
                    global_instruction="",
                    instruction_map=instruction_map,
                    item=item,
                )
                if not item_instructions:
                    result["item_payloads"].append(
                        {
                            **_serializable_capture_item(item),
                            "status": "skipped_no_reference_instruction",
                        }
                    )
                    _finish_timing_step(
                        None,
                        item_step,
                        item_started,
                        status="skipped_no_reference_instruction",
                        evidence_ids=[],
                    )
                    return result
                evidence_ids = [ref.evidence_id for ref in matched_refs] or [
                    _short_text(instr.split(":", 1)[0], 20) for instr in item_instructions
                ]
                if item_type == "csv":
                    prefix = f"CSV_{'_'.join(evidence_ids)[:18]}_{re_safe(item_path.stem)[:8]}"
                    result["workbook_items"].append(
                        {
                            "type": "csv",
                            "csv_path": item_path,
                            "instructions": item_instructions,
                            "sheet_prefix": prefix,
                            "evidence_ids": evidence_ids,
                        }
                    )
                    result["item_payloads"].append(
                        {
                            **_serializable_capture_item(item),
                            "executor": "csv_sheet_geometry",
                            "status": "queued_for_workpaper",
                            "evidence_ids": evidence_ids,
                        }
                    )
                    _finish_timing_step(
                        None,
                        item_step,
                        item_started,
                        executor="csv_sheet_geometry",
                        status="queued_for_workpaper",
                        evidence_ids=evidence_ids,
                        instruction_count=len(item_instructions),
                    )
                    return result
                if item_type != "image":
                    result["item_payloads"].append(
                        {
                            **_serializable_capture_item(item),
                            "executor": "unsupported",
                            "status": "skipped",
                            "evidence_ids": evidence_ids,
                        }
                    )
                    _finish_timing_step(
                        None,
                        item_step,
                        item_started,
                        executor="unsupported",
                        status="skipped",
                        evidence_ids=evidence_ids,
                    )
                    return result

                item_instruction = _join_item_instructions(item_instructions)
                item_dir = output_dir / "items" / f"{item_index:03d}_{re_safe(item.get('sheet_prefix') or item_path.stem)}"
                item_route = route_task(
                    instruction=item_instruction,
                    sources=[item_path],
                    llm=None,
                    use_llm=False,
                    model_name="",
                )
                _json_dump(item_dir / "task_route.json", item_route)
                locator_llm = build_llm(model) if capture_max_workers > 1 else llm
                annotation, meta = annotate_source_with_vision_targets(
                    llm=locator_llm,
                    source=item_path,
                    instruction=item_instruction,
                    route=item_route,
                    output_dir=item_dir / "vision_target_locator",
                    image_detail=image_detail,
                    dpi=int(item_route.plan.route.downstream.render_dpi or dpi),
                    use_table_structure_overlay=use_table_structure_overlay,
                    thin_table_structure_guides=thin_table_structure_guides,
                    use_box_refinement=False,
                    use_refinement_comparison=use_refinement_comparison,
                    refinement_modes=refinement_modes if refinement_modes is not None else list(DEFAULT_REFINEMENT_MODES),
                    use_draft_box_review=use_draft_box_review,
                )
                captures = capture_entries_from_vision_result(
                    instruction=item_instruction,
                    annotation=annotation,
                    meta=meta,
                    use_refinement_comparison=use_refinement_comparison,
                    source_label=", ".join(evidence_ids),
                )
                for idx, capture in enumerate(captures, start=1):
                    capture["sheet_name"] = _sheet_title(f"{'_'.join(evidence_ids)[:18]}_{idx}", "Evidence")
                    capture["description"] = (
                        f"Story evidence {', '.join(evidence_ids)}\n"
                        f"{capture.get('description') or item_instruction}"
                    )
                for evidence_id in evidence_ids:
                    boxed_path = Path(str(meta.get("boxed_image") or annotation.image_path))
                    if boxed_path.exists():
                        result["thumbnail_map"][evidence_id] = boxed_path
                result["workbook_items"].append(
                    {
                        "type": "vision",
                        "captures": captures,
                        "sheet_name_prefix": f"Evidence_{'_'.join(evidence_ids)[:18]}",
                        "evidence_ids": evidence_ids,
                        "match_count": len(annotation.annotations),
                    }
                )
                if not annotation.annotations:
                    for evidence_id in evidence_ids:
                        result["warnings"].append(
                            WorkpaperWarning(
                                severity="warning",
                                code="capture_zero_boxes",
                                evidence_id=evidence_id,
                                file=item_path.name,
                                message=f"No visual boxes were returned for {evidence_id}.",
                            )
                        )
                result["item_payloads"].append(
                    {
                        **_serializable_capture_item(item),
                        "executor": "vision_target_locator",
                        "status": "ok",
                        "evidence_ids": evidence_ids,
                        "match_count": len(annotation.annotations),
                        "manifest_json": str(meta.get("manifest_path") or ""),
                        "boxed_image": str(meta.get("boxed_image") or annotation.image_path),
                        "base_image": str(meta.get("base_image") or annotation.original_image_path),
                    }
                )
                _finish_timing_step(
                    None,
                    item_step,
                    item_started,
                    executor="vision_target_locator",
                    status="ok",
                    evidence_ids=evidence_ids,
                    match_count=len(annotation.annotations),
                    capture_count=len(captures),
                )
                return result
            except Exception as exc:
                _finish_timing_step(
                    None,
                    item_step,
                    item_started,
                    status="error",
                    error_type=type(exc).__name__,
                    error=str(exc),
                )
                raise
            finally:
                if trace_token is not None:
                    reset_current_llm_trace(trace_token)

        process_step, process_started = _begin_timing_step(
            "process_capture_items",
            capture_max_workers=capture_max_workers,
            item_count=len(expanded_items),
        )
        if capture_max_workers > 1 and len(expanded_items) > 1:
            item_results: list[dict[str, Any]] = []
            with ThreadPoolExecutor(max_workers=capture_max_workers) as executor:
                futures = {
                    executor.submit(_process_capture_item, item_index, item): item_index
                    for item_index, item in enumerate(expanded_items, start=1)
                }
                for future in as_completed(futures):
                    item_results.append(future.result())
        else:
            item_results = [
                _process_capture_item(item_index, item)
                for item_index, item in enumerate(expanded_items, start=1)
            ]
        item_results.sort(key=lambda result: int(result.get("item_index") or 0))
        for item_result in item_results:
            workbook_items.extend(item_result.get("workbook_items") or [])
            item_payloads.extend(item_result.get("item_payloads") or [])
            thumbnail_map.update(item_result.get("thumbnail_map") or {})
            warnings.extend(item_result.get("warnings") or [])
            if item_result.get("timing_step"):
                timing_steps.append(item_result["timing_step"])
        _finish_timing_step(
            timing_steps,
            process_step,
            process_started,
            status="ok",
            processed_item_count=len(item_results),
            workbook_item_count=len(workbook_items),
        )

        output_excel = output_dir / "audit_workpaper.xlsx"
        step, started = _begin_timing_step("create_audit_workpaper_workbook")
        create_audit_workpaper_workbook(
            output_excel_path=output_excel,
            plan=plan,
            view_plan=view_plan,
            reference_payload=reference_payload,
            workbook_items=workbook_items,
            warnings=warnings,
            thumbnail_map=thumbnail_map,
            csv_interpretation_llm=llm,
        )
        _finish_timing_step(
            timing_steps,
            step,
            started,
            workbook_item_count=len(workbook_items),
            output_excel=str(output_excel),
        )
        timings = _timings_payload(
            run_id=output_dir.name,
            started_at=run_started_at,
            started_perf=run_started_perf,
            timing_steps=timing_steps,
        )
        _json_dump(timings_path, timings)

        manifest = {
            "result_summary": result_summary,
            "evidence_detail": evidence_detail,
            "sources": [str(path) for path in source_paths],
            "capture_sources": [str(path) for path in capture_sources],
            "output_dir": str(output_dir),
            "model": model,
            "image_detail": image_detail,
            "capture_max_workers": capture_max_workers,
            "story_plan_json": str(output_dir / "story_plan.json"),
            "workpaper_view_plan_json": str(output_dir / "workpaper_view_plan.json"),
            "reference_payload_json": str(output_dir / "reference_payload.json"),
            "expanded_inputs_json": str(output_dir / "expanded_inputs.json"),
            "audit_workpaper": str(output_excel),
            "workpaper_view_plan_review_json": str(review_output_path),
            "timings_json": str(timings_path),
            "llm_trace_json": str(llm_trace_path),
            "timings": timings,
            "instruction_map": instruction_map,
            "warnings": [warning.model_dump(mode="json") for warning in warnings],
            "items": item_payloads,
        }
        _json_dump(output_dir / "manifest.json", manifest)
        return manifest
    finally:
        if llm_trace is not None:
            llm_trace.finish_run(started_perf=run_started_perf)
            _json_dump(llm_trace_path, llm_trace.to_json())
        if llm_trace_token is not None:
            reset_current_llm_trace(llm_trace_token)


def _main() -> None:
    parser = argparse.ArgumentParser(description="Create a story-first audit workpaper from upstream agent output.")
    try:
        default_capture_max_workers = int(os.getenv("AUDIT_WORKPAPER_CAPTURE_MAX_WORKERS") or "1")
    except ValueError:
        default_capture_max_workers = 1
    parser.add_argument("--source", action="append", required=True, help="Source PDF/image/CSV. May be specified multiple times.")
    parser.add_argument("--result-summary", default="", help="Free-form result summary.")
    parser.add_argument("--evidence-detail", default="", help="Free-form evidence detail.")
    parser.add_argument("--reference-json", required=True, help="Reference JSON string or JSON file path.")
    parser.add_argument("--output-dir", default="")
    parser.add_argument("--model", default=os.getenv("CAPTURE_LLM_MODEL", "gpt-5.4"))
    parser.add_argument("--image-detail", default="high")
    parser.add_argument("--no-refinement-comparison", action="store_true")
    parser.add_argument("--use-draft-box-review", action="store_true")
    parser.add_argument(
        "--capture-max-workers",
        type=int,
        default=default_capture_max_workers,
        help="Maximum parallel workers for image/PDF capture item processing. Default: 1.",
    )
    args = parser.parse_args()

    output_dir = Path(args.output_dir) if args.output_dir else Path("data/output/audit_workpaper") / (
        time.strftime("%Y%m%d_%H%M%S") + "_" + uuid.uuid4().hex[:8]
    )
    manifest = run_audit_workpaper(
        sources=[Path(source) for source in args.source],
        result_summary=args.result_summary,
        evidence_detail=args.evidence_detail,
        reference_json=args.reference_json,
        output_dir=output_dir,
        model=args.model,
        image_detail=args.image_detail,
        use_refinement_comparison=not args.no_refinement_comparison,
        use_draft_box_review=args.use_draft_box_review,
        capture_max_workers=args.capture_max_workers,
    )
    print(json.dumps(manifest, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    _main()
