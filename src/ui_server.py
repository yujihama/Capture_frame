from __future__ import annotations

import argparse
import html
import json
import os
import re
import shutil
import threading
import time
import uuid
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import quote, unquote, urlparse

from PIL import Image
from pydantic import BaseModel

from src.audit_workpaper import run_audit_workpaper
from src.capture_poc import (
    AnnotationInfo,
    AnnotationResult,
    BoundingBox,
    annotate_image_with_llm_red_boxes,
    create_capture_workbook_from_annotation_results,
    render_pdf_to_png_pages,
)
from src.llm_trace import LLMTraceCollector, reset_current_llm_trace, set_current_llm_trace
from src.task_executors import annotate_pdf_with_text_geometry, create_csv_capture_workbook
from src.task_router import route_task
from src.utils import build_llm
from src.vision_target_probe import (
    DEFAULT_REFINEMENT_MODES,
    REFINEMENT_MODE_LABELS,
    _load_instruction_map,
    _run_sources_probe_impl,
    annotate_source_with_vision_targets,
)


ROOT = Path(__file__).resolve().parents[1]
RUN_ROOT = ROOT / "data" / "output" / "ui_runs"
IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"}


def _safe_filename(name: str, *, fallback: str = "upload") -> str:
    name = Path(name or fallback).name
    stem = re.sub(r"[^A-Za-z0-9_.-]+", "_", Path(name).stem).strip("._") or fallback
    suffix = re.sub(r"[^A-Za-z0-9.]+", "", Path(name).suffix)[:12]
    return f"{stem[:80]}{suffix}"


def _is_relative_to(path: Path, parent: Path) -> bool:
    try:
        path.resolve().relative_to(parent.resolve())
        return True
    except ValueError:
        return False


def _file_url(path: str | Path | None) -> str:
    if not path:
        return ""
    path = Path(path)
    if not path.is_absolute():
        path = (ROOT / path).resolve()
    try:
        rel = path.resolve().relative_to(ROOT.resolve())
    except ValueError:
        return ""
    return "/files/" + quote(rel.as_posix())


def _workspace_path(path: str | Path) -> str:
    path = Path(path)
    if not path.is_absolute():
        path = (ROOT / path).resolve()
    try:
        return path.resolve().relative_to(ROOT.resolve()).as_posix()
    except ValueError:
        return str(path)


def _jsonable(value):
    if isinstance(value, BaseModel):
        return value.model_dump(mode="json")
    if isinstance(value, Path):
        return str(value)
    if isinstance(value, dict):
        return {key: _jsonable(item) for key, item in value.items()}
    if isinstance(value, list):
        return [_jsonable(item) for item in value]
    return value


def _write_json(path: Path, payload: object) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(_jsonable(payload), ensure_ascii=False, indent=2), encoding="utf-8")


def _collect_run_files(run_dir: Path) -> list[dict[str, object]]:
    files: list[dict[str, object]] = []
    for path in sorted(item for item in run_dir.rglob("*") if item.is_file()):
        rel = path.relative_to(run_dir).as_posix()
        files.append(
            {
                "path": rel,
                "workspace_path": _workspace_path(path),
                "size_bytes": path.stat().st_size,
                "url": _file_url(path),
            }
        )
    return files


def _annotation_result_from_vision_json(
    *,
    result_path: str | Path,
    base_image: str | Path,
    boxed_image: str | Path | None = None,
) -> AnnotationResult | None:
    result_path = Path(result_path)
    base_image = Path(base_image)
    if not result_path.is_file() or not base_image.is_file():
        return None
    data = json.loads(result_path.read_text(encoding="utf-8"))
    annotations: list[AnnotationInfo] = []
    for match in data.get("matches") or []:
        if not isinstance(match, dict) or not isinstance(match.get("box"), dict):
            continue
        box = match["box"]
        try:
            phrase = (
                f"target[{match.get('target_index', 0)}] "
                f"{match.get('target_label') or match.get('target_role') or match.get('evidence_role') or ''}"
            ).strip()
            annotations.append(
                AnnotationInfo(
                    phrase=phrase,
                    reason=str(match.get("reason") or ""),
                    box=BoundingBox(
                        x1=int(round(float(box.get("x1", 0)))),
                        y1=int(round(float(box.get("y1", 0)))),
                        x2=int(round(float(box.get("x2", 0)))),
                        y2=int(round(float(box.get("y2", 0)))),
                    ),
                )
            )
        except Exception:
            continue
    with Image.open(base_image) as im:
        width, height = im.size
    boxed_path = Path(boxed_image) if boxed_image else base_image
    return AnnotationResult(
        image_path=boxed_path if boxed_path.exists() else base_image,
        original_image_path=base_image,
        annotations=annotations,
        image_width=width,
        image_height=height,
    )


def _capture_entry_from_annotation(
    *,
    sheet_name: str,
    description: str,
    annotation_result: AnnotationResult,
    image_path: str | Path | None = None,
) -> dict[str, object]:
    return {
        "sheet_name": sheet_name,
        "description": description,
        "image_path": str(image_path or annotation_result.original_image_path or annotation_result.image_path),
        "annotation_result": annotation_result,
    }


def _parse_bool(value: str | bytes | None, default: bool = False) -> bool:
    if value is None:
        return default
    if isinstance(value, bytes):
        value = value.decode("utf-8", errors="ignore")
    return str(value).strip().lower() in {"1", "true", "yes", "on", "y"}


def _parse_positive_int(value: str | bytes | None, default: int = 1) -> int:
    if value is None:
        return default
    if isinstance(value, bytes):
        value = value.decode("utf-8", errors="ignore")
    try:
        return max(1, int(str(value).strip()))
    except ValueError:
        return default


def _parse_multipart(content_type: str, body: bytes) -> tuple[dict[str, str], dict[str, list[tuple[str, bytes]]]]:
    match = re.search(r'boundary="?([^";]+)"?', content_type)
    if not match:
        raise ValueError("multipart boundary is missing")
    boundary = ("--" + match.group(1)).encode("utf-8")
    fields: dict[str, str] = {}
    files: dict[str, list[tuple[str, bytes]]] = {}
    for raw_part in body.split(boundary):
        part = raw_part.strip(b"\r\n")
        if not part or part == b"--":
            continue
        if part.endswith(b"--"):
            part = part[:-2].rstrip(b"\r\n")
        header_blob, sep, payload = part.partition(b"\r\n\r\n")
        if not sep:
            continue
        headers = header_blob.decode("utf-8", errors="replace")
        disposition = ""
        for line in headers.splitlines():
            if line.lower().startswith("content-disposition:"):
                disposition = line
                break
        name_match = re.search(r'name="([^"]+)"', disposition)
        if not name_match:
            continue
        name = name_match.group(1)
        filename_match = re.search(r'filename="([^"]*)"', disposition)
        payload = payload.rstrip(b"\r\n")
        if filename_match and filename_match.group(1):
            files.setdefault(name, []).append((filename_match.group(1), payload))
        else:
            fields[name] = payload.decode("utf-8", errors="replace")
    return fields, files


INDEX_HTML = r"""<!doctype html>
<html lang="ja">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Capture Frame Task Router</title>
  <style>
    :root {
      --bg: #f6f7f9;
      --panel: #ffffff;
      --muted-panel: #f1f4f7;
      --text: #1f2933;
      --muted: #637083;
      --line: #d7dee7;
      --accent: #1565c0;
      --danger: #b42318;
      --shadow: 0 14px 35px rgba(35, 47, 62, .10);
      font-family: Inter, "Segoe UI", system-ui, -apple-system, BlinkMacSystemFont, sans-serif;
    }
    * { box-sizing: border-box; }
    body { margin: 0; background: var(--bg); color: var(--text); font-size: 14px; line-height: 1.5; }
    header {
      height: 64px; display: flex; align-items: center; justify-content: space-between;
      padding: 0 28px; background: #fff; border-bottom: 1px solid var(--line);
    }
    .brand { font-size: 18px; font-weight: 700; }
    .status { color: var(--muted); font-size: 13px; }
    main { display: grid; grid-template-columns: minmax(360px, 440px) minmax(0, 1fr); gap: 20px; padding: 20px; max-width: 1480px; margin: 0 auto; }
    .panel { background: var(--panel); border: 1px solid var(--line); border-radius: 8px; box-shadow: var(--shadow); }
    .left { padding: 18px; align-self: start; position: sticky; top: 16px; }
    .right { min-height: calc(100vh - 104px); overflow: hidden; }
    h2 { font-size: 15px; margin: 0 0 14px; }
    h3 { font-size: 13px; margin: 14px 0 8px; color: #344054; }
    label { display: block; font-weight: 650; margin: 13px 0 6px; }
    input[type="file"], select, textarea {
      width: 100%; border: 1px solid var(--line); background: #fff; border-radius: 6px;
      padding: 10px 11px; color: var(--text); font: inherit;
    }
    textarea { min-height: 120px; resize: vertical; }
    .grid2 { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; }
    .check { display: flex; align-items: center; gap: 9px; padding-top: 9px; color: #344054; font-weight: 500; }
    .check input { width: 16px; height: 16px; }
    button { margin-top: 18px; width: 100%; border: 0; border-radius: 6px; background: var(--accent); color: white; font-weight: 700; padding: 12px 14px; cursor: pointer; }
    button:disabled { opacity: .55; cursor: wait; }
    .tabs { display: flex; gap: 2px; padding: 12px 12px 0; border-bottom: 1px solid var(--line); background: #fff; }
    .tab { border: 1px solid transparent; border-bottom: 0; background: transparent; color: var(--muted); padding: 9px 12px; border-radius: 6px 6px 0 0; cursor: pointer; font-weight: 650; width: auto; margin: 0; }
    .tab.active { color: var(--accent); background: var(--muted-panel); border-color: var(--line); }
    .content { padding: 16px; }
    .cards { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 10px; margin-bottom: 14px; }
    .card { border: 1px solid var(--line); border-radius: 8px; padding: 12px; background: #fff; min-height: 82px; }
    .card .k { color: var(--muted); font-size: 12px; }
    .card .v { margin-top: 6px; font-size: 15px; font-weight: 750; word-break: break-word; }
    .pill { display: inline-flex; align-items: center; padding: 3px 8px; border-radius: 999px; background: #e8f1fb; color: #0f4f95; font-size: 12px; font-weight: 700; margin: 2px 4px 2px 0; }
    .warn { color: var(--danger); background: #fff4f2; border: 1px solid #ffd6d1; padding: 10px; border-radius: 6px; margin: 10px 0; }
    pre { margin: 0; padding: 12px; background: #111827; color: #e5e7eb; border-radius: 8px; overflow: auto; max-height: 620px; font-size: 12px; line-height: 1.45; }
    .image-grid { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 14px; }
    .image-box { border: 1px solid var(--line); border-radius: 8px; overflow: hidden; background: #fff; }
    .image-box .caption { padding: 9px 11px; border-bottom: 1px solid var(--line); font-weight: 700; color: #344054; }
    .image-box .caption .note { display: block; margin-top: 3px; color: var(--muted); font-weight: 500; font-size: 12px; }
    .image-box img { display: block; width: 100%; height: auto; background: #fff; }
    .image-help { margin: 0 0 12px; color: var(--muted); font-size: 13px; }
    .mode-section { margin: 18px 0; border: 1px solid var(--line); border-radius: 8px; background: #fff; padding: 12px; }
    .mode-section h3 { margin-top: 0; }
    .mode-meta { display: flex; flex-wrap: wrap; gap: 8px; margin: 0 0 10px; }
    .mode-meta a { color: var(--accent); font-weight: 700; text-decoration: none; }
    details.debug-images { margin-top: 16px; border: 1px solid var(--line); border-radius: 8px; background: #fff; padding: 10px; }
    details.debug-images summary { cursor: pointer; font-weight: 700; color: #344054; }
    details.debug-images .image-grid { margin-top: 12px; }
    .empty { padding: 42px 16px; color: var(--muted); text-align: center; }
    .targets, .artifacts { display: grid; gap: 8px; margin: 8px 0 12px; }
    .artifacts { grid-template-columns: repeat(2, minmax(0, 1fr)); }
    .target, .artifact { border: 1px solid var(--line); border-radius: 8px; padding: 10px; background: #fff; word-break: break-word; }
    .target strong, .artifact strong { display: block; margin-bottom: 3px; }
    .artifact a { color: var(--accent); font-weight: 700; text-decoration: none; }
    .artifact code { font-family: Consolas, "SFMono-Regular", monospace; font-size: 12px; color: #344054; }
    .small { color: var(--muted); font-size: 12px; }
    @media (max-width: 960px) {
      main { grid-template-columns: 1fr; padding: 12px; }
      .left { position: static; }
      .cards, .image-grid, .artifacts { grid-template-columns: 1fr; }
      header { padding: 0 16px; }
    }
  </style>
</head>
<body>
  <header>
    <div class="brand">Capture Frame Task Router</div>
    <div class="status" id="status">Ready</div>
  </header>
  <main>
    <section class="panel left">
      <h2>入力</h2>
      <form id="form">
        <label for="file">ファイル</label>
        <input id="file" name="file" type="file" multiple required />

        <label class="check"><input type="checkbox" name="audit_workpaper" /> 監査調書モード</label>

        <label for="instruction">指示 / 通常モード用</label>
        <textarea id="instruction" name="instruction" placeholder="例: 6月の管理部の達成％を確認した"></textarea>

        <label for="instruction_map">ソース別指示JSON（任意）</label>
        <textarea id="instruction_map" name="instruction_map" placeholder='例: {"report.pdf#page=2":"6月の達成％を確認した","sales.csv":["部署が営業でステータスを承認済でフィルターして、売上の合計金額を確認する"]}'></textarea>
        <div class="small">未指定のソースには上の共通指示を使います。キーはファイル名、PDFページキー、レンダリング後ページ名などを指定できます。</div>

        <label for="result_summary">結果概要（監査調書モード）</label>
        <textarea id="result_summary" name="result_summary" placeholder="上流エージェントが出力した評価結果の自由記述"></textarea>

        <label for="evidence_detail">根拠詳細（監査調書モード）</label>
        <textarea id="evidence_detail" name="evidence_detail" placeholder="上流エージェントが出力した根拠説明の自由記述"></textarea>

        <label for="reference_json">参照ファイルごとの参照箇所JSON（監査調書モード）</label>
        <textarea id="reference_json" name="reference_json" placeholder='例: {"references":[{"evidence_id":"E-001","file":"audit_summary.pdf","page":1,"description":"KPI表の6月Administration行","capture_instruction":"6月Administrationの達成率と承認ステータスを示す"}]}'></textarea>
        <div class="small">調書モードでは、このJSONを根拠キャプチャの一次情報として使います。本文構成は結果概要と根拠詳細から自律的に作ります。</div>

        <div class="grid2">
          <div>
            <label for="model">モデル</label>
            <select id="model" name="model">
              <option value="gpt-5.4-mini">gpt-5.4-mini</option>
              <option value="gpt-5.4" selected>gpt-5.4</option>
              <option value="gpt-5.2">gpt-5.2</option>
              <option value="gpt-5.5">gpt-5.5</option>
            </select>
          </div>
          <div>
            <label for="detail">画像 detail</label>
            <select id="detail" name="detail">
              <option value="high">high</option>
              <option value="original">original</option>
              <option value="auto">auto</option>
              <option value="low">low</option>
            </select>
          </div>
          <div>
            <label for="capture_max_workers">Capture max workers</label>
            <input id="capture_max_workers" name="capture_max_workers" type="number" min="1" step="1" value="1" />
          </div>
        </div>

        <label class="check"><input type="checkbox" name="run_detection" checked /> 画像/PDFで赤枠検出も実行</label>
        <label class="check"><input type="checkbox" name="use_candidate_guides" checked /> グリッド + 候補境界ヒントを使用</label>
        <h3>比較モード</h3>
        <div class="small">比較モードを選ぶと、1回目の広め仮枠を自動生成し、各モードの2回目入力と結果を個別に保存します。</div>
        <label class="check"><input type="checkbox" name="use_draft_box_review" /> Pass 1.5 draft-box QA before modes</label>
        <label class="check"><input type="checkbox" name="refinement_mode_full_overlay" /> Full overlay（仮枠 + 全体ガイド）</label>
        <label class="check"><input type="checkbox" name="refinement_mode_crop_zoom" checked /> Crop zoom（仮枠 + クロップ拡大）</label>

        <button id="submit" type="submit">実行</button>
      </form>
    </section>

    <section class="panel right">
      <div class="tabs">
        <button class="tab active" data-tab="summary" type="button">Summary</button>
        <button class="tab" data-tab="images" type="button">Images</button>
        <button class="tab" data-tab="json" type="button">JSON</button>
      </div>
      <div class="content">
        <div id="summary"></div>
        <div id="images" hidden></div>
        <div id="json" hidden><pre id="jsonText">{}</pre></div>
      </div>
    </section>
  </main>

  <script>
    const form = document.getElementById('form');
    const statusEl = document.getElementById('status');
    const submit = document.getElementById('submit');
    const panes = ['summary', 'images', 'json'];
    if (!form.elements.use_table_structure_overlay) {
      const tableStructureCheck = document.createElement('label');
      tableStructureCheck.className = 'check';
      tableStructureCheck.innerHTML = '<input type="checkbox" name="use_table_structure_overlay" checked /> 検出した罫線・交点座標ヒント画像もLLMに渡す';
      form.insertBefore(tableStructureCheck, submit);
    }
    if (!form.elements.thin_table_structure_guides) {
      const thinTableStructureCheck = document.createElement('label');
      thinTableStructureCheck.className = 'check';
      thinTableStructureCheck.innerHTML = '<input type="checkbox" name="thin_table_structure_guides" /> 罫線・交点ヒントを密集時に間引く';
      form.insertBefore(thinTableStructureCheck, submit);
    }
    document.querySelectorAll('.tab').forEach(btn => {
      btn.addEventListener('click', () => {
        document.querySelectorAll('.tab').forEach(b => b.classList.remove('active'));
        btn.classList.add('active');
        panes.forEach(id => document.getElementById(id).hidden = id !== btn.dataset.tab);
      });
    });

    function esc(value) {
      return String(value ?? '').replace(/[&<>"']/g, ch => ({
        '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
      }[ch]));
    }
    function card(k, v) {
      return `<div class="card"><div class="k">${esc(k)}</div><div class="v">${esc(v || '-')}</div></div>`;
    }
    function artifact(name, value, isLink = true) {
      if (!value) return '';
      const body = isLink ? `<a href="${esc(value)}" target="_blank">${esc(value)}</a>` : `<code>${esc(value)}</code>`;
      return `<div class="artifact"><strong>${esc(name)}</strong>${body}</div>`;
    }
    function imageBox(card) {
      return `<div class="image-box"><div class="caption">${esc(card.title)}${card.note ? `<span class="note">${esc(card.note)}</span>` : ''}</div><a href="${card.url}" target="_blank"><img src="${card.url}" alt="${esc(card.title)}"></a></div>`;
    }
    function selectedGuideCard(files) {
      if (files.llm_input_3_table_structure_url || files.table_structure_url) {
        return {
          title: 'LLM入力: 座標ガイド',
          note: '1回目の座標抽出で使う画像。固定グリッドに、検出した罫線・交点座標のヒントを重ねています。',
          url: files.llm_input_3_table_structure_url || files.table_structure_url,
        };
      }
      if (files.llm_input_2_grid_url || files.grid_url) {
        return {
          title: 'LLM入力: 固定グリッド',
          note: '1回目の座標抽出で使う画像。元画像座標の目盛を付けています。',
          url: files.llm_input_2_grid_url || files.grid_url,
        };
      }
      if (files.llm_input_1_prepared_url || files.prepared_url) {
        return {
          title: 'LLM入力: 前処理済み画像',
          note: 'LLMへ渡すために正規化した参照画像です。',
          url: files.llm_input_1_prepared_url || files.prepared_url,
        };
      }
      return null;
    }
    function modeSection(mode) {
      const inputCards = (mode.input_images || [])
        .filter(img => img && img.url)
        .map(img => ({
          title: `${mode.label || mode.key}: 入力 - ${img.label || 'image'}`,
          note: 'このモードでLLMに渡した中間画像です。',
          url: img.url,
        }));
      const outputCards = [];
      if (mode.result_image_url) {
        outputCards.push({
          title: `${mode.label || mode.key}: 出力枠`,
          note: 'このモード単独のLLM回答を元画像に描画した結果です。',
          url: mode.result_image_url,
        });
      }
      const cards = [...inputCards, ...outputCards];
      const meta = [
        mode.result_json_url ? `<a href="${esc(mode.result_json_url)}" target="_blank">Result JSON</a>` : '',
        mode.prompt_url ? `<a href="${esc(mode.prompt_url)}" target="_blank">Prompt</a>` : '',
        mode.match_count !== undefined ? `<span class="small">matches=${esc(mode.match_count)}</span>` : '',
      ].filter(Boolean).join('');
      return `<section class="mode-section">
        <h3>${esc(mode.label || mode.key)}</h3>
        <div class="mode-meta">${meta || '<span class="small">No artifacts</span>'}</div>
        ${cards.length ? `<div class="image-grid">${cards.map(imageBox).join('')}</div>` : '<div class="empty">このモードの画像出力はありません。</div>'}
      </section>`;
    }
    function renderImages(files) {
      const primaryCards = [];
      if (files.boxed_url) {
        primaryCards.push({
          title: '1回目結果',
          note: '比較モードでは採用ロジックを使わないため、これは基準となる1回目の赤枠です。',
          url: files.boxed_url,
        });
      }
      const guide = selectedGuideCard(files);
      if (guide) primaryCards.push(guide);
      (files.batch_items || []).forEach((item, idx) => {
        if (item.boxed_image_url) {
          primaryCards.push({
            title: `Batch ${idx + 1}: ${item.label || item.executor || 'item'}`,
            note: `${item.executor || ''} / matches=${item.match_count ?? 0}`,
            url: item.boxed_image_url,
          });
        }
      });

      const debugCards = [];
      const addDebug = (title, note, url) => {
        if (url) debugCards.push({ title, note, url });
      };
      addDebug('アップロード元画像', 'ユーザーが入力した元ファイル、またはPDFから対象ページをレンダリングした画像です。', files.rendered_page_url || files.uploaded_url);
      addDebug('前処理済み画像', 'LLM入力用にサイズや色を整えた画像です。通常確認では不要です。', files.prepared_url);
      addDebug('固定グリッド画像', '元画像座標の固定目盛だけを重ねた画像です。', files.grid_url);
      addDebug('罫線・交点ヒント画像', '固定グリッドに表の罫線・交点座標ヒントを重ねた画像です。', files.table_structure_url);
      addDebug('1回目の仮枠', '1回目のLLM回答を元画像に描画した検証用画像です。', files.initial_draft_boxed_url || files.llm_input_4_draft_boxed_url);
      addDebug('後続mode用の仮枠', 'Pass 1.5がONの場合は、QA後の仮枠です。', files.llm_input_4_draft_boxed_url);
      addDebug('Pass 1.5 input - fixed grid', 'Pass 1.5 draft-box QAに渡した全体グリッド画像です。', files.draft_review_input_grid_url);
      addDebug('Pass 1.5 input - coordinate guide', 'Pass 1.5 draft-box QAに渡した全体ガイド画像です。', files.draft_review_input_guide_url);
      addDebug('Pass 1.5 reviewed draft boxes', 'Pass 1.5で修正された広め仮枠です。', files.draft_review_boxed_url);
      (files.draft_review_crop_images || []).forEach((crop, idx) => {
        addDebug(`Pass 1.5 crop ${idx + 1} - ${crop.label || ''}`, '各仮枠が対象文字を含むか確認するためにLLMへ渡したcropです。', crop.url);
      });

      const mainHtml = primaryCards.length
        ? `<p class="image-help">比較モードでは自動採用せず、下にモードごとの入力画像と出力枠を並べます。</p><div class="image-grid">${primaryCards.map(imageBox).join('')}</div>`
        : '<div class="empty">画像出力はありません。CSV/表形式データはSummaryとJSONを確認してください。</div>';
      const modeHtml = (files.refinement_modes || []).length
        ? `<h3>比較モード別結果</h3>${files.refinement_modes.map(modeSection).join('')}`
        : '';
      const debugHtml = debugCards.length
        ? `<details class="debug-images"><summary>検証用の中間画像を表示 (${debugCards.length})</summary><div class="image-grid">${debugCards.map(imageBox).join('')}</div></details>`
        : '';
      return mainHtml + modeHtml + debugHtml;
    }
    function render(result) {
      const route = result.route?.plan?.route || {};
      const downstream = route.downstream || {};
      const profiles = result.route?.input_profiles || [];
      const targets = result.route?.plan?.targets || [];
      const warnings = result.route?.plan?.warnings || [];
      const detection = result.detection || null;
      const files = result.files || {};
      const llmTrace = result.llm_trace || {};
      const tokenTotals = llmTrace.token_totals || {};
      const elapsedSec = llmTrace.elapsed_ms !== undefined && llmTrace.elapsed_ms !== null
        ? `${(Number(llmTrace.elapsed_ms) / 1000).toFixed(1)}s`
        : '';
      const tokenSummary = llmTrace.token_usage_available
        ? `${tokenTotals.total_tokens ?? 0} total`
        : 'unavailable';
      const modeArtifacts = (files.refinement_modes || []).map(mode => `
          ${artifact(`${mode.label || mode.key} Result JSON`, mode.result_json_url)}
          ${artifact(`${mode.label || mode.key} Prompt`, mode.prompt_url)}
        `).join('');
      document.getElementById('summary').innerHTML = `
        <div class="cards">
          ${card('Task', route.primary_task_type)}
          ${card('Layout', route.layout_type)}
          ${card('Coordinate', downstream.coordinate_source)}
          ${card('Detail', downstream.recommended_image_detail)}
          ${card('LLM calls', llmTrace.call_count ?? '')}
          ${card('Elapsed', elapsedSec)}
          ${card('Tokens', tokenSummary)}
        </div>
        <h3>Run Artifacts</h3>
        <div class="artifacts">
          ${artifact('Run folder', files.run_directory, false)}
          ${artifact('Request JSON', files.request_json_url)}
          ${artifact('Route JSON', files.route_json_url)}
          ${artifact('Batch Manifest JSON', files.batch_manifest_url)}
          ${artifact('Expanded Inputs JSON', files.expanded_inputs_url)}
          ${artifact('Annotation JSON', files.annotation_json_url)}
          ${artifact('Capture Excel', files.excel_url)}
          ${artifact('Audit Workpaper Excel', files.audit_workpaper_url)}
          ${artifact('Audit Story Plan JSON', files.audit_story_plan_url)}
          ${artifact('Audit Manifest JSON', files.audit_manifest_url)}
          ${artifact('Table Structure JSON', files.table_structure_json_url)}
          ${artifact('Vision Target Prompt', files.vision_target_prompt_url)}
          ${artifact('Draft Result JSON', files.vision_target_draft_result_url)}
          ${artifact('Draft Review Prompt', files.vision_target_draft_review_prompt_url)}
          ${artifact('Draft Review Result JSON', files.vision_target_draft_review_result_url)}
          ${artifact('Refinement Prompt', files.vision_target_refinement_prompt_url)}
          ${artifact((files.refinement_modes || []).length ? 'Comparison Summary JSON' : 'Refined Result JSON', files.vision_target_refined_result_url)}
          ${modeArtifacts}
          ${artifact('Vision Target Result', files.vision_target_result_url)}
          ${artifact('Result JSON', files.ui_result_json_url)}
          ${artifact('LLM Trace JSON', files.llm_trace_json_url)}
          ${artifact('Manifest JSON', files.manifest_json_url)}
        </div>
        <h3>Extraction Modes</h3>
        <div>${(downstream.extraction_modes || []).map(x => `<span class="pill">${esc(x)}</span>`).join('') || '<span class="small">none</span>'}</div>
        <h3>Targets</h3>
        <div class="targets">
          ${targets.map(t => `<div class="target">
            <strong>${esc(t.label || t.query || 'target')}</strong>
            <div class="small">role=${esc(t.role)} / granularity=${esc(t.granularity)}</div>
            <div>${esc(t.query || '')}</div>
            ${(t.row_key || t.column_key || t.sub_column_key) ? `<div class="small">row=${esc(t.row_key)} / column=${esc(t.column_key)} / sub=${esc(t.sub_column_key)}</div>` : ''}
          </div>`).join('') || '<div class="empty">No targets</div>'}
        </div>
        ${warnings.map(w => `<div class="warn">${esc(w)}</div>`).join('')}
        <h3>Source Profiles</h3>
        <div class="targets">
          ${profiles.map(p => `<div class="target">
            <strong>${esc(p.file_name)}</strong>
            <div class="small">file=${esc(p.file_type)} / layer=${esc(p.layer_type)} / table=${esc(p.table_likelihood)}</div>
            <div class="small">${esc((p.layout_signals || []).join(', '))}</div>
          </div>`).join('')}
        </div>
        ${detection ? `<h3>Detection</h3>
          <div class="target"><strong>${esc(detection.status)}</strong><div class="small">${esc(detection.message || '')}</div></div>` : ''}
      `;

      document.getElementById('images').innerHTML = renderImages(files);
      document.getElementById('jsonText').textContent = JSON.stringify(result, null, 2);
    }

    form.addEventListener('submit', async (event) => {
      event.preventDefault();
      submit.disabled = true;
      statusEl.textContent = 'Running...';
      document.getElementById('summary').innerHTML = '<div class="empty">Processing...</div>';
      document.getElementById('images').innerHTML = '';
      document.getElementById('jsonText').textContent = '{}';
      try {
        const fd = new FormData(form);
        const res = await fetch('/api/run', { method: 'POST', body: fd });
        const payload = await res.json();
        if (!res.ok) throw new Error(payload.error || res.statusText);
        render(payload);
        statusEl.textContent = 'Done';
      } catch (err) {
        statusEl.textContent = 'Error';
        document.getElementById('summary').innerHTML = `<div class="warn">${esc(err.message || err)}</div>`;
      } finally {
        submit.disabled = false;
      }
    });
  </script>
</body>
</html>"""


class UIHandler(BaseHTTPRequestHandler):
    server_version = "CaptureFrameUI/0.1"

    def _send_bytes(self, data: bytes, *, status: int = 200, content_type: str = "application/octet-stream") -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _send_json(self, payload: dict, *, status: int = 200) -> None:
        data = json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")
        self._send_bytes(data, status=status, content_type="application/json; charset=utf-8")

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/":
            self._send_bytes(INDEX_HTML.encode("utf-8"), content_type="text/html; charset=utf-8")
            return
        if parsed.path.startswith("/files/"):
            rel = unquote(parsed.path[len("/files/") :])
            target = (ROOT / rel).resolve()
            if not _is_relative_to(target, ROOT) or not target.exists() or not target.is_file():
                self.send_error(HTTPStatus.NOT_FOUND)
                return
            content_type = "application/octet-stream"
            if target.suffix.lower() in IMAGE_SUFFIXES:
                content_type = f"image/{'jpeg' if target.suffix.lower() in {'.jpg', '.jpeg'} else target.suffix.lower().lstrip('.')}"
            elif target.suffix.lower() == ".json":
                content_type = "application/json; charset=utf-8"
            elif target.suffix.lower() == ".pdf":
                content_type = "application/pdf"
            self._send_bytes(target.read_bytes(), content_type=content_type)
            return
        self.send_error(HTTPStatus.NOT_FOUND)

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path != "/api/run":
            self.send_error(HTTPStatus.NOT_FOUND)
            return
        try:
            length = int(self.headers.get("Content-Length", "0"))
            content_type = self.headers.get("Content-Type", "")
            body = self.rfile.read(length)
            fields, files = _parse_multipart(content_type, body)
            payload = self._run(fields, files)
            self._send_json(payload)
        except Exception as exc:
            self._send_json({"error": str(exc), "type": type(exc).__name__}, status=500)

    def _run(self, fields: dict[str, str], files: dict[str, list[tuple[str, bytes]]]) -> dict:
        uploaded_files = [item for file_list in files.values() for item in file_list]
        if not uploaded_files:
            raise ValueError("file is required")
        instruction = (fields.get("instruction") or "").strip()
        audit_workpaper = _parse_bool(fields.get("audit_workpaper"), False)
        result_summary = (fields.get("result_summary") or "").strip()
        evidence_detail = (fields.get("evidence_detail") or "").strip()
        reference_json_text = (fields.get("reference_json") or "").strip()
        if not audit_workpaper and not instruction:
            raise ValueError("instruction is required")
        if audit_workpaper and not (result_summary or instruction):
            raise ValueError("result_summary or instruction is required in audit workpaper mode")
        if audit_workpaper and not reference_json_text:
            raise ValueError("reference_json is required in audit workpaper mode")
        if audit_workpaper and not result_summary:
            result_summary = instruction
        instruction_map = _load_instruction_map(fields.get("instruction_map") or "")
        model = (fields.get("model") or "gpt-5.4").strip()
        detail = (fields.get("detail") or "high").strip()
        capture_max_workers = _parse_positive_int(fields.get("capture_max_workers"), 1)
        run_detection = _parse_bool(fields.get("run_detection"), True)
        use_candidate_guides = _parse_bool(fields.get("use_candidate_guides"), True)
        use_table_structure_overlay = _parse_bool(fields.get("use_table_structure_overlay"), True)
        thin_table_structure_guides = _parse_bool(fields.get("thin_table_structure_guides"), False)
        use_draft_box_review = _parse_bool(fields.get("use_draft_box_review"), False)
        refinement_modes: list[str] = []
        if _parse_bool(fields.get("refinement_mode_full_overlay"), False):
            refinement_modes.append("full_overlay")
        if _parse_bool(fields.get("refinement_mode_crop_zoom"), False):
            refinement_modes.append("crop_zoom")
        if not refinement_modes and _parse_bool(fields.get("use_refinement_comparison"), False):
            refinement_modes = list(DEFAULT_REFINEMENT_MODES)
        use_refinement_comparison = bool(refinement_modes)
        use_box_refinement = False

        first_original_name, first_file_bytes = uploaded_files[0]
        first_safe_name = _safe_filename(first_original_name)
        run_stem = Path(first_safe_name).stem[:40] if len(uploaded_files) == 1 else f"batch_{len(uploaded_files)}"
        run_id = f"{time.strftime('%Y%m%d_%H%M%S')}_{run_stem}_{uuid.uuid4().hex[:8]}"
        run_dir = RUN_ROOT / run_id
        input_dir = run_dir / "input"
        output_dir = run_dir / "output"
        input_dir.mkdir(parents=True, exist_ok=True)
        output_dir.mkdir(parents=True, exist_ok=True)
        run_dir.mkdir(parents=True, exist_ok=True)

        upload_paths: list[Path] = []
        input_records: list[dict[str, object]] = []
        used_names: set[str] = set()
        for upload_index, (original_name, file_bytes) in enumerate(uploaded_files, start=1):
            safe_name = _safe_filename(original_name, fallback=f"upload_{upload_index}")
            candidate = safe_name
            if candidate.lower() in used_names:
                stem = Path(safe_name).stem
                suffix = Path(safe_name).suffix
                candidate = f"{stem}_{upload_index:02d}{suffix}"
            used_names.add(candidate.lower())
            upload_path = input_dir / candidate
            upload_path.write_bytes(file_bytes)
            upload_paths.append(upload_path)
            input_records.append(
                {
                    "original_name": original_name,
                    "stored_path": _workspace_path(upload_path),
                    "size_bytes": len(file_bytes),
                }
            )
        upload_path = upload_paths[0]
        original_name = first_original_name
        file_bytes = first_file_bytes

        request_payload = {
            "run_id": run_id,
            "created_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
            "instruction": instruction,
            "audit_workpaper": audit_workpaper,
            "result_summary": result_summary,
            "evidence_detail": evidence_detail,
            "reference_json": reference_json_text,
            "instruction_map": instruction_map,
            "model": model,
            "image_detail": detail,
            "capture_max_workers": capture_max_workers,
            "run_detection": run_detection,
            "use_candidate_guides": use_candidate_guides,
            "use_table_structure_overlay": use_table_structure_overlay,
            "thin_table_structure_guides": thin_table_structure_guides,
            "use_draft_box_review": use_draft_box_review,
            "use_box_refinement": use_box_refinement,
            "use_refinement_comparison": use_refinement_comparison,
            "refinement_modes": refinement_modes,
            "input": {
                "original_name": first_original_name,
                "stored_path": _workspace_path(upload_path),
                "size_bytes": len(first_file_bytes),
            },
            "inputs": input_records,
        }
        request_path = run_dir / "request.json"
        _write_json(request_path, request_payload)
        llm_trace_path = run_dir / "llm_trace.json"
        llm_trace = LLMTraceCollector(run_id=run_id, started_at=request_payload["created_at"])
        llm_trace_token = set_current_llm_trace(llm_trace)
        run_started_perf = time.perf_counter()

        files_payload: dict[str, object] = {
            "run_directory": str(run_dir),
            "run_directory_relative": _workspace_path(run_dir),
            "uploaded_url": _file_url(upload_path),
            "uploaded_urls": [_file_url(path) for path in upload_paths],
            "request_json_url": _file_url(request_path),
            "llm_trace_json_url": _file_url(llm_trace_path),
        }

        try:
            llm = None
            route_instruction = instruction or result_summary
            route = route_task(
                instruction=route_instruction,
                sources=upload_paths,
                llm=llm,
                use_llm=False,
                model_name="",
            )
        except Exception as exc:
            llm_trace.finish_run(started_perf=run_started_perf)
            _write_json(llm_trace_path, llm_trace.to_json())
            reset_current_llm_trace(llm_trace_token)
            error_path = run_dir / "error.json"
            _write_json(
                error_path,
                {
                    "run_id": run_id,
                    "error": str(exc),
                    "type": type(exc).__name__,
                    "request": request_payload,
                    "files": files_payload,
                },
            )
            raise RuntimeError(f"{exc} (run_id={run_id}, run_dir={run_dir})") from exc

        route_path = run_dir / "task_route.json"
        _write_json(route_path, route.model_dump())
        files_payload["route_json_url"] = _file_url(route_path)

        detection_payload: dict[str, object] | None = None
        detection_image_path: Path | None = None

        if audit_workpaper:
            try:
                audit_manifest = run_audit_workpaper(
                    sources=upload_paths,
                    result_summary=result_summary,
                    evidence_detail=evidence_detail,
                    reference_json=reference_json_text,
                    output_dir=output_dir / "audit_workpaper",
                    model=model,
                    image_detail=detail,
                    dpi=int(route.plan.route.downstream.render_dpi or 240),
                    use_table_structure_overlay=use_table_structure_overlay,
                    thin_table_structure_guides=thin_table_structure_guides,
                    use_refinement_comparison=use_refinement_comparison,
                    refinement_modes=refinement_modes,
                    use_draft_box_review=use_draft_box_review,
                    capture_max_workers=capture_max_workers,
                    trace_llm=False,
                )
                files_payload["audit_manifest_url"] = _file_url(output_dir / "audit_workpaper" / "manifest.json")
                files_payload["audit_story_plan_url"] = _file_url(audit_manifest.get("story_plan_json"))
                files_payload["expanded_inputs_url"] = _file_url(audit_manifest.get("expanded_inputs_json"))
                files_payload["audit_workpaper_url"] = _file_url(audit_manifest.get("audit_workpaper"))
                files_payload["excel_url"] = _file_url(audit_manifest.get("audit_workpaper"))
                detection_payload = {
                    "status": "ok",
                    "executor": "audit_workpaper",
                    "message": (
                        f"Audit workpaper generated with {len(audit_manifest.get('items') or [])} capture item(s) "
                        f"and {len(audit_manifest.get('warnings') or [])} warning(s)."
                    ),
                    "result": audit_manifest,
                }
            except Exception as exc:
                llm_trace.finish_run(started_perf=run_started_perf)
                _write_json(llm_trace_path, llm_trace.to_json())
                reset_current_llm_trace(llm_trace_token)
                error_path = run_dir / "error.json"
                _write_json(
                    error_path,
                    {
                        "run_id": run_id,
                        "error": str(exc),
                        "type": type(exc).__name__,
                        "request": request_payload,
                        "route": route.model_dump(),
                        "files": files_payload,
                    },
                )
                raise RuntimeError(f"{exc} (run_id={run_id}, run_dir={run_dir})") from exc

        batch_required = (not audit_workpaper) and run_detection and (
            len(upload_paths) > 1 or upload_path.suffix.lower() == ".pdf" or bool(instruction_map)
        )
        if batch_required:
            try:
                if llm is None:
                    llm = build_llm(model=model)
                batch_manifest = _run_sources_probe_impl(
                    sources=upload_paths,
                    instruction=instruction,
                    output_dir=output_dir / "batch_capture",
                    locator_model=model,
                    image_detail=detail,
                    dpi=int(route.plan.route.downstream.render_dpi or 240),
                    use_table_structure_overlay=use_table_structure_overlay,
                    thin_table_structure_guides=thin_table_structure_guides,
                    use_box_refinement=use_box_refinement,
                    use_refinement_comparison=use_refinement_comparison,
                    refinement_modes=refinement_modes,
                    use_draft_box_review=use_draft_box_review,
                    instruction_map=instruction_map,
                )
                batch_manifest_path = output_dir / "batch_capture" / "manifest.json"
                files_payload["batch_manifest_url"] = _file_url(batch_manifest_path)
                files_payload["expanded_inputs_url"] = _file_url(batch_manifest.get("expanded_inputs_json"))
                files_payload["excel_url"] = _file_url(batch_manifest.get("excel_capture"))
                batch_items = []
                for item in batch_manifest.get("items") or []:
                    if not isinstance(item, dict):
                        continue
                    meta = item.get("executor_meta") if isinstance(item.get("executor_meta"), dict) else {}
                    batch_items.append(
                        {
                            "label": item.get("label") or item.get("source_name") or "",
                            "executor": item.get("executor") or "",
                            "status": item.get("status") or "",
                            "match_count": item.get("match_count", 0),
                            "base_image_url": _file_url(item.get("base_image")),
                            "boxed_image_url": _file_url(item.get("boxed_image")),
                            "manifest_url": _file_url(item.get("manifest_json")),
                            "annotation_url": _file_url(item.get("annotation_json")),
                            "result_json_url": _file_url(meta.get("result_path")),
                        }
                    )
                files_payload["batch_items"] = batch_items

                first_vision = next(
                    (
                        item
                        for item in batch_manifest.get("items") or []
                        if isinstance(item, dict) and item.get("executor") == "vision_target_locator"
                    ),
                    None,
                )
                if isinstance(first_vision, dict):
                    executor_meta = first_vision.get("executor_meta")
                    if isinstance(executor_meta, dict):
                        files_payload["rendered_page_url"] = _file_url(executor_meta.get("base_image"))
                        files_payload["prepared_url"] = _file_url(executor_meta.get("prepared_image"))
                        files_payload["grid_url"] = _file_url(executor_meta.get("grid_image"))
                        files_payload["table_structure_url"] = _file_url(executor_meta.get("table_structure_image"))
                        files_payload["boxed_url"] = _file_url(executor_meta.get("boxed_image"))
                        files_payload["vision_target_manifest_url"] = _file_url(executor_meta.get("manifest_path"))
                        files_payload["vision_target_result_url"] = _file_url(executor_meta.get("result_path"))
                detection_payload = {
                    "status": "ok",
                    "executor": "batch_capture",
                    "message": (
                        f"Processed {batch_manifest.get('vision_item_count', 0)} vision item(s), "
                        f"{batch_manifest.get('csv_item_count', 0)} CSV item(s), "
                        f"{batch_manifest.get('unsupported_item_count', 0)} unsupported item(s)."
                    ),
                    "result": batch_manifest,
                }
            except Exception as exc:
                llm_trace.finish_run(started_perf=run_started_perf)
                _write_json(llm_trace_path, llm_trace.to_json())
                reset_current_llm_trace(llm_trace_token)
                error_path = run_dir / "error.json"
                _write_json(
                    error_path,
                    {
                        "run_id": run_id,
                        "error": str(exc),
                        "type": type(exc).__name__,
                        "request": request_payload,
                        "route": route.model_dump(),
                        "files": files_payload,
                    },
                )
                raise RuntimeError(f"{exc} (run_id={run_id}, run_dir={run_dir})") from exc

        if (not audit_workpaper) and run_detection and not batch_required:
            suffix = upload_path.suffix.lower()
            coordinate_source = route.plan.route.downstream.coordinate_source
            try:
                if coordinate_source == "csv_sheet_geometry":
                    if suffix in {".csv", ".tsv"}:
                        if llm is None:
                            llm = build_llm(model=model)
                        excel_path = create_csv_capture_workbook(
                            llm=llm,
                            csv_path=upload_path,
                            instruction=instruction,
                            output_dir=output_dir / "csv_capture",
                        )
                        files_payload["excel_url"] = _file_url(excel_path)
                        detection_payload = {
                            "status": "ok",
                            "executor": "csv_sheet_geometry",
                            "message": "CSV capture workbook was generated from structured sheet geometry.",
                            "result": {"excel_path": str(excel_path)},
                        }
                    else:
                        detection_payload = {
                            "status": "skipped",
                            "executor": "csv_sheet_geometry",
                            "message": "CSV sheet geometry executor currently supports CSV/TSV inputs.",
                        }
                elif suffix == ".pdf" or suffix in IMAGE_SUFFIXES:
                    if llm is None:
                        llm = build_llm(model=model)
                    annotation, executor_meta = annotate_source_with_vision_targets(
                        llm=llm,
                        source=upload_path,
                        instruction=instruction,
                        route=route,
                        output_dir=output_dir / "vision_target_locator",
                        image_detail=detail,
                        dpi=int(route.plan.route.downstream.render_dpi or 240),
                        use_table_structure_overlay=use_table_structure_overlay,
                        thin_table_structure_guides=thin_table_structure_guides,
                        use_box_refinement=use_box_refinement,
                        use_refinement_comparison=use_refinement_comparison,
                        refinement_modes=refinement_modes,
                        use_draft_box_review=use_draft_box_review,
                    )
                    annotation_payload = annotation.model_dump(mode="json")
                    annotation_path = run_dir / "annotation_result.json"
                    _write_json(annotation_path, annotation_payload)
                    files_payload["rendered_page_url"] = _file_url(executor_meta.get("base_image"))
                    files_payload["prepared_url"] = _file_url(executor_meta.get("prepared_image"))
                    files_payload["grid_url"] = _file_url(executor_meta.get("grid_image"))
                    files_payload["table_structure_url"] = _file_url(executor_meta.get("table_structure_image"))
                    files_payload["llm_input_1_prepared_url"] = _file_url(executor_meta.get("prepared_image"))
                    files_payload["llm_input_2_grid_url"] = _file_url(executor_meta.get("grid_image"))
                    files_payload["llm_input_3_table_structure_url"] = _file_url(executor_meta.get("table_structure_image"))
                    files_payload["initial_draft_boxed_url"] = _file_url(executor_meta.get("initial_draft_boxed_image"))
                    files_payload["llm_input_4_draft_boxed_url"] = _file_url(executor_meta.get("draft_boxed_image"))
                    files_payload["llm_input_5_full_overlay_draft_url"] = _file_url(executor_meta.get("full_overlay_draft_boxed_image"))
                    files_payload["llm_input_6_crop_zoom_draft_url"] = _file_url(executor_meta.get("crop_zoom_draft_boxed_image"))
                    files_payload["draft_review_input_grid_url"] = _file_url(
                        executor_meta.get("draft_review_input_grid_image")
                    )
                    files_payload["draft_review_input_guide_url"] = _file_url(
                        executor_meta.get("draft_review_input_guide_image")
                    )
                    files_payload["draft_review_boxed_url"] = _file_url(executor_meta.get("draft_review_boxed_image"))
                    files_payload["vision_target_draft_review_prompt_url"] = _file_url(
                        executor_meta.get("draft_review_prompt_path")
                    )
                    files_payload["vision_target_draft_review_result_url"] = _file_url(
                        executor_meta.get("draft_review_result_path")
                    )
                    draft_review_crops = []
                    for crop_item in executor_meta.get("draft_review_crop_images") or []:
                        if not isinstance(crop_item, dict):
                            continue
                        url = _file_url(crop_item.get("path"))
                        if not url:
                            continue
                        draft_review_crops.append(
                            {
                                "label": crop_item.get("label") or "draft review crop",
                                "url": url,
                            }
                        )
                    files_payload["draft_review_crop_images"] = draft_review_crops
                    files_payload["table_structure_json_url"] = _file_url(executor_meta.get("table_structure_json"))
                    files_payload["boxed_url"] = _file_url(annotation.image_path)
                    variants = executor_meta.get("refinement_variants") or {}
                    if isinstance(variants, dict):
                        full_overlay = variants.get("full_overlay") or {}
                        crop_zoom = variants.get("crop_zoom") or {}
                        if isinstance(full_overlay, dict):
                            files_payload["boxed_full_overlay_url"] = _file_url(full_overlay.get("boxed_image"))
                            files_payload["vision_target_refined_full_overlay_result_url"] = _file_url(full_overlay.get("result_path"))
                            files_payload["vision_target_refinement_full_overlay_prompt_url"] = _file_url(full_overlay.get("prompt_path"))
                        if isinstance(crop_zoom, dict):
                            files_payload["boxed_crop_zoom_url"] = _file_url(crop_zoom.get("boxed_image"))
                            files_payload["vision_target_refined_crop_zoom_result_url"] = _file_url(crop_zoom.get("result_path"))
                            files_payload["vision_target_refinement_crop_zoom_prompt_url"] = _file_url(crop_zoom.get("prompt_path"))
                        mode_payloads = []
                        for mode_key in variants.get("requested_modes", []):
                            mode_data = variants.get(mode_key) or {}
                            if not isinstance(mode_data, dict):
                                continue
                            image_paths = mode_data.get("input_images") or []
                            if not image_paths and mode_data.get("input_image"):
                                image_paths = [mode_data.get("input_image")]
                            labels = mode_data.get("input_image_labels") or []
                            input_images = []
                            for idx, image_path in enumerate(image_paths):
                                url = _file_url(image_path)
                                if not url:
                                    continue
                                input_images.append(
                                    {
                                        "label": labels[idx] if idx < len(labels) else f"input {idx + 1}",
                                        "url": url,
                                    }
                                )
                            mode_payloads.append(
                                {
                                    "key": mode_key,
                                    "label": mode_data.get("label") or REFINEMENT_MODE_LABELS.get(mode_key, mode_key),
                                    "input_images": input_images,
                                    "result_image_url": _file_url(mode_data.get("boxed_image")),
                                    "result_json_url": _file_url(mode_data.get("result_path")),
                                    "prompt_url": _file_url(mode_data.get("prompt_path")),
                                    "match_count": mode_data.get("match_count", 0),
                                }
                            )
                        files_payload["refinement_modes"] = mode_payloads
                    files_payload["annotation_json_url"] = _file_url(annotation_path)
                    files_payload["vision_target_prompt_url"] = _file_url(executor_meta.get("prompt_path"))
                    files_payload["vision_target_targets_url"] = _file_url(executor_meta.get("targets_path"))
                    files_payload["vision_target_draft_result_url"] = _file_url(executor_meta.get("draft_result_path"))
                    files_payload["vision_target_refinement_prompt_url"] = _file_url(executor_meta.get("refinement_prompt_path"))
                    files_payload["vision_target_refined_result_url"] = _file_url(executor_meta.get("refinement_result_path"))
                    files_payload["vision_target_refinement_summary_url"] = _file_url(
                        executor_meta.get("refinement_result_path")
                    )
                    files_payload["vision_target_result_url"] = _file_url(executor_meta.get("result_path"))
                    files_payload["vision_target_manifest_url"] = _file_url(executor_meta.get("manifest_path"))
                    capture_entries: list[dict[str, object]] = []
                    base_image = executor_meta.get("base_image")
                    if use_refinement_comparison and isinstance(variants, dict):
                        if executor_meta.get("draft_review_applied"):
                            capture_entries.append(
                                _capture_entry_from_annotation(
                                    sheet_name="Pass 1.5 Draft",
                                    description=f"Pass 1.5 draft boxes: {instruction}",
                                    annotation_result=annotation,
                                    image_path=base_image,
                                )
                            )
                        for mode_key in variants.get("requested_modes", []):
                            mode_data = variants.get(mode_key) or {}
                            if not isinstance(mode_data, dict):
                                continue
                            mode_annotation = _annotation_result_from_vision_json(
                                result_path=mode_data.get("result_path") or "",
                                base_image=base_image or "",
                                boxed_image=mode_data.get("boxed_image") or None,
                            )
                            if mode_annotation is None:
                                continue
                            mode_label = str(mode_data.get("label") or REFINEMENT_MODE_LABELS.get(mode_key, mode_key))
                            capture_entries.append(
                                _capture_entry_from_annotation(
                                    sheet_name=mode_label,
                                    description=f"{mode_label}: {instruction}",
                                    annotation_result=mode_annotation,
                                    image_path=base_image,
                                )
                            )
                    if not capture_entries:
                        capture_entries.append(
                            _capture_entry_from_annotation(
                                sheet_name="Vision Result",
                                description=instruction,
                                annotation_result=annotation,
                                image_path=base_image,
                            )
                        )
                    if capture_entries:
                        excel_capture_path = (
                            output_dir
                            / "excel_capture"
                            / f"{upload_path.stem}__evidence_capture.xlsx"
                        )
                        create_capture_workbook_from_annotation_results(
                            output_excel_path=excel_capture_path,
                            captures=capture_entries,
                            sheet_name_prefix="Evidence",
                            use_shape_overlay=True,
                            use_textbox_annotation=True,
                        )
                        files_payload["excel_url"] = _file_url(excel_capture_path)
                        executor_meta["excel_capture_path"] = str(excel_capture_path)
                        executor_meta["excel_capture_sheet_count"] = len(capture_entries)
                    detection_payload = {
                        "status": "ok",
                        "executor": "vision_target_locator",
                        "message": f"{len(annotation.annotations)} annotation(s) from TaskRouter targets + Vision grid locator",
                        "result": annotation_payload,
                        "executor_meta": executor_meta,
                    }
                else:
                    detection_payload = {
                        "status": "skipped",
                        "executor": coordinate_source,
                        "message": "No compatible executor was available for this input and route.",
                    }
            except Exception as exc:
                llm_trace.finish_run(started_perf=run_started_perf)
                _write_json(llm_trace_path, llm_trace.to_json())
                reset_current_llm_trace(llm_trace_token)
                error_path = run_dir / "error.json"
                _write_json(
                    error_path,
                    {
                        "run_id": run_id,
                        "error": str(exc),
                        "type": type(exc).__name__,
                        "request": request_payload,
                        "route": route.model_dump(),
                        "files": files_payload,
                    },
                )
                raise RuntimeError(f"{exc} (run_id={run_id}, run_dir={run_dir})") from exc

        result_path = run_dir / "ui_result.json"
        manifest_path = run_dir / "manifest.json"
        files_payload["ui_result_json_url"] = _file_url(result_path)
        files_payload["manifest_json_url"] = _file_url(manifest_path)
        llm_trace.finish_run(started_perf=run_started_perf)
        llm_trace_payload = llm_trace.to_json()
        _write_json(llm_trace_path, llm_trace_payload)
        payload = {
            "run_id": run_id,
            "run_directory": str(run_dir),
            "instruction": instruction,
            "audit_workpaper": audit_workpaper,
            "result_summary": result_summary,
            "evidence_detail": evidence_detail,
            "instruction_map": instruction_map,
            "model": model,
            "image_detail": detail,
            "llm_trace": llm_trace_payload["summary"],
            "route": route.model_dump(),
            "detection": detection_payload,
            "files": files_payload,
        }
        _write_json(result_path, payload)
        _write_json(
            manifest_path,
            {
                "run_id": run_id,
                "run_directory": str(run_dir),
                "run_directory_relative": _workspace_path(run_dir),
                "created_at": request_payload["created_at"],
                "instruction": instruction,
                "audit_workpaper": audit_workpaper,
                "result_summary": result_summary,
                "evidence_detail": evidence_detail,
                "instruction_map": instruction_map,
                "model": model,
                "llm_trace": llm_trace_payload["summary"],
                "files": _collect_run_files(run_dir),
            },
        )
        try:
            return _jsonable(payload)
        finally:
            reset_current_llm_trace(llm_trace_token)

    def log_message(self, format: str, *args) -> None:
        print(f"[ui] {self.address_string()} - {format % args}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Start the Capture Frame validation UI.")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8018)
    args = parser.parse_args()
    RUN_ROOT.mkdir(parents=True, exist_ok=True)
    server = ThreadingHTTPServer((args.host, args.port), UIHandler)
    print(f"Capture Frame UI: http://{args.host}:{args.port}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
