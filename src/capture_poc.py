# %%
from pathlib import Path, PurePosixPath
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter, column_index_from_string
import base64
import csv
from dataclasses import dataclass
import io
import re
from typing import Any, Iterable, Optional
from src.llm_trace import invoke_structured_with_trace
from src.utils import build_llm
import openpyxl
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter, ImageFont, ImageOps
from pydantic import BaseModel, ConfigDict, Field
import dotenv
import json
import math
from concurrent.futures import ThreadPoolExecutor, as_completed
import zipfile
import shutil
import os
import unicodedata
from xml.etree import ElementTree as ET

dotenv.load_dotenv()


def _safe_extract_zip(zip_path: Path, output_dir: Path) -> None:
    """Extract an XLSX zip while ensuring parent directories exist."""
    output_dir = Path(output_dir)
    with zipfile.ZipFile(zip_path, "r") as zf:
        for member in zf.infolist():
            member_name = member.filename.replace("\\", "/")
            member_path = PurePosixPath(member_name)
            if member_path.is_absolute() or ".." in member_path.parts:
                raise ValueError(f"Unsafe zip member path: {member.filename}")
            target = output_dir / Path(*member_path.parts)
            if member.is_dir():
                target.mkdir(parents=True, exist_ok=True)
                continue
            target.parent.mkdir(parents=True, exist_ok=True)
            with zf.open(member, "r") as src, target.open("wb") as dst:
                shutil.copyfileobj(src, dst)

# %%
def render_pdf_to_png_pages(
    pdf_path: Path,
    *,
    output_dir: Path,
    dpi: int = 150,
) -> list[Path]:
    """
    PDFをページごとにPNGへレンダリングして保存し、出力PNGパスのリストを返す。

    NOTE:
    - openpyxl はPDFを直接貼れないため、画像化して貼り付ける。
    - 依存: PyMuPDF（pymupdf）
    """
    import fitz  # PyMuPDF

    pdf_path = Path(pdf_path)
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    doc = fitz.open(stream=pdf_path.read_bytes(), filetype="pdf")
    out_paths: list[Path] = []
    try:
        for i in range(doc.page_count):
            page = doc.load_page(i)
            pix = page.get_pixmap(dpi=int(dpi))
            out_path = output_dir / f"{pdf_path.stem}__p{i+1:03}.png"
            pix.save(str(out_path))
            out_paths.append(out_path)
    finally:
        doc.close()

    return out_paths


# %%
# --- Excelシェイプオーバーレイ機能 ---
# 名前空間定義
_EXCEL_DRAWING_NAMESPACES = {
    '': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
}

# 名前空間を登録
for _prefix, _uri in _EXCEL_DRAWING_NAMESPACES.items():
    ET.register_namespace(_prefix, _uri)


def _safe_drawing_object_name(name: Any, *, fallback: str) -> str:
    """Return an ASCII-only Excel DrawingML object name."""
    raw_name = str(name or "").strip()
    ascii_name = (
        unicodedata.normalize("NFKD", raw_name)
        .encode("ascii", "ignore")
        .decode("ascii")
    )
    ascii_name = re.sub(r"[^A-Za-z0-9 _.-]+", " ", ascii_name)
    ascii_name = re.sub(r"\s+", " ", ascii_name).strip(" ._-")
    if not ascii_name:
        ascii_name = fallback
    return ascii_name[:120]


def _add_rectangle_shape_to_drawing_xml(
    xml_content: str,
    shape_id: int,
    name: str,
    from_col: int,
    from_col_off: int,
    from_row: int,
    from_row_off: int,
    to_col: int,
    to_col_off: int,
    to_row: int,
    to_row_off: int,
    line_width_emu: int = 38100,
    line_color: str = 'FF0000',
) -> str:
    """
    drawing1.xmlにrectangleシェイプを追加する。

    Args:
        xml_content: 元のdrawing XMLコンテンツ
        shape_id: シェイプID（ユニーク）
        name: シェイプ名
        from_col, from_col_off, from_row, from_row_off: 開始位置（列、列オフセットEMU、行、行オフセットEMU）
        to_col, to_col_off, to_row, to_row_off: 終了位置
        line_width_emu: 線の太さ（EMU単位、9525 = 約0.75pt, 38100 = 約3pt）
        line_color: 線の色（RGB hex、例: 'FF0000'=赤）

    Returns:
        更新されたXMLコンテンツ
    """
    root = ET.fromstring(xml_content)
    wsdr_ns = _EXCEL_DRAWING_NAMESPACES['']
    a_ns = _EXCEL_DRAWING_NAMESPACES['a']

    # twoCellAnchorを作成
    twoCellAnchor = ET.SubElement(root, '{%s}twoCellAnchor' % wsdr_ns)
    twoCellAnchor.set('editAs', 'oneCell')

    # from
    from_elem = ET.SubElement(twoCellAnchor, '{%s}from' % wsdr_ns)
    ET.SubElement(from_elem, '{%s}col' % wsdr_ns).text = str(from_col)
    ET.SubElement(from_elem, '{%s}colOff' % wsdr_ns).text = str(from_col_off)
    ET.SubElement(from_elem, '{%s}row' % wsdr_ns).text = str(from_row)
    ET.SubElement(from_elem, '{%s}rowOff' % wsdr_ns).text = str(from_row_off)

    # to
    to_elem = ET.SubElement(twoCellAnchor, '{%s}to' % wsdr_ns)
    ET.SubElement(to_elem, '{%s}col' % wsdr_ns).text = str(to_col)
    ET.SubElement(to_elem, '{%s}colOff' % wsdr_ns).text = str(to_col_off)
    ET.SubElement(to_elem, '{%s}row' % wsdr_ns).text = str(to_row)
    ET.SubElement(to_elem, '{%s}rowOff' % wsdr_ns).text = str(to_row_off)

    # sp (shape)
    sp = ET.SubElement(twoCellAnchor, '{%s}sp' % wsdr_ns)

    # nvSpPr
    nvSpPr = ET.SubElement(sp, '{%s}nvSpPr' % wsdr_ns)
    cNvPr = ET.SubElement(nvSpPr, '{%s}cNvPr' % wsdr_ns)
    cNvPr.set('id', str(shape_id))
    cNvPr.set('name', _safe_drawing_object_name(name, fallback=f"Rectangle {shape_id}"))
    ET.SubElement(nvSpPr, '{%s}cNvSpPr' % wsdr_ns)

    # spPr
    spPr = ET.SubElement(sp, '{%s}spPr' % wsdr_ns)

    # prstGeom (rect)
    prstGeom = ET.SubElement(spPr, '{%s}prstGeom' % a_ns)
    prstGeom.set('prst', 'rect')
    ET.SubElement(prstGeom, '{%s}avLst' % a_ns)

    # noFill
    ET.SubElement(spPr, '{%s}noFill' % a_ns)

    # ln (line)
    ln = ET.SubElement(spPr, '{%s}ln' % a_ns)
    ln.set('w', str(line_width_emu))
    solidFill = ET.SubElement(ln, '{%s}solidFill' % a_ns)
    srgbClr = ET.SubElement(solidFill, '{%s}srgbClr' % a_ns)
    srgbClr.set('val', line_color)

    # clientData
    ET.SubElement(twoCellAnchor, '{%s}clientData' % wsdr_ns)

    return ET.tostring(root, encoding='unicode')


def _add_textbox_shape_to_drawing_xml(
    xml_content: str,
    shape_id: int,
    name: str,
    from_col: int,
    from_col_off: int,
    from_row: int,
    from_row_off: int,
    to_col: int,
    to_col_off: int,
    to_row: int,
    to_row_off: int,
    text: str,
    font_size_pt: int = 10,
    font_color: str = 'FF0000',
    fill_color: Optional[str] = 'FFFFCC',
    line_color: Optional[str] = '000000',
    line_width_emu: int = 9525,
) -> str:
    """
    drawing1.xmlにテキストボックスシェイプを追加する。

    Args:
        xml_content: 元のdrawing XMLコンテンツ
        shape_id: シェイプID（ユニーク）
        name: シェイプ名
        from_col, from_col_off, from_row, from_row_off: 開始位置
        to_col, to_col_off, to_row, to_row_off: 終了位置
        text: テキストボックス内のテキスト
        font_size_pt: フォントサイズ（ポイント）
        font_color: フォント色（RGB hex、例: 'FF0000'=赤）
        fill_color: 背景色（RGB hex、Noneで透明）
        line_color: 枠線色（RGB hex、Noneで枠線なし）
        line_width_emu: 枠線の太さ（EMU単位）

    Returns:
        更新されたXMLコンテンツ
    """
    root = ET.fromstring(xml_content)
    wsdr_ns = _EXCEL_DRAWING_NAMESPACES['']
    a_ns = _EXCEL_DRAWING_NAMESPACES['a']

    # twoCellAnchorを作成
    twoCellAnchor = ET.SubElement(root, '{%s}twoCellAnchor' % wsdr_ns)
    twoCellAnchor.set('editAs', 'oneCell')

    # from
    from_elem = ET.SubElement(twoCellAnchor, '{%s}from' % wsdr_ns)
    ET.SubElement(from_elem, '{%s}col' % wsdr_ns).text = str(from_col)
    ET.SubElement(from_elem, '{%s}colOff' % wsdr_ns).text = str(from_col_off)
    ET.SubElement(from_elem, '{%s}row' % wsdr_ns).text = str(from_row)
    ET.SubElement(from_elem, '{%s}rowOff' % wsdr_ns).text = str(from_row_off)

    # to
    to_elem = ET.SubElement(twoCellAnchor, '{%s}to' % wsdr_ns)
    ET.SubElement(to_elem, '{%s}col' % wsdr_ns).text = str(to_col)
    ET.SubElement(to_elem, '{%s}colOff' % wsdr_ns).text = str(to_col_off)
    ET.SubElement(to_elem, '{%s}row' % wsdr_ns).text = str(to_row)
    ET.SubElement(to_elem, '{%s}rowOff' % wsdr_ns).text = str(to_row_off)

    # sp (shape)
    sp = ET.SubElement(twoCellAnchor, '{%s}sp' % wsdr_ns)
    sp.set('macro', '')
    sp.set('textlink', '')

    # nvSpPr
    nvSpPr = ET.SubElement(sp, '{%s}nvSpPr' % wsdr_ns)
    cNvPr = ET.SubElement(nvSpPr, '{%s}cNvPr' % wsdr_ns)
    cNvPr.set('id', str(shape_id))
    cNvPr.set('name', _safe_drawing_object_name(name, fallback=f"Textbox {shape_id}"))
    cNvSpPr = ET.SubElement(nvSpPr, '{%s}cNvSpPr' % wsdr_ns)
    cNvSpPr.set('txBox', '1')

    # spPr
    spPr = ET.SubElement(sp, '{%s}spPr' % wsdr_ns)

    # prstGeom (rect)
    prstGeom = ET.SubElement(spPr, '{%s}prstGeom' % a_ns)
    prstGeom.set('prst', 'rect')
    ET.SubElement(prstGeom, '{%s}avLst' % a_ns)

    # 背景色
    if fill_color:
        solidFill = ET.SubElement(spPr, '{%s}solidFill' % a_ns)
        srgbClr = ET.SubElement(solidFill, '{%s}srgbClr' % a_ns)
        srgbClr.set('val', fill_color)
    else:
        ET.SubElement(spPr, '{%s}noFill' % a_ns)

    # 枠線
    ln = ET.SubElement(spPr, '{%s}ln' % a_ns)
    ln.set('w', str(line_width_emu))
    if line_color:
        solidFillLn = ET.SubElement(ln, '{%s}solidFill' % a_ns)
        srgbClrLn = ET.SubElement(solidFillLn, '{%s}srgbClr' % a_ns)
        srgbClrLn.set('val', line_color)
    else:
        ET.SubElement(ln, '{%s}noFill' % a_ns)

    # txBody (テキスト本体)
    txBody = ET.SubElement(sp, '{%s}txBody' % wsdr_ns)

    # bodyPr
    bodyPr = ET.SubElement(txBody, '{%s}bodyPr' % a_ns)
    bodyPr.set('vertOverflow', 'clip')
    bodyPr.set('horzOverflow', 'clip')
    bodyPr.set('wrap', 'square')
    bodyPr.set('lIns', '91440')  # 左余白 (EMU)
    bodyPr.set('tIns', '45720')  # 上余白 (EMU)
    bodyPr.set('rIns', '91440')  # 右余白 (EMU)
    bodyPr.set('bIns', '45720')  # 下余白 (EMU)
    bodyPr.set('anchor', 't')  # 上揃え

    # lstStyle
    ET.SubElement(txBody, '{%s}lstStyle' % a_ns)

    # テキストを改行で分割して各行をパラグラフとして追加
    lines = text.split('\n')
    for line in lines:
        p = ET.SubElement(txBody, '{%s}p' % a_ns)
        pPr = ET.SubElement(p, '{%s}pPr' % a_ns)
        pPr.set('algn', 'l')  # 左揃え

        r = ET.SubElement(p, '{%s}r' % a_ns)
        rPr = ET.SubElement(r, '{%s}rPr' % a_ns)
        rPr.set('lang', 'ja-JP')
        rPr.set('sz', str(font_size_pt * 100))  # フォントサイズ（100分の1ポイント）
        rPr.set('b', '1')  # 太字

        # フォント色
        solidFillText = ET.SubElement(rPr, '{%s}solidFill' % a_ns)
        srgbClrText = ET.SubElement(solidFillText, '{%s}srgbClr' % a_ns)
        srgbClrText.set('val', font_color)

        # フォント指定
        latin = ET.SubElement(rPr, '{%s}latin' % a_ns)
        latin.set('typeface', 'Meiryo UI')
        ea = ET.SubElement(rPr, '{%s}ea' % a_ns)
        ea.set('typeface', 'Meiryo UI')

        t = ET.SubElement(r, '{%s}t' % a_ns)
        t.text = line

    # clientData
    ET.SubElement(twoCellAnchor, '{%s}clientData' % wsdr_ns)

    return ET.tostring(root, encoding='unicode')


def _add_shapes_to_excel(
    excel_path: Path,
    shapes: list[dict],
    output_path: Optional[Path] = None,
    textboxes: Optional[list[dict]] = None,
) -> Path:
    """
    Excelファイルにシェイプを追加する（XMLを直接操作）。

    Args:
        excel_path: 入力Excelファイルパス
        shapes: シェイプ情報のリスト。各シェイプは以下のキーを持つdict:
            - from_col, from_col_off, from_row, from_row_off: 開始位置
            - to_col, to_col_off, to_row, to_row_off: 終了位置
            - line_width_emu: 線の太さ（EMU、オプション、デフォルト38100）
            - line_color: 線の色（RGB hex、オプション、デフォルト'FF0000'）
        output_path: 出力パス（Noneの場合は入力ファイルを上書き）
        textboxes: テキストボックス情報のリスト。各テキストボックスは以下のキーを持つdict:
            - from_col, from_col_off, from_row, from_row_off: 開始位置
            - to_col, to_col_off, to_row, to_row_off: 終了位置
            - text: テキスト内容
            - font_size_pt: フォントサイズ（オプション、デフォルト10）
            - font_color: フォント色（オプション、デフォルト'FF0000'）
            - fill_color: 背景色（オプション、デフォルト'FFFFCC'）
            - line_color: 枠線色（オプション、デフォルト'000000'）

    Returns:
        出力Excelファイルパス
    """
    excel_path = Path(excel_path)
    output_path = Path(output_path) if output_path else excel_path
    textboxes = textboxes or []

    if not shapes and not textboxes:
        if output_path != excel_path:
            shutil.copy(excel_path, output_path)
        return output_path

    # 一時ディレクトリに展開
    temp_dir = excel_path.parent / ".tmp_shape"
    if temp_dir.exists():
        shutil.rmtree(temp_dir)

    _safe_extract_zip(excel_path, temp_dir)

    # drawing1.xmlを編集
    drawing_path = temp_dir / 'xl' / 'drawings' / 'drawing1.xml'
    if drawing_path.exists():
        with open(drawing_path, 'r', encoding='utf-8') as f:
            xml_content = f.read()

        # 各シェイプを追加
        for i, shape in enumerate(shapes):
            xml_content = _add_rectangle_shape_to_drawing_xml(
                xml_content,
                shape_id=1000 + i,  # 他のオブジェクトとかぶらないID
                name=f'Annotation Rectangle {i+1}',
                from_col=shape['from_col'],
                from_col_off=shape.get('from_col_off', 0),
                from_row=shape['from_row'],
                from_row_off=shape.get('from_row_off', 0),
                to_col=shape['to_col'],
                to_col_off=shape.get('to_col_off', 0),
                to_row=shape['to_row'],
                to_row_off=shape.get('to_row_off', 0),
                line_width_emu=shape.get('line_width_emu', 38100),
                line_color=shape.get('line_color', 'FF0000'),
            )

        # 各テキストボックスを追加
        for j, textbox in enumerate(textboxes):
            xml_content = _add_textbox_shape_to_drawing_xml(
                xml_content,
                shape_id=2000 + j,  # シェイプとかぶらないID
                name=f'Annotation Textbox {j+1}',
                from_col=textbox['from_col'],
                from_col_off=textbox.get('from_col_off', 0),
                from_row=textbox['from_row'],
                from_row_off=textbox.get('from_row_off', 0),
                to_col=textbox['to_col'],
                to_col_off=textbox.get('to_col_off', 0),
                to_row=textbox['to_row'],
                to_row_off=textbox.get('to_row_off', 0),
                text=textbox['text'],
                font_size_pt=textbox.get('font_size_pt', 10),
                font_color=textbox.get('font_color', 'FF0000'),
                fill_color=textbox.get('fill_color', 'FFFFCC'),
                line_color=textbox.get('line_color', '000000'),
            )

        with open(drawing_path, 'w', encoding='utf-8') as f:
            f.write(xml_content)

    # ZIPに再圧縮
    with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        for root, dirs, files in os.walk(temp_dir):
            for file in files:
                file_path = Path(root) / file
                arc_name = file_path.relative_to(temp_dir)
                zf.write(file_path, arc_name)

    # 一時ディレクトリを削除
    shutil.rmtree(temp_dir)
    return output_path


def _empty_drawing_xml() -> str:
    wsdr_ns = _EXCEL_DRAWING_NAMESPACES[""]
    a_ns = _EXCEL_DRAWING_NAMESPACES["a"]
    r_ns = _EXCEL_DRAWING_NAMESPACES["r"]
    return f'<wsDr xmlns="{wsdr_ns}" xmlns:a="{a_ns}" xmlns:r="{r_ns}" />'


def _next_numbered_part_index(directory: Path, prefix: str, suffix: str) -> int:
    max_index = 0
    if directory.exists():
        pattern = re.compile(rf"^{re.escape(prefix)}(\d+){re.escape(suffix)}$")
        for path in directory.iterdir():
            match = pattern.match(path.name)
            if match:
                max_index = max(max_index, int(match.group(1)))
    return max_index + 1


def _next_relationship_id(rel_root: ET.Element) -> str:
    max_id = 0
    for rel in list(rel_root):
        rel_id = rel.get("Id", "")
        match = re.fullmatch(r"rId(\d+)", rel_id)
        if match:
            max_id = max(max_id, int(match.group(1)))
    return f"rId{max_id + 1}"


def _relationships_root() -> ET.Element:
    return ET.Element("{http://schemas.openxmlformats.org/package/2006/relationships}Relationships")


def _relationship_elements(root: ET.Element) -> list[ET.Element]:
    return [
        child
        for child in list(root)
        if child.tag.endswith("Relationship")
    ]


def _target_to_package_path(temp_dir: Path, base_dir: Path, target: str) -> Path:
    if target.startswith("/"):
        return temp_dir / target.lstrip("/")
    return (base_dir / target).resolve()


def _worksheet_paths_by_name(temp_dir: Path) -> dict[str, Path]:
    workbook_path = temp_dir / "xl" / "workbook.xml"
    rels_path = temp_dir / "xl" / "_rels" / "workbook.xml.rels"
    workbook_root = ET.parse(workbook_path).getroot()
    rels_root = ET.parse(rels_path).getroot()
    rel_targets = {
        rel.get("Id"): rel.get("Target", "")
        for rel in _relationship_elements(rels_root)
    }
    ns = {
        "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    }
    sheets: dict[str, Path] = {}
    for sheet in workbook_root.findall("main:sheets/main:sheet", ns):
        name = sheet.get("name")
        rel_id = sheet.get(f"{{{ns['r']}}}id")
        target = rel_targets.get(rel_id or "", "")
        if name and target:
            sheets[name] = _target_to_package_path(temp_dir, temp_dir / "xl", target)
    return sheets


def _content_type_has_override(root: ET.Element, part_name: str) -> bool:
    return any(
        child.tag.endswith("Override") and child.get("PartName") == part_name
        for child in list(root)
    )


def _add_drawing_content_type(temp_dir: Path, drawing_part_name: str) -> None:
    content_types_path = temp_dir / "[Content_Types].xml"
    tree = ET.parse(content_types_path)
    root = tree.getroot()
    if not _content_type_has_override(root, drawing_part_name):
        override = ET.SubElement(
            root,
            "{http://schemas.openxmlformats.org/package/2006/content-types}Override",
        )
        override.set("PartName", drawing_part_name)
        override.set("ContentType", "application/vnd.openxmlformats-officedocument.drawing+xml")
    tree.write(content_types_path, encoding="utf-8", xml_declaration=True)


def _ensure_drawing_for_worksheet(temp_dir: Path, worksheet_path: Path) -> Path:
    sheet_tree = ET.parse(worksheet_path)
    sheet_root = sheet_tree.getroot()
    sheet_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    package_rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"

    rels_dir = worksheet_path.parent / "_rels"
    rels_dir.mkdir(parents=True, exist_ok=True)
    rels_path = rels_dir / f"{worksheet_path.name}.rels"
    if rels_path.exists():
        rels_tree = ET.parse(rels_path)
        rels_root = rels_tree.getroot()
    else:
        rels_root = _relationships_root()
        rels_tree = ET.ElementTree(rels_root)

    drawing_elem = sheet_root.find(f"{{{sheet_ns}}}drawing")
    if drawing_elem is not None:
        rel_id = drawing_elem.get(f"{{{rel_ns}}}id")
        for rel in _relationship_elements(rels_root):
            if rel.get("Id") == rel_id and rel.get("Target"):
                return _target_to_package_path(temp_dir, worksheet_path.parent, rel.get("Target", ""))

    drawings_dir = temp_dir / "xl" / "drawings"
    drawings_dir.mkdir(parents=True, exist_ok=True)
    drawing_index = _next_numbered_part_index(drawings_dir, "drawing", ".xml")
    drawing_path = drawings_dir / f"drawing{drawing_index}.xml"
    drawing_part_name = f"/xl/drawings/drawing{drawing_index}.xml"
    drawing_path.write_text(_empty_drawing_xml(), encoding="utf-8")
    _add_drawing_content_type(temp_dir, drawing_part_name)

    rel_id = _next_relationship_id(rels_root)
    rel = ET.SubElement(rels_root, f"{{{package_rel_ns}}}Relationship")
    rel.set("Id", rel_id)
    rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing")
    rel.set("Target", f"../drawings/drawing{drawing_index}.xml")

    new_drawing = ET.Element(f"{{{sheet_ns}}}drawing")
    new_drawing.set(f"{{{rel_ns}}}id", rel_id)
    insert_at = len(sheet_root)
    for idx, child in enumerate(list(sheet_root)):
        if child.tag in {
            f"{{{sheet_ns}}}legacyDrawing",
            f"{{{sheet_ns}}}legacyDrawingHF",
            f"{{{sheet_ns}}}picture",
            f"{{{sheet_ns}}}oleObjects",
            f"{{{sheet_ns}}}controls",
            f"{{{sheet_ns}}}webPublishItems",
            f"{{{sheet_ns}}}tableParts",
            f"{{{sheet_ns}}}extLst",
        }:
            insert_at = idx
            break
    sheet_root.insert(insert_at, new_drawing)
    sheet_tree.write(worksheet_path, encoding="utf-8", xml_declaration=True)
    rels_tree.write(rels_path, encoding="utf-8", xml_declaration=True)
    return drawing_path


def _add_sheet_shapes_to_excel(
    excel_path: Path,
    sheet_drawings: dict[str, dict[str, list[dict]]],
    output_path: Optional[Path] = None,
) -> Path:
    """Add rectangle/textbox DrawingML objects to specific worksheets."""
    excel_path = Path(excel_path)
    output_path = Path(output_path) if output_path else excel_path
    if not sheet_drawings:
        if output_path != excel_path:
            shutil.copy(excel_path, output_path)
        return output_path

    temp_dir = excel_path.parent / ".tmp_sheet_shapes"
    if temp_dir.exists():
        shutil.rmtree(temp_dir)
    _safe_extract_zip(excel_path, temp_dir)

    worksheet_paths = _worksheet_paths_by_name(temp_dir)
    shape_id = 3000
    for sheet_name, drawing_info in sheet_drawings.items():
        shapes = drawing_info.get("shapes", [])
        textboxes = drawing_info.get("textboxes", [])
        if not shapes and not textboxes:
            continue
        worksheet_path = worksheet_paths.get(sheet_name)
        if worksheet_path is None:
            continue
        drawing_path = _ensure_drawing_for_worksheet(temp_dir, worksheet_path)
        xml_content = drawing_path.read_text(encoding="utf-8")
        for shape in shapes:
            shape_id += 1
            xml_content = _add_rectangle_shape_to_drawing_xml(
                xml_content,
                shape_id=shape_id,
                name=shape.get("name", f"Annotation Rectangle {shape_id}"),
                from_col=shape["from_col"],
                from_col_off=shape.get("from_col_off", 0),
                from_row=shape["from_row"],
                from_row_off=shape.get("from_row_off", 0),
                to_col=shape["to_col"],
                to_col_off=shape.get("to_col_off", 0),
                to_row=shape["to_row"],
                to_row_off=shape.get("to_row_off", 0),
                line_width_emu=shape.get("line_width_emu", 38100),
                line_color=shape.get("line_color", "FF0000"),
            )
        for textbox in textboxes:
            shape_id += 1
            xml_content = _add_textbox_shape_to_drawing_xml(
                xml_content,
                shape_id=shape_id,
                name=textbox.get("name", f"Annotation Textbox {shape_id}"),
                from_col=textbox["from_col"],
                from_col_off=textbox.get("from_col_off", 0),
                from_row=textbox["from_row"],
                from_row_off=textbox.get("from_row_off", 0),
                to_col=textbox["to_col"],
                to_col_off=textbox.get("to_col_off", 0),
                to_row=textbox["to_row"],
                to_row_off=textbox.get("to_row_off", 0),
                text=textbox["text"],
                font_size_pt=textbox.get("font_size_pt", 10),
                font_color=textbox.get("font_color", "FF0000"),
                fill_color=textbox.get("fill_color", "FFFFCC"),
                line_color=textbox.get("line_color", "000000"),
            )
        drawing_path.write_text(xml_content, encoding="utf-8")

    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for root, dirs, files in os.walk(temp_dir):
            for file in files:
                file_path = Path(root) / file
                zf.write(file_path, file_path.relative_to(temp_dir))

    shutil.rmtree(temp_dir)
    return output_path


def _pixel_y_to_excel_row(
    pixel_y: int,
    image_start_row: int,
    image_height_px: int,
    rows_for_image: int,
) -> int:
    """
    画像内のピクセルY座標からExcelの行番号を計算する。

    Args:
        pixel_y: 画像内のY座標（ピクセル、上端=0）
        image_start_row: 画像が配置されている開始行（1-indexed）
        image_height_px: 画像の高さ（ピクセル）
        rows_for_image: 画像が占めるExcel行数

    Returns:
        対応するExcel行番号（1-indexed）
    """
    if image_height_px <= 0:
        return image_start_row
    # 比率でマッピング
    ratio = pixel_y / image_height_px
    row_offset = int(ratio * rows_for_image)
    return image_start_row + row_offset


def _excel_column_width_to_pixels(width: Optional[float]) -> int:
    """Approximate Excel column width in pixels using openpyxl's display convention."""
    width = 8.43 if width is None else float(width)
    if width < 1:
        return max(1, int(width * 12))
    return max(1, int(width * 7 + 5))


def _excel_row_height_to_pixels(height_pt: Optional[float]) -> float:
    """Convert Excel row height points to pixels at 96 dpi."""
    height_pt = 15.0 if height_pt is None else float(height_pt)
    return max(1.0, height_pt * 96.0 / 72.0)


def _excel_marker_from_image_offset(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    *,
    start_col_idx: int,
    start_row_idx: int,
    x_px: float,
    y_px: float,
) -> tuple[int, int, int, int]:
    """Convert image-relative display pixels to a DrawingML cell marker."""
    col_idx = start_col_idx
    remaining_x = max(0.0, float(x_px))
    while True:
        letter = get_column_letter(col_idx + 1)
        col_px = _excel_column_width_to_pixels(ws.column_dimensions[letter].width)
        if remaining_x < col_px:
            break
        remaining_x -= col_px
        col_idx += 1

    row_idx = start_row_idx
    remaining_y = max(0.0, float(y_px))
    while True:
        row_px = _excel_row_height_to_pixels(ws.row_dimensions[row_idx + 1].height)
        if remaining_y < row_px:
            break
        remaining_y -= row_px
        row_idx += 1

    return (
        col_idx,
        int(round(remaining_x * 9525)),
        row_idx,
        int(round(remaining_y * 9525)),
    )


def _display_width_units(text: str) -> int:
    """Approximate text width, counting East Asian wide/fullwidth chars as 2 units."""
    total = 0
    for ch in text:
        total += 2 if unicodedata.east_asian_width(ch) in {"F", "W"} else 1
    return total


def _estimate_textbox_rows(text: str, *, width_px: int, min_rows: int = 4) -> int:
    """Estimate Excel row span needed to show wrapped textbox text."""
    # Roughly 7 px per Latin unit at 10 pt. Wide Japanese chars count as 2 units.
    units_per_line = max(18, width_px // 7)
    wrapped_lines = 0
    for paragraph in str(text).splitlines() or [""]:
        units = max(1, _display_width_units(paragraph))
        wrapped_lines += max(1, math.ceil(units / units_per_line))
    # Extra rows cover textbox padding and Excel's line-height differences.
    return max(min_rows, wrapped_lines + 2)


def _annotation_display_text(annotation: Any) -> str:
    reason = str(getattr(annotation, "reason", "") or "").strip()
    if reason:
        return reason
    phrase = str(getattr(annotation, "phrase", "") or "").strip()
    if re.search(r"\btarget\[\d+\]\s+primary\s+request\b", phrase, flags=re.IGNORECASE):
        return ""
    return phrase


def add_capture_sheet_with_images(
    excel_path: str,
    images_dir: str = "data/input/sample_image",
    row_height_pt: float = 15.0,
    margin_rows: int = 2,
    output_excel_path: Optional[str] = None,
    annotate_phrases: Optional[dict[str, list[str]]] = None,
    annotate_llm: Any = None,
    annotate_output_dir: str = "data/output/annotated_capture",
    output_excel_sheet_name: str = "キャプチャ",
    annotate_max_iters: int = 3,
    pdf_dpi: int = 150,
    pdf_render_dir: Optional[str] = None,
    annotation_column: str = "A",
    image_column: str = "B",
    max_workers: int = 3,
    use_shape_overlay: bool = False,
    use_textbox_annotation: bool = False,
) -> Path:
    """
    excel_path のExcelに sheet_name を作成し、images_dir 配下の画像をファイル名順に上から貼り付ける。
    既に同名シートがある場合は削除して作り直す。

    Args:
        use_shape_overlay: Trueの場合、画像に赤枠を埋め込む代わりに、
                          元画像をExcelに貼り付けてExcelの図形で赤枠をオーバーレイする。
                          LLMでの評価は既存通り画像に赤枠を埋め込んで行い、
                          確定後にExcel出力時に元画像+図形オーバーレイの方式に切り替える。
        use_textbox_annotation: Trueの場合、アノテーションをセルに直接書き込む代わりに、
                               テキストボックス図形として配置する。

    NOTE:
    - 画像貼り付けには Pillow が必要です（未インストールの場合は `pip install pillow`）。
    """
    excel_path_p = Path(excel_path)
    images_dir_p = Path(images_dir)

    if not excel_path_p.exists():
        raise FileNotFoundError(f"Excelファイルが見つかりません: {excel_path_p}")
    if not images_dir_p.exists():
        raise FileNotFoundError(f"画像フォルダが見つかりません: {images_dir_p}")

    # 対応拡張子:
    # - 画像: png/jpg/jpeg/bmp/gif/webp/tif/tiff
    # - PDF: pdf（ページごとにPNGへ変換して貼り付け）
    image_exts = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp", ".tif", ".tiff"}
    pdf_paths = sorted(
        [p for p in images_dir_p.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"],
        key=lambda p: p.name,
    )

    # 画像とPDFページを「ファイル名順→PDFはページ順」で並べる
    items: list[tuple[tuple[str, int], Path]] = []
    for p in images_dir_p.iterdir():
        if not p.is_file():
            continue
        if p.suffix.lower() in image_exts:
            items.append(((p.name, 0), p))

    if pdf_paths:
        render_base = (
            Path(pdf_render_dir)
            if pdf_render_dir
            else Path("data/output/pdf_pages")
        )
        for pdf in pdf_paths:
            rendered = render_pdf_to_png_pages(
                pdf,
                output_dir=render_base,
                dpi=pdf_dpi,
            )
            for page_idx, png_path in enumerate(rendered, start=1):
                items.append(((pdf.name, page_idx), png_path))

    image_paths = [p for _, p in sorted(items, key=lambda t: t[0])]
    if not image_paths:
        raise FileNotFoundError(f"画像/PDFが見つかりません: {images_dir_p}")

    wb = openpyxl.load_workbook(excel_path_p)
    if output_excel_sheet_name in wb.sheetnames:
        wb.remove(wb[output_excel_sheet_name])

    ws = wb.create_sheet(title=output_excel_sheet_name)
    ws.sheet_view.showGridLines = False
    # アノテーション列（A列）の幅を広めに取り、テキストボックスの折り返しを安定させる。
    annotation_column_width = 62
    annotation_textbox_width_px = 420
    ws.column_dimensions[annotation_column].width = annotation_column_width
    # 画像列（B列）の幅を設定
    ws.column_dimensions[image_column].width = 120

    # 画像を上から順に配置
    # かぶり防止のため、シート側のデフォルト行高を固定し、その前提で「画像高さ→必要行数」を見積もる。
    ws.sheet_format.defaultRowHeight = row_height_pt

    # --- 並列処理: LLMアノテーションを事前に並列実行 ---
    annotation_results: dict[Path, AnnotationResult] = {}
    if annotate_phrases and annotate_llm is not None:
        # アノテーション対象の画像を特定
        images_to_annotate = [
            img_p for img_p in image_paths
            if Path(img_p).exists() and annotate_phrases.get(img_p.name, [])
        ]

        def _process_single_image(img_p: Path) -> tuple[Path, AnnotationResult]:
            """1画像のアノテーション処理（並列実行用）"""
            result = annotate_image_with_llm_red_boxes(
                llm=annotate_llm,
                image_path=img_p,
                target_phrases=annotate_phrases.get(img_p.name, []),
                output_dir=Path(annotate_output_dir),
                max_iters=annotate_max_iters,
                embed_text_in_image=False,
            )
            return (img_p, result)

        # 並列実行（max_workers で並列数を制御）
        if images_to_annotate:
            effective_workers = min(max_workers, len(images_to_annotate))
            print(f"[並列処理] {len(images_to_annotate)}画像を{effective_workers}並列で処理中...")
            with ThreadPoolExecutor(max_workers=effective_workers) as executor:
                futures = {
                    executor.submit(_process_single_image, img_p): img_p
                    for img_p in images_to_annotate
                }
                for future in as_completed(futures):
                    img_p = futures[future]
                    try:
                        path, result = future.result()
                        annotation_results[path] = result
                        print(f"[完了] {path.name}")
                    except Exception as e:
                        print(f"[エラー] {img_p.name}: {e}")
            print(f"[並列処理] 完了")

    # --- Excelへの書き込み（直列処理） ---
    # シェイプオーバーレイ用の情報を収集
    shape_overlay_info: list[dict] = []  # シェイプ情報のリスト
    textbox_info: list[dict] = []  # テキストボックス情報のリスト

    row = 1
    next_annotation_row = 1
    for image_path in image_paths:
        if not Path(image_path).exists():
            # フォルダ内のファイルが途中で削除された等のケースはスキップ
            continue
        start_row = row
        next_annotation_row = max(next_annotation_row, start_row)
        img_path_for_excel = image_path
        annotation_result: Optional[AnnotationResult] = annotation_results.get(image_path)

        if annotation_result is not None:
            if use_shape_overlay and annotation_result.original_image_path:
                # シェイプオーバーレイモード：元画像を使用
                img_path_for_excel = annotation_result.original_image_path
            else:
                # 通常モード：赤枠付き画像を使用
                img_path_for_excel = annotation_result.image_path

        img = XLImage(str(img_path_for_excel))

        # 元画像のサイズを取得（アノテーション位置計算用）
        original_width = annotation_result.image_width if annotation_result else 0
        original_height = annotation_result.image_height if annotation_result else 0
        if original_height == 0:
            with Image.open(image_path) as pil_im:
                original_width, original_height = pil_im.size

        # 横幅が大きすぎる場合だけ縮小（貼り付け後の見栄え用）
        max_width_px = 900
        scale = 1.0
        if getattr(img, "width", None) and img.width > max_width_px:
            scale = max_width_px / float(img.width)
            img.width = int(img.width * scale)
            img.height = int(img.height * scale)

        # 画像をB列（image_column）に配置
        ws.add_image(img, f"{image_column}{row}")

        # 次の画像開始行を計算（px→pt を 96dpi 前提で換算）
        height_px = int(getattr(img, "height", 0) or 0)
        height_pt = (height_px * 72.0) / 96.0 if height_px > 0 else 300.0
        rows_needed = max(1, int((height_pt / row_height_pt) + margin_rows))

        # 行の高さを明示し、テンプレ側の行高差異によるズレを抑える
        for r in range(start_row, start_row + rows_needed):
            ws.row_dimensions[r].height = row_height_pt

        # アノテーションをA列（annotation_column）に配置
        if annotation_result and annotation_result.annotations:
            sorted_annotations = sorted(
                annotation_result.annotations,
                key=lambda item: (item.box.y1, item.box.x1),
            )
            for ann in sorted_annotations:
                # ピクセルY座標からExcel行を計算（元画像の座標系を使用）
                pixel_y = ann.box.y1
                target_row = _pixel_y_to_excel_row(
                    pixel_y=pixel_y,
                    image_start_row=start_row,
                    image_height_px=original_height,
                    rows_for_image=rows_needed - margin_rows,  # マージン分を除く
                )
                # アノテーションテキストを作成
                annotation_text = _annotation_display_text(ann)

                if use_textbox_annotation:
                    # テキストボックスモード：テキストボックス情報を収集
                    EMU_PER_PIXEL = 9525
                    # アノテーション列のインデックス（A=0）
                    ann_col_idx = ord(annotation_column.upper()) - ord('A')
                    # テキストボックスの高さ（行数）を計算
                    # テキスト行数に応じて高さを調整
                    textbox_rows = _estimate_textbox_rows(
                        annotation_text,
                        width_px=annotation_textbox_width_px,
                        min_rows=4,
                    )
                    target_row = max(target_row, next_annotation_row)
                    next_annotation_row = target_row + textbox_rows + 1
                    # テキストボックスの幅（EMU）：列幅を基準に設定
                    textbox_width_emu = int(annotation_textbox_width_px * 9525)

                    textbox_info.append({
                        'from_col': ann_col_idx,
                        'from_col_off': 0,
                        'from_row': target_row - 1,  # 0-indexed
                        'from_row_off': 0,
                        'to_col': ann_col_idx,
                        'to_col_off': textbox_width_emu,
                        'to_row': target_row - 1 + textbox_rows,  # 0-indexed
                        'to_row_off': 0,
                        'text': annotation_text,
                        'font_size_pt': 10,
                        'font_color': 'FF0000',
                        'fill_color': 'FFFFCC',
                        'line_color': '000000',
                    })
                else:
                    # 通常モード：セルにテキストを設定
                    cell = ws[f"{annotation_column}{target_row}"]
                    cell.value = annotation_text
                    cell.alignment = Alignment(
                        wrap_text=True,
                        vertical="top",
                    )
                    # 赤色のフォントを設定
                    cell.font = Font(
                        color="FF0000",
                        bold=True,
                    )

                # シェイプオーバーレイモードの場合、シェイプ情報を収集
                if use_shape_overlay:
                    # 画像のスケーリングを考慮
                    box_x1 = int(ann.box.x1 * scale)
                    box_y1 = int(ann.box.y1 * scale)
                    box_x2 = max(box_x1 + 1, int(ann.box.x2 * scale))
                    box_y2 = max(box_y1 + 1, int(ann.box.y2 * scale))

                    # 画像列のインデックス（B=1, C=2, ...）
                    image_col_idx = ord(image_column.upper()) - ord('A')
                    from_col_idx, from_col_off, from_row_idx, from_row_off = (
                        _excel_marker_from_image_offset(
                            ws,
                            start_col_idx=image_col_idx,
                            start_row_idx=start_row - 1,
                            x_px=box_x1,
                            y_px=box_y1,
                        )
                    )
                    to_col_idx, to_col_off, to_row_idx, to_row_off = (
                        _excel_marker_from_image_offset(
                            ws,
                            start_col_idx=image_col_idx,
                            start_row_idx=start_row - 1,
                            x_px=box_x2,
                            y_px=box_y2,
                        )
                    )

                    shape_overlay_info.append({
                        'from_col': from_col_idx,
                        'from_col_off': from_col_off,
                        'from_row': from_row_idx,
                        'from_row_off': from_row_off,
                        'to_col': to_col_idx,
                        'to_col_off': to_col_off,
                        'to_row': to_row_idx,
                        'to_row_off': to_row_off,
                        'line_color': 'FF0000',  # 赤
                        'line_width_emu': 38100,  # 約3pt
                    })

        row += rows_needed

    save_path = Path(output_excel_path) if output_excel_path else excel_path_p
    try:
        save_path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(save_path)
    except PermissionError as e:
        # in-place保存がロック等で失敗する場合に備え、別名保存にフォールバック
        fallback = save_path
        if save_path == excel_path_p:
            fallback = excel_path_p.with_name(f"{excel_path_p.stem}__capture.xlsx")
        try:
            fallback.parent.mkdir(parents=True, exist_ok=True)
            wb.save(fallback)
            save_path = fallback
        except Exception:
            raise PermissionError(
                f"Excelファイルの保存に失敗しました。Excelで '{excel_path_p.name}' を開いている場合は閉じてから再実行してください: {excel_path_p}"
            ) from e

    # シェイプオーバーレイモードまたはテキストボックスモードの場合、保存後に図形を追加
    if shape_overlay_info or textbox_info:
        if shape_overlay_info:
            print(f"[シェイプオーバーレイ] {len(shape_overlay_info)}個のシェイプを追加中...")
        if textbox_info:
            print(f"[テキストボックス] {len(textbox_info)}個のテキストボックスを追加中...")
        _add_shapes_to_excel(save_path, shape_overlay_info, save_path, textboxes=textbox_info)
        print(f"[図形追加] 完了")

    return save_path


def create_capture_workbook_from_annotation_results(
    *,
    output_excel_path: str | Path,
    captures: list[dict[str, Any]],
    row_height_pt: float = 15.0,
    margin_rows: int = 2,
    annotation_column: str = "A",
    image_column: str = "B",
    sheet_name_prefix: str = "Capture",
    use_shape_overlay: bool = True,
    use_textbox_annotation: bool = True,
) -> Path:
    """Create an Excel evidence workbook from already-computed annotation results."""
    output_path = Path(output_excel_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    if wb.sheetnames:
        wb.remove(wb[wb.sheetnames[0]])

    shape_drawings: dict[str, dict[str, list[dict[str, Any]]]] = {}

    for capture_index, capture in enumerate(captures, start=1):
        annotation_result = capture.get("annotation_result")
        if not isinstance(annotation_result, AnnotationResult):
            continue
        image_path = Path(capture.get("image_path") or annotation_result.original_image_path or annotation_result.image_path)
        if not image_path.exists():
            continue
        requested_sheet_name = str(capture.get("sheet_name") or f"{sheet_name_prefix} {capture_index}")
        sheet_name = _unique_sheet_title(wb, requested_sheet_name[:31])
        ws = wb.create_sheet(title=sheet_name)
        ws.sheet_view.showGridLines = False
        ws.sheet_format.defaultRowHeight = row_height_pt
        ws.column_dimensions[annotation_column].width = 62
        ws.column_dimensions[image_column].width = 120
        ws.freeze_panes = "B1"

        ws[f"{annotation_column}1"] = str(capture.get("description") or requested_sheet_name)
        ws[f"{annotation_column}1"].font = Font(bold=True, color="404040")
        ws[f"{annotation_column}1"].alignment = Alignment(wrap_text=True, vertical="top")

        img_path_for_excel = image_path
        if not use_shape_overlay:
            img_path_for_excel = Path(annotation_result.image_path)
        img = XLImage(str(img_path_for_excel))

        original_width = annotation_result.image_width
        original_height = annotation_result.image_height
        if original_width <= 0 or original_height <= 0:
            with Image.open(image_path) as pil_im:
                original_width, original_height = pil_im.size

        max_width_px = 900
        scale = 1.0
        if getattr(img, "width", None) and img.width > max_width_px:
            scale = max_width_px / float(img.width)
            img.width = int(img.width * scale)
            img.height = int(img.height * scale)

        start_row = 1
        ws.add_image(img, f"{image_column}{start_row}")

        height_px = int(getattr(img, "height", 0) or 0)
        height_pt = (height_px * 72.0) / 96.0 if height_px > 0 else 300.0
        rows_needed = max(1, int((height_pt / row_height_pt) + margin_rows))
        for row_num in range(start_row, start_row + rows_needed + 2):
            ws.row_dimensions[row_num].height = row_height_pt

        sheet_shapes: list[dict[str, Any]] = []
        sheet_textboxes: list[dict[str, Any]] = []
        next_annotation_row = 3
        sorted_annotations = sorted(
            annotation_result.annotations,
            key=lambda item: (item.box.y1, item.box.x1),
        )
        for ann_index, ann in enumerate(sorted_annotations, start=1):
            target_row = _pixel_y_to_excel_row(
                pixel_y=ann.box.y1,
                image_start_row=start_row,
                image_height_px=original_height,
                rows_for_image=max(1, rows_needed - margin_rows),
            )
            annotation_text = _annotation_display_text(ann)

            if use_textbox_annotation:
                annotation_textbox_width_px = 420
                textbox_rows = _estimate_textbox_rows(
                    annotation_text,
                    width_px=annotation_textbox_width_px,
                    min_rows=4,
                )
                target_row = max(target_row, next_annotation_row)
                next_annotation_row = target_row + textbox_rows + 1
                ann_col_idx = ord(annotation_column.upper()) - ord("A")
                sheet_textboxes.append(
                    {
                        "name": f"{sheet_name} Annotation {ann_index}",
                        "from_col": ann_col_idx,
                        "from_col_off": 0,
                        "from_row": target_row - 1,
                        "from_row_off": 0,
                        "to_col": ann_col_idx,
                        "to_col_off": int(annotation_textbox_width_px * 9525),
                        "to_row": target_row - 1 + textbox_rows,
                        "to_row_off": 0,
                        "text": annotation_text,
                        "font_size_pt": 10,
                        "font_color": "FF0000",
                        "fill_color": "FFFFCC",
                        "line_color": "000000",
                    }
                )
            else:
                cell = ws[f"{annotation_column}{target_row}"]
                cell.value = annotation_text
                cell.alignment = Alignment(wrap_text=True, vertical="top")
                cell.font = Font(color="FF0000", bold=True)

            if use_shape_overlay:
                box_x1 = int(ann.box.x1 * scale)
                box_y1 = int(ann.box.y1 * scale)
                box_x2 = max(box_x1 + 1, int(ann.box.x2 * scale))
                box_y2 = max(box_y1 + 1, int(ann.box.y2 * scale))
                image_col_idx = ord(image_column.upper()) - ord("A")
                from_col_idx, from_col_off, from_row_idx, from_row_off = _excel_marker_from_image_offset(
                    ws,
                    start_col_idx=image_col_idx,
                    start_row_idx=start_row - 1,
                    x_px=box_x1,
                    y_px=box_y1,
                )
                to_col_idx, to_col_off, to_row_idx, to_row_off = _excel_marker_from_image_offset(
                    ws,
                    start_col_idx=image_col_idx,
                    start_row_idx=start_row - 1,
                    x_px=box_x2,
                    y_px=box_y2,
                )
                sheet_shapes.append(
                    {
                        "name": f"{sheet_name} Rectangle {ann_index}",
                        "from_col": from_col_idx,
                        "from_col_off": from_col_off,
                        "from_row": from_row_idx,
                        "from_row_off": from_row_off,
                        "to_col": to_col_idx,
                        "to_col_off": to_col_off,
                        "to_row": to_row_idx,
                        "to_row_off": to_row_off,
                        "line_color": "FF0000",
                        "line_width_emu": 38100,
                    }
                )

        shape_drawings[sheet_name] = {"shapes": sheet_shapes, "textboxes": sheet_textboxes}

    if not wb.sheetnames:
        ws = wb.create_sheet(title=sheet_name_prefix[:31])
        ws["A1"] = "No capture annotations were available."

    wb.save(output_path)
    _add_sheet_shapes_to_excel(output_path, shape_drawings, output_path)
    return output_path


def _image_suffix_to_mime_type(p: Path) -> str:
    ext = p.suffix.lower().lstrip(".")
    if ext in {"jpg", "jpeg"}:
        return "image/jpeg"
    if ext == "png":
        return "image/png"
    if ext == "webp":
        return "image/webp"
    if ext in {"tif", "tiff"}:
        return "image/tiff"
    if ext == "gif":
        return "image/gif"
    if ext == "bmp":
        return "image/bmp"
    # fallback
    return "image/png"


def _encode_image_as_data_url(image_path: Path) -> str:
    mime = _image_suffix_to_mime_type(image_path)
    b64 = base64.b64encode(image_path.read_bytes()).decode("ascii")
    return f"data:{mime};base64,{b64}"


def _prepare_llm_detection_image(image_path: Path, output_path: Path) -> Path:
    """Create a coordinate-preserving, readability-enhanced image for Vision detection."""
    image_path = Path(image_path)
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with Image.open(image_path) as im:
        rgb = im.convert("RGB")
    enhanced = ImageOps.autocontrast(rgb, cutoff=1)
    enhanced = ImageEnhance.Contrast(enhanced).enhance(1.12)
    enhanced = ImageEnhance.Sharpness(enhanced).enhance(1.35)
    enhanced = enhanced.filter(ImageFilter.UnsharpMask(radius=1.0, percent=85, threshold=3))
    enhanced.save(output_path, format="PNG")
    return output_path


def _coerce_int(v: Any, default: int = 0) -> int:
    try:
        if isinstance(v, bool):
            return default
        if isinstance(v, (int, float)):
            return int(round(float(v)))
        s = str(v).strip()
        if s == "":
            return default
        return int(round(float(s)))
    except Exception:
        return default


def _compute_detection_scale(width: int, height: int, max_long_side: int) -> tuple[int, int]:
    """
    Vision LLMに送る前の検出用画像の入力解像度正規化サイズを計算する。

    長辺（width, heightのうち大きい方）が max_long_side を超える場合のみ、
    アスペクト比を維持したまま (new_width, new_height) に縮小する。
    画像を拡大することはない。

    max_long_side <= 0 の場合は無効化とみなし、リサイズせず (width, height) をそのまま返す。
    """
    if max_long_side <= 0:
        return width, height
    if width <= 0 or height <= 0:
        return width, height
    long_side = max(width, height)
    if long_side <= max_long_side:
        return width, height
    scale = max_long_side / float(long_side)
    new_width = max(1, int(round(width * scale)))
    new_height = max(1, int(round(height * scale)))
    return new_width, new_height


def _scale_box_coords(box: dict[str, Any], sx: float, sy: float) -> dict[str, int]:
    """
    box（{"x1","y1","x2","y2"}想定）の x1/x2 に sx、y1/y2 に sy を掛けてroundした新しいdictを返す。

    LLMに縮小画像の座標系で回答させた場合に、元画像の座標系へ決定的にスケールバックするために使う。
    """
    return {
        "x1": int(round(_coerce_int(box.get("x1", 0)) * sx)),
        "y1": int(round(_coerce_int(box.get("y1", 0)) * sy)),
        "x2": int(round(_coerce_int(box.get("x2", 0)) * sx)),
        "y2": int(round(_coerce_int(box.get("y2", 0)) * sy)),
    }


def _expand_span_to_minimum(lo: int, hi: int, minimum: int, limit: int) -> tuple[int, int]:
    """[lo, hi] 区間を中心を保ったまま最小幅 minimum まで [0, limit-1] 内で広げる。"""
    if hi - lo >= minimum:
        return lo, hi
    center = (lo + hi) / 2.0
    half = minimum / 2.0
    new_lo = int(round(center - half))
    new_hi = new_lo + minimum
    if new_lo < 0:
        new_lo, new_hi = 0, min(limit - 1, minimum)
    elif new_hi > limit - 1:
        new_hi = limit - 1
        new_lo = max(0, new_hi - minimum)
    return new_lo, new_hi


def _clamp_box(
    box: dict[str, Any],
    width: int,
    height: int,
    *,
    min_size: int = 8,
) -> Optional[dict[str, int]]:
    """
    box: {"x1":..,"y1":..,"x2":..,"y2":..} を想定

    - 画像と全く重ならないボックスは破棄する（クランプで画像端に張り付いた
      偽ボックスが生まれるのを防ぐ）。
    - 画像内にあるが極小のボックスは、破棄せず中心を保って最小サイズへ広げる
      （点のような座標が返っても対象の位置を失わない）。
    """
    x1 = _coerce_int(box.get("x1"), 0)
    y1 = _coerce_int(box.get("y1"), 0)
    x2 = _coerce_int(box.get("x2"), 0)
    y2 = _coerce_int(box.get("y2"), 0)

    # クランプ前に画像との重なりを判定する
    if min(x1, x2) > width - 1 or max(x1, x2) < 0:
        return None
    if min(y1, y2) > height - 1 or max(y1, y2) < 0:
        return None

    x1 = max(0, min(width - 1, x1))
    x2 = max(0, min(width - 1, x2))
    y1 = max(0, min(height - 1, y1))
    y2 = max(0, min(height - 1, y2))

    # 正規化
    if x2 < x1:
        x1, x2 = x2, x1
    if y2 < y1:
        y1, y2 = y2, y1

    # 最小サイズ確保（極小ボックスは中心を保って拡張）
    x1, x2 = _expand_span_to_minimum(x1, x2, min_size, width)
    y1, y2 = _expand_span_to_minimum(y1, y2, min_size, height)
    if x2 - x1 < 2 or y2 - y1 < 2:
        return None
    return {"x1": x1, "y1": y1, "x2": x2, "y2": y2}


def _foreground_text_mask(crop: Any) -> Optional[Any]:
    """
    グレースケール画像から前景（文字・図形）のマスク（255=前景）を作る。

    固定閾値ではなくOtsuの適応閾値を用い、明背景/暗背景の両方に対応する。
    ほぼ一様な領域（空白）では None ではなく全ゼロのマスクを返す。
    二値化に失敗した場合のみ None を返す。
    """
    try:
        import cv2
        import numpy as np
    except Exception:
        return None

    if crop is None or crop.size == 0:
        return None
    # ほぼ一様（空白）なら前景なし
    if float(crop.std()) < 8.0:
        return np.zeros_like(crop, dtype="uint8")
    try:
        blur = cv2.GaussianBlur(crop, (3, 3), 0)
        _, dark_mask = cv2.threshold(blur, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
        dark_ratio = float((dark_mask > 0).mean())
        if dark_ratio <= 0.5:
            # 明るい背景に暗い文字（一般的な書類）
            return dark_mask
        # 暗い背景に明るい文字（ダークテーマのスクリーンショット等）
        _, light_mask = cv2.threshold(blur, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
        return light_mask
    except Exception:
        return None


def _box_foreground_ratio(image_path: Path, box: dict[str, int]) -> float:
    """ボックス内の前景（文字・図形）画素の割合を返す。空白領域なら0に近い値。"""
    try:
        import numpy as np
    except Exception:
        return 1.0  # 判定不能時はガードを発動させない

    try:
        with Image.open(image_path) as im:
            gray = np.array(im.convert("L"))
    except Exception:
        return 1.0
    crop = gray[max(0, box["y1"]):max(0, box["y2"]), max(0, box["x1"]):max(0, box["x2"])]
    if crop.size == 0:
        return 0.0
    if float(crop.std()) < 8.0:
        return 0.0
    background = float(np.median(crop))
    return float((np.abs(crop.astype("int16") - int(background)) > 40).mean())


def _snap_box_to_foreground_text(
    image_path: Path,
    box: dict[str, int],
    width: int,
    height: int,
) -> dict[str, int]:
    """Tighten a Vision box to the nearest foreground text line in the image."""
    try:
        import cv2
        import numpy as np
    except Exception:
        return box

    box_w = max(1, box["x2"] - box["x1"])
    box_h = max(1, box["y2"] - box["y1"])
    x_pad = max(30, int(box_w * 0.15))
    y_pad_up = max(80, int(box_h * 2.5))
    y_pad_down = max(60, int(box_h * 1.5))
    sx1 = max(0, box["x1"] - x_pad)
    sy1 = max(0, box["y1"] - y_pad_up)
    sx2 = min(width, box["x2"] + x_pad)
    sy2 = min(height, box["y2"] + y_pad_down)
    if sx2 <= sx1 or sy2 <= sy1:
        return box

    with Image.open(image_path) as im:
        gray = np.array(im.convert("L"))
    crop = gray[sy1:sy2, sx1:sx2]
    if crop.size == 0:
        return box

    # Keep foreground text strokes, then dilate slightly so characters in one line group together.
    mask = _foreground_text_mask(crop)
    if mask is None:
        return box
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (7, 3))
    dilated = cv2.dilate(mask, kernel, iterations=1)
    num_labels, labels, stats, centroids = cv2.connectedComponentsWithStats(dilated, 8)

    components: list[dict[str, float]] = []
    crop_w = sx2 - sx1
    crop_h = sy2 - sy1
    for label in range(1, num_labels):
        x, y, w, h, area = stats[label]
        if area < 12 or w < 3 or h < 3:
            continue
        if w > crop_w * 0.92 and h <= 8:
            continue
        if h > crop_h * 0.85 and w <= 8:
            continue
        components.append({
            "x1": float(sx1 + x),
            "y1": float(sy1 + y),
            "x2": float(sx1 + x + w),
            "y2": float(sy1 + y + h),
            "cx": float(sx1 + centroids[label][0]),
            "cy": float(sy1 + centroids[label][1]),
        })

    if not components:
        return box

    line_groups: list[list[dict[str, float]]] = []
    for component in sorted(components, key=lambda c: c["cy"]):
        for group in line_groups:
            group_cy = sum(c["cy"] for c in group) / len(group)
            if abs(component["cy"] - group_cy) <= max(12.0, box_h * 0.45):
                group.append(component)
                break
        else:
            line_groups.append([component])

    original_cx = (box["x1"] + box["x2"]) / 2.0
    original_cy = (box["y1"] + box["y2"]) / 2.0
    candidates: list[tuple[float, dict[str, int]]] = []
    for group in line_groups:
        gx1 = min(c["x1"] for c in group)
        gy1 = min(c["y1"] for c in group)
        gx2 = max(c["x2"] for c in group)
        gy2 = max(c["y2"] for c in group)
        if gx2 - gx1 < 8 or gy2 - gy1 < 5:
            continue
        horizontal_overlap = max(0.0, min(gx2, box["x2"]) - max(gx1, box["x1"]))
        overlap_ratio = horizontal_overlap / max(1.0, min(gx2 - gx1, box_w))
        group_cx = (gx1 + gx2) / 2.0
        group_cy = (gy1 + gy2) / 2.0
        score = abs(group_cy - original_cy) + 0.25 * abs(group_cx - original_cx)
        if overlap_ratio < 0.15:
            score += 120.0
        refined = {
            "x1": int(max(0, round(gx1 - 3))),
            "y1": int(max(0, round(gy1 - 3))),
            "x2": int(min(width - 1, round(gx2 + 3))),
            "y2": int(min(height - 1, round(gy2 + 3))),
        }
        candidates.append((score, refined))

    if not candidates:
        return box
    candidates.sort(key=lambda item: item[0])
    return candidates[0][1]


def _should_snap_to_foreground_text(phrase: str, reason: str) -> bool:
    """Use text-line snapping for literal phrases, but keep LLM regions for semantic blocks/columns."""
    text = f"{phrase} {reason}".lower()
    semantic_markers = (
        "請求書宛先",
        "請求先",
        "宛先",
        "単価",
        "個数",
        "数量",
        "金額",
        "根拠",
        "内訳",
        "算出根拠",
        "bill to",
        "billed to",
        "sold to",
        "invoice recipient",
        "recipient block",
        "customer block",
        "unit price",
        "qty",
        "quantity",
        "table column",
        "table values",
        "column header",
        "column text",
        "line-item",
        "label and value",
        "label/value",
        "temp",
        "button",
        "icon",
        "panel",
        "status panel",
        "process box",
        "diagram",
        "flowchart",
        "bottleneck",
        "warning",
        "alert",
        "object",
        "evidence",
        "basis",
        "source",
        "breakdown",
        "calculation basis",
        "supporting",
    )
    return not any(marker in text for marker in semantic_markers)


def _is_evidence_request(phrase: str, reason: str) -> bool:
    text = f"{phrase} {reason}".lower()
    markers = (
        "根拠",
        "内訳",
        "evidence",
        "basis",
        "source",
        "breakdown",
        "calculation basis",
        "supporting",
    )
    return any(marker in text for marker in markers)


def _box_area(box: dict[str, int]) -> int:
    return max(0, box["x2"] - box["x1"]) * max(0, box["y2"] - box["y1"])


def _box_iou(lhs: dict[str, int], rhs: dict[str, int]) -> float:
    ix1 = max(lhs["x1"], rhs["x1"])
    iy1 = max(lhs["y1"], rhs["y1"])
    ix2 = min(lhs["x2"], rhs["x2"])
    iy2 = min(lhs["y2"], rhs["y2"])
    intersection = max(0, ix2 - ix1) * max(0, iy2 - iy1)
    if intersection <= 0:
        return 0.0
    union = _box_area(lhs) + _box_area(rhs) - intersection
    return intersection / union if union > 0 else 0.0


def _median_box(boxes: list[dict[str, int]]) -> dict[str, int]:
    """複数ボックスの座標ごとの中央値ボックスを返す。"""
    import statistics

    return {
        key: int(round(statistics.median(b[key] for b in boxes)))
        for key in ("x1", "y1", "x2", "y2")
    }


def _consensus_matches(
    sample_matches: list[list[dict[str, Any]]],
    *,
    width: int,
    height: int,
    iou_threshold: float = 0.4,
) -> list[dict[str, Any]]:
    """
    複数回のVision検出結果（サンプル）を統合し、安定した検出のみを返す。

    - 同じフレーズかつIoUが閾値以上のボックスを同一クラスタにまとめる
    - 過半数のサンプルに現れたクラスタのみ採用し、座標は中央値を使う
      （1回の検出で座標がぶれても平準化される）
    - どのクラスタも過半数に達しない場合は、検出ゼロを避けるため
      最初のサンプルの結果へフォールバックする
    """
    total = len(sample_matches)
    if total == 0:
        return []
    if total == 1:
        return list(sample_matches[0])

    min_votes = total // 2 + 1
    clusters: list[dict[str, Any]] = []
    for sample_index, matches in enumerate(sample_matches):
        for match in matches:
            if not isinstance(match, dict):
                continue
            raw_box = match.get("box") or {}
            box = _clamp_box(raw_box if isinstance(raw_box, dict) else {}, width, height)
            if box is None:
                continue
            phrase = str(match.get("phrase", "")).strip()
            best_cluster = None
            best_iou = 0.0
            for cluster in clusters:
                if cluster["phrase"] != phrase:
                    continue
                iou = _box_iou(box, cluster["representative"])
                if iou >= iou_threshold and iou > best_iou:
                    best_cluster = cluster
                    best_iou = iou
            if best_cluster is None:
                clusters.append({
                    "phrase": phrase,
                    "boxes": [box],
                    "sample_indexes": {sample_index},
                    "match": dict(match),
                    "representative": box,
                })
            else:
                best_cluster["boxes"].append(box)
                best_cluster["sample_indexes"].add(sample_index)
                best_cluster["representative"] = _median_box(best_cluster["boxes"])

    consensus: list[dict[str, Any]] = []
    for cluster in clusters:
        if len(cluster["sample_indexes"]) < min_votes:
            continue
        merged = dict(cluster["match"])
        merged["box"] = _median_box(cluster["boxes"])
        consensus.append(merged)

    if not consensus:
        return list(sample_matches[0])
    return consensus


@dataclass
class CandidateGuideBox:
    kind: str
    box: dict[str, int]
    score: float


def _box_contains(outer: dict[str, int], inner: dict[str, int], *, tolerance: int = 0) -> bool:
    return (
        outer["x1"] <= inner["x1"] + tolerance
        and outer["y1"] <= inner["y1"] + tolerance
        and outer["x2"] >= inner["x2"] - tolerance
        and outer["y2"] >= inner["y2"] - tolerance
    )


def _candidate_guide_area(box: dict[str, int]) -> int:
    return max(0, box["x2"] - box["x1"]) * max(0, box["y2"] - box["y1"])


def _box_intersection_area(lhs: dict[str, int], rhs: dict[str, int]) -> int:
    ix1 = max(lhs["x1"], rhs["x1"])
    iy1 = max(lhs["y1"], rhs["y1"])
    ix2 = min(lhs["x2"], rhs["x2"])
    iy2 = min(lhs["y2"], rhs["y2"])
    return max(0, ix2 - ix1) * max(0, iy2 - iy1)


def _box_overlap_ratio_to_smaller(lhs: dict[str, int], rhs: dict[str, int]) -> float:
    smaller = min(_candidate_guide_area(lhs), _candidate_guide_area(rhs))
    if smaller <= 0:
        return 0.0
    return _box_intersection_area(lhs, rhs) / float(smaller)


def _candidate_guide_priority(kind: str) -> int:
    return {
        "table": 4,
        "column": 3,
        "block": 2,
        "text": 1,
    }.get(kind, 0)


def _dedupe_candidate_guides(
    guides: list[CandidateGuideBox],
    *,
    max_guides: int,
) -> list[CandidateGuideBox]:
    """Reduce visually noisy duplicate guides while keeping useful structural hints."""
    sorted_guides = sorted(
        guides,
        key=lambda guide: (
            -_candidate_guide_priority(guide.kind),
            -guide.score,
            guide.box["y1"],
            guide.box["x1"],
            _candidate_guide_area(guide.box),
        ),
    )

    selected: list[CandidateGuideBox] = []
    for guide in sorted_guides:
        guide_area = _candidate_guide_area(guide.box)
        if guide_area <= 0:
            continue

        skip = False
        for existing in selected:
            existing_area = _candidate_guide_area(existing.box)
            if existing_area <= 0:
                continue
            iou = _box_iou(guide.box, existing.box)
            smaller_overlap = _box_overlap_ratio_to_smaller(guide.box, existing.box)

            if iou >= 0.72:
                skip = True
                break

            # If a lower-priority candidate is almost entirely inside an existing
            # structural candidate, it adds visual noise more than useful signal.
            if _candidate_guide_priority(guide.kind) <= _candidate_guide_priority(existing.kind):
                if guide.kind == "column" and existing.kind == "table":
                    continue
                if _box_contains(existing.box, guide.box, tolerance=12) and smaller_overlap >= 0.86:
                    skip = True
                    break
                if smaller_overlap >= 0.92 and guide_area <= existing_area * 1.08:
                    skip = True
                    break

            # Text-line hints are useful only when they are not already covered by
            # a visible block/table guide.
            if guide.kind == "text" and existing.kind in {"table", "column", "block"}:
                if smaller_overlap >= 0.70:
                    skip = True
                    break

            # A block that mostly repeats a table guide usually represents the same
            # visual structure; keep the table because its edges are more informative.
            if guide.kind == "block" and existing.kind == "table":
                if smaller_overlap >= 0.70:
                    skip = True
                    break

        if not skip:
            selected.append(guide)
        if len(selected) >= max_guides:
            break

    selected.sort(key=lambda guide: (guide.box["y1"], guide.box["x1"], -_candidate_guide_priority(guide.kind)))
    return selected


def _add_candidate_guide(
    guides: list[CandidateGuideBox],
    *,
    kind: str,
    box: dict[str, Any],
    width: int,
    height: int,
    score: float,
    pad_px: int = 2,
) -> None:
    padded = {
        "x1": int(box.get("x1", 0)) - pad_px,
        "y1": int(box.get("y1", 0)) - pad_px,
        "x2": int(box.get("x2", 0)) + pad_px,
        "y2": int(box.get("y2", 0)) + pad_px,
    }
    clamped = _clamp_box(padded, width, height)
    if clamped is None:
        return
    area = _candidate_guide_area(clamped)
    if area < 40:
        return
    image_area = max(1, width * height)
    if area > image_area * 0.75:
        return

    for existing in guides:
        existing_box = existing.box
        if _box_iou(clamped, existing_box) >= 0.92:
            if score > existing.score:
                existing.kind = kind
                existing.box = clamped
                existing.score = score
            return
        if kind == existing.kind and _box_contains(existing_box, clamped, tolerance=4):
            return
    guides.append(CandidateGuideBox(kind=kind, box=clamped, score=score))


def _detect_candidate_guide_boxes(
    image_path: Path,
    *,
    max_guides: int = 80,
) -> list[CandidateGuideBox]:
    """Detect non-authoritative visual guide boxes for the first Vision pass."""
    try:
        import cv2
        import numpy as np
    except Exception:
        return []

    with Image.open(image_path) as im:
        rgb = im.convert("RGB")
        width, height = rgb.size
        arr = np.array(rgb)

    if width <= 10 or height <= 10:
        return []

    gray = cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY)
    blurred = cv2.GaussianBlur(gray, (3, 3), 0)
    _, dark = cv2.threshold(blurred, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)

    guides: list[CandidateGuideBox] = []
    image_area = max(1, width * height)

    text_kernel_w = max(12, min(35, width // 45))
    text_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (text_kernel_w, 3))
    text_mask = cv2.dilate(dark, text_kernel, iterations=1)
    num_labels, _labels, stats, _centroids = cv2.connectedComponentsWithStats(text_mask, 8)
    text_components: list[tuple[float, dict[str, int]]] = []
    for idx in range(1, num_labels):
        x, y, w, h, area = stats[idx]
        if area < 20 or w < 10 or h < 4:
            continue
        if h > height * 0.12 or w > width * 0.95:
            continue
        aspect = w / max(1, h)
        if aspect < 1.2 and area < 400:
            continue
        score = float(area) + float(w) * 2.0
        text_components.append((score, {"x1": x, "y1": y, "x2": x + w, "y2": y + h}))

    for score, box in sorted(text_components, key=lambda item: item[0], reverse=True)[:50]:
        _add_candidate_guide(
            guides,
            kind="text",
            box=box,
            width=width,
            height=height,
            score=score,
            pad_px=3,
        )

    block_kernel = cv2.getStructuringElement(
        cv2.MORPH_RECT,
        (max(24, min(90, width // 18)), max(10, min(35, height // 45))),
    )
    block_mask = cv2.morphologyEx(dark, cv2.MORPH_CLOSE, block_kernel, iterations=1)
    contours, _ = cv2.findContours(block_mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    block_boxes: list[tuple[float, dict[str, int]]] = []
    for contour in contours:
        x, y, w, h = cv2.boundingRect(contour)
        area = w * h
        if area < image_area * 0.0015:
            continue
        if area > image_area * 0.65 or w < 30 or h < 16:
            continue
        score = float(area) + float(w + h) * 3.0
        block_boxes.append((score, {"x1": x, "y1": y, "x2": x + w, "y2": y + h}))

    for score, box in sorted(block_boxes, key=lambda item: item[0], reverse=True)[:22]:
        _add_candidate_guide(
            guides,
            kind="block",
            box=box,
            width=width,
            height=height,
            score=score,
            pad_px=5,
        )

    horizontal_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (max(30, width // 18), 1))
    vertical_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(25, height // 24)))
    horizontal = cv2.morphologyEx(dark, cv2.MORPH_OPEN, horizontal_kernel, iterations=1)
    vertical = cv2.morphologyEx(dark, cv2.MORPH_OPEN, vertical_kernel, iterations=1)
    table_mask = cv2.bitwise_or(horizontal, vertical)
    table_mask = cv2.dilate(
        table_mask,
        cv2.getStructuringElement(cv2.MORPH_RECT, (7, 7)),
        iterations=2,
    )
    contours, _ = cv2.findContours(table_mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    table_boxes: list[tuple[float, dict[str, int]]] = []
    for contour in contours:
        x, y, w, h = cv2.boundingRect(contour)
        area = w * h
        if area < image_area * 0.002 or w < 80 or h < 35:
            continue
        if area > image_area * 0.70:
            continue
        line_score = float(cv2.countNonZero(table_mask[y : y + h, x : x + w]))
        score = area + line_score * 5.0
        table_boxes.append((score, {"x1": x, "y1": y, "x2": x + w, "y2": y + h}))

    for score, box in sorted(table_boxes, key=lambda item: item[0], reverse=True)[:12]:
        _add_candidate_guide(
            guides,
            kind="table",
            box=box,
            width=width,
            height=height,
            score=score,
            pad_px=6,
        )
        table_width = box["x2"] - box["x1"]
        table_height = box["y2"] - box["y1"]
        if table_width >= 240 and table_height >= 80:
            table_slice = vertical[box["y1"] : box["y2"], box["x1"] : box["x2"]]
            if table_slice.size:
                col_counts = np.count_nonzero(table_slice > 0, axis=0)
                strong_cols = np.where(col_counts >= max(12, int(table_height * 0.35)))[0]
                line_centers: list[int] = []
                if len(strong_cols):
                    groups = np.split(strong_cols, np.where(np.diff(strong_cols) > 2)[0] + 1)
                    for group in groups:
                        if len(group) >= 1:
                            line_centers.append(box["x1"] + int(round(float(group.mean()))))
                boundaries = [box["x1"], box["x2"]]
                for center in line_centers:
                    if box["x1"] + 8 < center < box["x2"] - 8:
                        boundaries.append(center)
                boundaries = sorted(boundaries)
                deduped_boundaries: list[int] = []
                for boundary in boundaries:
                    if not deduped_boundaries or abs(boundary - deduped_boundaries[-1]) >= 10:
                        deduped_boundaries.append(boundary)
                    else:
                        deduped_boundaries[-1] = int(round((deduped_boundaries[-1] + boundary) / 2))
                for left, right in zip(deduped_boundaries, deduped_boundaries[1:]):
                    col_width = right - left
                    if col_width < max(18, int(table_width * 0.012)):
                        continue
                    _add_candidate_guide(
                        guides,
                        kind="column",
                        box={
                            "x1": left,
                            "y1": box["y1"],
                            "x2": right,
                            "y2": box["y2"],
                        },
                        width=width,
                        height=height,
                        score=score + float(table_height * 2 + col_width),
                        pad_px=1,
                    )

    return _dedupe_candidate_guides(guides, max_guides=max_guides)


def _draw_candidate_guide_overlay(
    image_path: Path,
    output_path: Path,
    guide_records: list[dict[str, Any]],
) -> Path:
    """Draw subtle candidate-derived boundary hints on the global ruler/grid image."""
    with Image.open(image_path) as im:
        base = im.convert("RGBA")
    overlay = Image.new("RGBA", base.size, (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay)
    label_font_size = max(18, min(26, base.width // 135))
    try:
        font = ImageFont.truetype("arial.ttf", label_font_size)
    except Exception:
        try:
            font = ImageFont.truetype("DejaVuSans.ttf", label_font_size)
        except Exception:
            font = ImageFont.load_default()

    def dedupe_lines(values: list[int], *, min_gap: int = 14) -> list[int]:
        selected: list[int] = []
        for value in sorted({int(v) for v in values}):
            if not selected or abs(value - selected[-1]) >= min_gap:
                selected.append(value)
        return selected

    x_lines: list[int] = []
    y_lines: list[int] = []
    for record in guide_records:
        kind = str(record.get("kind", ""))
        box = record.get("box", {})
        try:
            x1 = int(box["x1"])
            y1 = int(box["y1"])
            x2 = int(box["x2"])
            y2 = int(box["y2"])
        except Exception:
            continue
        if kind in {"table", "block"}:
            x_lines.extend([x1, x2])
            y_lines.extend([y1, y2])
        elif kind == "column":
            x_lines.extend([x1, x2])
        elif kind == "text":
            y_lines.extend([y1, y2])

    x_lines = [x for x in dedupe_lines(x_lines) if 0 <= x < base.width]
    y_lines = [y for y in dedupe_lines(y_lines) if 0 <= y < base.height]

    band_px = max(42, min(58, base.width // 78))
    label_pad = 2
    for x in x_lines:
        draw.line([(x, 0), (x, base.height - 1)], fill=(255, 128, 0, 64), width=2)
        draw.line([(x, 0), (x, band_px)], fill=(255, 128, 0, 220), width=3)
        draw.line([(x, base.height - band_px), (x, base.height - 1)], fill=(255, 128, 0, 220), width=3)
        if x % 50 != 0:
            label = str(x)
            label_x = min(max(0, x + label_pad), max(0, base.width - 44))
            draw.text((label_x, max(2, band_px // 2 - 4)), label, fill=(185, 78, 0, 240), font=font)

    for y in y_lines:
        draw.line([(0, y), (base.width - 1, y)], fill=(0, 146, 190, 58), width=2)
        draw.line([(0, y), (band_px, y)], fill=(0, 146, 190, 220), width=3)
        draw.line([(base.width - band_px, y), (base.width - 1, y)], fill=(0, 146, 190, 220), width=3)
        if y % 50 != 0:
            label = str(y)
            label_y = min(max(0, y + label_pad), max(0, base.height - 16))
            draw.text((label_pad, label_y), label, fill=(0, 98, 145, 230), font=font)

    return _save_image_as_png(Image.alpha_composite(base, overlay).convert("RGB"), output_path)


def _resolve_display_phrase(
    *,
    match_phrase: str,
    target_phrases: list[str],
    match_index: int,
) -> str:
    """Prefer the user's original request text for annotation labels."""
    phrase = str(match_phrase or "").strip()
    if not target_phrases:
        return phrase

    phrase_norm = phrase.casefold()
    for target in target_phrases:
        if phrase_norm and phrase_norm == target.strip().casefold():
            return target
    for target in target_phrases:
        target_norm = target.strip().casefold()
        if phrase_norm and (phrase_norm in target_norm or target_norm in phrase_norm):
            return target

    if len(target_phrases) == 1:
        return target_phrases[0]
    if 0 <= match_index < len(target_phrases):
        return target_phrases[match_index]
    return phrase or target_phrases[-1]


def _snap_box_to_red_region(
    image_path: Path,
    box: dict[str, int],
    width: int,
    height: int,
) -> dict[str, int]:
    """Refine red object detections to nearby red pixels while preserving coordinates."""
    try:
        import numpy as np
    except Exception:
        return box

    box_w = max(1, box["x2"] - box["x1"])
    box_h = max(1, box["y2"] - box["y1"])
    x_pad = max(80, box_w)
    y_pad = max(50, box_h)
    sx1 = max(0, box["x1"] - x_pad)
    sy1 = max(0, box["y1"] - y_pad)
    sx2 = min(width, box["x2"] + x_pad)
    sy2 = min(height, box["y2"] + y_pad)
    if sx2 <= sx1 or sy2 <= sy1:
        return box

    with Image.open(image_path) as im:
        arr = np.array(im.convert("RGB"))[sy1:sy2, sx1:sx2]
    if arr.size == 0:
        return box
    red_mask = (
        (arr[:, :, 0] > 120)
        & (arr[:, :, 0] > arr[:, :, 1] * 1.45)
        & (arr[:, :, 0] > arr[:, :, 2] * 1.45)
    )
    ys, xs = np.where(red_mask)
    if len(xs) < 20:
        return box
    rx1 = int(xs.min() + sx1)
    ry1 = int(ys.min() + sy1)
    rx2 = int(xs.max() + sx1)
    ry2 = int(ys.max() + sy1)
    refined = {
        "x1": max(0, rx1 - 5),
        "y1": max(0, ry1 - 5),
        "x2": min(width - 1, rx2 + 5),
        "y2": min(height - 1, ry2 + 5),
    }
    return refined if _box_area(refined) >= 25 else box


def _expand_evidence_box_to_nearby_table(
    image_path: Path,
    box: dict[str, int],
    width: int,
    height: int,
) -> dict[str, int]:
    """Expand evidence regions to a nearby table above when the model boxed only a note/summary."""
    try:
        import numpy as np
    except Exception:
        return box

    with Image.open(image_path) as im:
        gray = np.array(im.convert("L"))
    dark = gray < 105
    row_counts = dark.sum(axis=1)
    candidates = [
        y
        for y in range(0, max(0, box["y1"]))
        if row_counts[y] > max(260, width * 0.22)
    ]
    if not candidates:
        return box

    groups: list[list[int]] = []
    for y in candidates:
        if groups and y - groups[-1][-1] <= 8:
            groups[-1].append(y)
        else:
            groups.append([y])
    near_groups = [g for g in groups if g[-1] >= box["y1"] - max(260, height // 3)]
    if not near_groups:
        return box

    table_top = min(g[0] for g in groups)
    table_bottom = max(g[-1] for g in near_groups)
    if table_bottom < box["y1"] - 280:
        return box
    row_slice = dark[table_top : table_bottom + 1, :]
    col_counts = row_slice.sum(axis=0)
    cols = np.where(col_counts > max(10, (table_bottom - table_top + 1) * 0.18))[0]
    if len(cols) == 0:
        return box
    table_x1 = int(cols.min())
    table_x2 = int(cols.max())
    expanded = {
        "x1": max(0, min(box["x1"], table_x1) - 3),
        "y1": max(0, min(box["y1"], table_top) - 3),
        "x2": min(width - 1, max(box["x2"], table_x2) + 3),
        "y2": min(height - 1, box["y2"] + 3),
    }
    if _box_area(expanded) > _box_area(box) * 1.25:
        return expanded
    return box


def _boxes_overlap(box1: dict[str, int], box2: dict[str, int]) -> bool:
    """2つのボックスが重複しているかどうかを判定する。"""
    return not (
        box1["x2"] < box2["x1"] or  # box1が左
        box2["x2"] < box1["x1"] or  # box2が左
        box1["y2"] < box2["y1"] or  # box1が上
        box2["y2"] < box1["y1"]     # box2が上
    )


def _merge_two_boxes(box1: dict[str, int], box2: dict[str, int]) -> dict[str, int]:
    """2つのボックスを包含する最小のボックスを返す。"""
    return {
        "x1": min(box1["x1"], box2["x1"]),
        "y1": min(box1["y1"], box2["y1"]),
        "x2": max(box1["x2"], box2["x2"]),
        "y2": max(box1["y2"], box2["y2"]),
    }


def _merge_overlapping_boxes(
    boxes: list[dict[str, int]],
    annotations: Optional[list[str]] = None,
) -> tuple[list[dict[str, int]], list[str]]:
    """
    重複した枠を包含した一つの大きな枠に統合する。

    Args:
        boxes: バウンディングボックスのリスト
        annotations: 各ボックスに対応する注釈テキストのリスト（None可）

    Returns:
        統合後のボックスリストと注釈リストのタプル
    """
    if not boxes:
        return [], annotations if annotations else []

    # 注釈リストを準備
    anns = list(annotations) if annotations else [""] * len(boxes)
    while len(anns) < len(boxes):
        anns.append("")

    # Union-Findのような手法でクラスタを構築
    n = len(boxes)
    parent = list(range(n))

    def find(x: int) -> int:
        if parent[x] != x:
            parent[x] = find(parent[x])
        return parent[x]

    def union(x: int, y: int) -> None:
        px, py = find(x), find(y)
        if px != py:
            parent[px] = py

    # 重複するボックスをグループ化
    for i in range(n):
        for j in range(i + 1, n):
            if _boxes_overlap(boxes[i], boxes[j]):
                union(i, j)

    # クラスタごとに統合
    clusters: dict[int, list[int]] = {}
    for i in range(n):
        root = find(i)
        if root not in clusters:
            clusters[root] = []
        clusters[root].append(i)

    # 各クラスタを統合
    merged_boxes: list[dict[str, int]] = []
    merged_annotations: list[str] = []
    for indices in clusters.values():
        # ボックスを統合
        merged = boxes[indices[0]]
        for idx in indices[1:]:
            merged = _merge_two_boxes(merged, boxes[idx])
        merged_boxes.append(merged)
        # 注釈を結合（重複を除去）
        unique_anns = []
        seen = set()
        for idx in indices:
            ann = anns[idx]
            if ann and ann not in seen:
                unique_anns.append(ann)
                seen.add(ann)
        merged_annotations.append("\n".join(unique_anns) if unique_anns else "")

    return merged_boxes, merged_annotations


class CropInfo(BaseModel):
    """トリミング情報を保持するクラス。元画像座標とトリミング画像座標の変換に使用。"""
    crop_x1: int = Field(..., description="トリミング領域の左上X座標（元画像基準）")
    crop_y1: int = Field(..., description="トリミング領域の左上Y座標（元画像基準）")
    crop_x2: int = Field(..., description="トリミング領域の右下X座標（元画像基準）")
    crop_y2: int = Field(..., description="トリミング領域の右下Y座標（元画像基準）")
    original_width: int = Field(..., description="元画像の幅")
    original_height: int = Field(..., description="元画像の高さ")

    def to_cropped_coords(self, box: dict[str, int]) -> dict[str, int]:
        """元画像座標をトリミング画像座標に変換する。"""
        return {
            "x1": box["x1"] - self.crop_x1,
            "y1": box["y1"] - self.crop_y1,
            "x2": box["x2"] - self.crop_x1,
            "y2": box["y2"] - self.crop_y1,
        }

    def to_original_coords(self, box: dict[str, int]) -> dict[str, int]:
        """トリミング画像座標を元画像座標に変換する。"""
        return {
            "x1": box["x1"] + self.crop_x1,
            "y1": box["y1"] + self.crop_y1,
            "x2": box["x2"] + self.crop_x1,
            "y2": box["y2"] + self.crop_y1,
        }


def _crop_image_to_boxes(
    image_path: Path,
    boxes: list[dict[str, int]],
    output_path: Path,
    *,
    margin_px: int = 100,
    snap_to_grid: int = 50,
) -> tuple[Path, CropInfo]:
    """
    バウンディングボックスを含む領域で画像をトリミングする。

    Args:
        image_path: 元画像パス
        boxes: バウンディングボックスのリスト [{"x1": int, "y1": int, "x2": int, "y2": int}, ...]
        output_path: トリミング画像の出力パス
        margin_px: トリミング領域のマージン（px）
        snap_to_grid: トリミング座標をこの単位にスナップする（50px単位など）

    Returns:
        tuple[Path, CropInfo]: トリミング画像のパスとトリミング情報
    """
    im = Image.open(image_path).convert("RGB")
    width, height = im.size

    if not boxes:
        # ボックスがない場合は元画像をそのまま保存
        im.save(output_path, format="PNG")
        return output_path, CropInfo(
            crop_x1=0, crop_y1=0, crop_x2=width, crop_y2=height,
            original_width=width, original_height=height,
        )

    # すべてのボックスを含む最小外接矩形を計算
    min_x1 = min(b["x1"] for b in boxes)
    min_y1 = min(b["y1"] for b in boxes)
    max_x2 = max(b["x2"] for b in boxes)
    max_y2 = max(b["y2"] for b in boxes)

    # マージンを追加
    crop_x1 = min_x1 - margin_px
    crop_y1 = min_y1 - margin_px
    crop_x2 = max_x2 + margin_px
    crop_y2 = max_y2 + margin_px

    # グリッドにスナップ（50px単位に切り捨て/切り上げ）
    if snap_to_grid > 0:
        crop_x1 = (crop_x1 // snap_to_grid) * snap_to_grid
        crop_y1 = (crop_y1 // snap_to_grid) * snap_to_grid
        crop_x2 = ((crop_x2 + snap_to_grid - 1) // snap_to_grid) * snap_to_grid
        crop_y2 = ((crop_y2 + snap_to_grid - 1) // snap_to_grid) * snap_to_grid

    # 画像範囲内にクランプ
    crop_x1 = max(0, crop_x1)
    crop_y1 = max(0, crop_y1)
    crop_x2 = min(width, crop_x2)
    crop_y2 = min(height, crop_y2)

    # トリミング
    cropped_im = im.crop((crop_x1, crop_y1, crop_x2, crop_y2))
    cropped_im.save(output_path, format="PNG")

    crop_info = CropInfo(
        crop_x1=crop_x1, crop_y1=crop_y1, crop_x2=crop_x2, crop_y2=crop_y2,
        original_width=width, original_height=height,
    )

    return output_path, crop_info


# バウンディングボックス用の色パレット（判別しやすい色）
BOX_COLOR_PALETTE = [
    (255, 0, 0),      # 赤
    (0, 0, 255),      # 青
    (0, 128, 0),      # 緑
    (255, 165, 0),    # オレンジ
    (128, 0, 128),    # 紫
    (0, 128, 128),    # ティール
    (255, 0, 255),    # マゼンタ
    (139, 69, 19),    # 茶
    (255, 215, 0),    # ゴールド
    (0, 191, 255),    # ディープスカイブルー
]


def _draw_red_boxes_on_image(
    image_path: Path,
    boxes: Iterable[dict[str, int]],
    *,
    stroke_width: int = 6,
    padding_px: int = 6,
    annotations: Optional[list[str]] = None,
    show_box_index: bool = True,
) -> Image.Image:
    """
    画像にバウンディングボックスと注釈を描画する。
    各ボックスは判別しやすいよう異なる色で描画される。

    Args:
        image_path: 画像パス
        boxes: バウンディングボックスのリスト [{"x1": int, "y1": int, "x2": int, "y2": int}, ...]
        stroke_width: 枠線の太さ
        padding_px: パディング（px）
        annotations: 各BBに対応する注釈テキストのリスト（Noneの場合は注釈なし）
        show_box_index: 各ボックスの左上にインデックス番号を表示するか（デフォルトTrue）
    """
    im = Image.open(image_path).convert("RGB")
    draw = ImageDraw.Draw(im)
    
    # フォントの準備（日本語対応）
    font_size = 24  # 1.5倍のサイズ（16 * 1.5 = 24）
    font = None
    # Windows環境での日本語フォントを優先的に試す
    japanese_fonts = [
        ("C:/Windows/Fonts/msgothic.ttc", 0),  # MSゴシック（TTC、インデックス0）
        ("C:/Windows/Fonts/meiryo.ttc", 0),    # メイリオ（TTC、インデックス0）
        ("C:/Windows/Fonts/msmincho.ttc", 0),  # MS明朝（TTC、インデックス0）
        ("C:/Windows/Fonts/msgothic.ttf", None),  # MSゴシック（TTF版）
        ("C:/Windows/Fonts/meiryo.ttf", None),    # メイリオ（TTF版）
    ]
    for font_path, font_index in japanese_fonts:
        try:
            if font_index is not None:
                # TTCファイルの場合はインデックスを指定
                font = ImageFont.truetype(font_path, font_size, index=font_index)
            else:
                font = ImageFont.truetype(font_path, font_size)
            break
        except Exception:
            continue
    
    # 日本語フォントが見つからない場合は英語フォントを試す
    if font is None:
        try:
            font = ImageFont.truetype("arial.ttf", font_size)
        except Exception:
            try:
                font = ImageFont.truetype("DejaVuSans.ttf", font_size)
            except Exception:
                font = ImageFont.load_default()
    
    boxes_list = list(boxes)
    annotations_list = annotations if annotations else [None] * len(boxes_list)

    # box index用の小さいフォント
    index_font_size = 20
    index_font = None
    for font_path, font_index in japanese_fonts:
        try:
            if font_index is not None:
                index_font = ImageFont.truetype(font_path, index_font_size, index=font_index)
            else:
                index_font = ImageFont.truetype(font_path, index_font_size)
            break
        except Exception:
            continue
    if index_font is None:
        try:
            index_font = ImageFont.truetype("arial.ttf", index_font_size)
        except Exception:
            try:
                index_font = ImageFont.truetype("DejaVuSans.ttf", index_font_size)
            except Exception:
                index_font = ImageFont.load_default()

    for idx, b in enumerate(boxes_list):
        # 各boxに異なる色を使用（パレットを循環）
        box_color = BOX_COLOR_PALETTE[idx % len(BOX_COLOR_PALETTE)]
        box_color_with_alpha = (*box_color, 255)

        x1 = max(0, b["x1"] - padding_px)
        y1 = max(0, b["y1"] - padding_px)
        x2 = min(im.width - 1, b["x2"] + padding_px)
        y2 = min(im.height - 1, b["y2"] + padding_px)
        # Pillowのrectangleはoutlineのwidth指定が使える
        draw.rectangle([x1, y1, x2, y2], outline=box_color, width=stroke_width)

        # box indexを枠外へ逃がして対象文字を隠さない
        if show_box_index:
            index_text = f"[{idx}]"
            index_x = max(0, x1 - 2)
            index_y = max(0, y1 - index_font_size - 10)
            if index_y <= 0:
                index_y = min(im.height - index_font_size - 8, y2 + 6)

            # indexラベルのサイズを計算
            try:
                idx_bbox = draw.textbbox((index_x, index_y), index_text, font=index_font)
                idx_width = idx_bbox[2] - idx_bbox[0]
                idx_height = idx_bbox[3] - idx_bbox[1]
            except AttributeError:
                idx_width, idx_height = draw.textsize(index_text, font=index_font)

            # 背景を描画（半透明の白背景）
            idx_bg_padding = 3
            idx_bg_x1 = index_x - idx_bg_padding
            idx_bg_y1 = index_y - idx_bg_padding
            idx_bg_x2 = index_x + idx_width + idx_bg_padding
            idx_bg_y2 = index_y + idx_height + idx_bg_padding

            # 半透明の背景を描画
            overlay = Image.new("RGBA", im.size, (0, 0, 0, 0))
            overlay_draw = ImageDraw.Draw(overlay)
            overlay_draw.rectangle(
                [idx_bg_x1, idx_bg_y1, idx_bg_x2, idx_bg_y2],
                fill=(255, 255, 255, 220),
                outline=box_color_with_alpha,
                width=2,
            )
            im = Image.alpha_composite(im.convert("RGBA"), overlay).convert("RGB")
            draw = ImageDraw.Draw(im)

            # indexテキストを描画
            draw.text((index_x, index_y), index_text, fill=box_color, font=index_font)

        # 注釈テキストを描画
        if idx < len(annotations_list) and annotations_list[idx]:
            annotation_text = annotations_list[idx]
            # 注釈の位置：BBの左上の少し上（上にスペースがない場合はBBの内側）
            text_x = x1
            text_y = max(0, y1 - 35)  # BBの上35px（フォントサイズが大きくなったので調整）

            # 改行で分割
            lines = annotation_text.split('\n')
            line_height = 27  # 行の高さ（px、フォントサイズ24に合わせて1.5倍）

            # 各行の幅と高さを計算
            max_text_width = 0
            total_text_height = len(lines) * line_height

            for line in lines:
                try:
                    bbox = draw.textbbox((text_x, text_y), line, font=font)
                    line_width = bbox[2] - bbox[0]
                except AttributeError:
                    # textbboxが使えない場合はtextsizeを使用（古いPillow）
                    line_width, _ = draw.textsize(line, font=font)
                max_text_width = max(max_text_width, line_width)

            # 背景を描画（半透明の白背景）
            bg_padding = 4
            bg_x1 = text_x - bg_padding
            bg_y1 = text_y - bg_padding
            bg_x2 = text_x + max_text_width + bg_padding
            bg_y2 = text_y + total_text_height + bg_padding

            # 背景が画像外に出ないように調整
            bg_x1 = max(0, bg_x1)
            bg_y1 = max(0, bg_y1)
            bg_x2 = min(im.width - 1, bg_x2)
            bg_y2 = min(im.height - 1, bg_y2)

            # 半透明の背景を描画（RGBAモードで描画してから合成）
            overlay = Image.new("RGBA", im.size, (0, 0, 0, 0))
            overlay_draw = ImageDraw.Draw(overlay)
            overlay_draw.rectangle(
                [bg_x1, bg_y1, bg_x2, bg_y2],
                fill=(255, 255, 255, 220),  # 半透明の白
                outline=box_color_with_alpha,  # boxの色に合わせた枠線
                width=2,
            )
            im = Image.alpha_composite(im.convert("RGBA"), overlay).convert("RGB")
            draw = ImageDraw.Draw(im)

            # テキストを各行ごとに描画（boxの色）
            current_y = text_y
            for line in lines:
                if line.strip():  # 空行はスキップ
                    draw.text((text_x, current_y), line, fill=box_color, font=font)
                current_y += line_height

    return im


def _save_image_as_png(im: Image.Image, output_path: Path) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    im.save(output_path, format="PNG")
    return output_path


def _add_pixel_ruler_overlay(
    im: Image.Image,
    *,
    band_px: int = 36,
    tick_step_px: int = 50,
    major_step_px: int = 200,
    grid_step_px: int = 50,
    grid_alpha: int = 40,
    major_grid_alpha: int = 130,
    font_size: int = 16,
    boxes: Optional[list[dict[str, int]]] = None,
) -> Image.Image:
    """
    画像に「ピクセル目盛り（定規）」を重ねる。

    - 画像サイズは変えない（座標系を維持）
    - 上下左右に半透明の帯を敷き、tickとラベルを描く
    - 薄いグリッドも重ねる（座標の“物差し”）
    - boxesが指定された場合、それらを完全に含む200px単位のグリッド線を赤くする
    """
    import math
    
    base = im.convert("RGBA")
    overlay = Image.new("RGBA", base.size, (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay)

    w, h = base.size
    band_px = max(16, int(band_px))
    tick_step_px = max(10, int(tick_step_px))
    major_step_px = max(tick_step_px, int(major_step_px))
    grid_step_px = max(10, int(grid_step_px))
    grid_alpha = max(0, min(255, int(grid_alpha)))
    major_grid_alpha = max(0, min(255, int(major_grid_alpha)))
    font_size = max(10, int(font_size))

    # フォント（Windows想定で Arial を優先し、なければ既定フォント）
    try:
        font = ImageFont.truetype("arial.ttf", font_size)
    except Exception:
        try:
            font = ImageFont.truetype("DejaVuSans.ttf", font_size)
        except Exception:
            font = ImageFont.load_default()
    
    # 大きなフォント（ボックス関連のメモリ用）
    try:
        large_font = ImageFont.truetype("arial.ttf", int(font_size * 1.5))
    except Exception:
        try:
            large_font = ImageFont.truetype("DejaVuSans.ttf", int(font_size * 1.5))
        except Exception:
            large_font = font

    # バウンディングボックス関連のグリッド線を特定
    # - 200px単位の主要グリッド線（赤）: ボックスを含む範囲
    # - 50px単位の境界グリッド線（オレンジ）: ボックスの各辺に最も近い50px単位の線
    highlighted_x_lines: set[int] = set()  # 200px単位（赤）
    highlighted_y_lines: set[int] = set()  # 200px単位（赤）
    boundary_x_lines: set[int] = set()  # 50px単位の境界線（オレンジ）
    boundary_y_lines: set[int] = set()  # 50px単位の境界線（オレンジ）
    if boxes:
        for box in boxes:
            x1 = box.get("x1", 0)
            y1 = box.get("y1", 0)
            x2 = box.get("x2", 0)
            y2 = box.get("y2", 0)
            # ボックスを完全に含む最小の200px単位のグリッド範囲を計算
            x_min = math.floor(x1 / major_step_px) * major_step_px
            x_max = math.ceil(x2 / major_step_px) * major_step_px
            y_min = math.floor(y1 / major_step_px) * major_step_px
            y_max = math.ceil(y2 / major_step_px) * major_step_px
            # 範囲内の200px単位のグリッド線を追加
            for x in range(x_min, x_max + 1, major_step_px):
                if 0 <= x < w:
                    highlighted_x_lines.add(x)
            for y in range(y_min, y_max + 1, major_step_px):
                if 0 <= y < h:
                    highlighted_y_lines.add(y)
            # 50px単位の境界グリッド線を追加（ボックスの各辺に最も近い50px単位の線）
            # 左辺と右辺
            for coord in [x1, x2]:
                snapped = round(coord / tick_step_px) * tick_step_px
                if 0 <= snapped < w:
                    boundary_x_lines.add(snapped)
            # 上辺と下辺
            for coord in [y1, y2]:
                snapped = round(coord / tick_step_px) * tick_step_px
                if 0 <= snapped < h:
                    boundary_y_lines.add(snapped)
        # 200px単位のグリッド線はboundaryから除外（赤で描画するため）
        boundary_x_lines -= highlighted_x_lines
        boundary_y_lines -= highlighted_y_lines

    # 薄いグリッド（内容を隠さないよう薄く）
    for x in range(0, w, grid_step_px):
        a = major_grid_alpha if (x % major_step_px) == 0 else grid_alpha
        draw.line([(x, 0), (x, h - 1)], fill=(0, 0, 0, a), width=1)
    for y in range(0, h, grid_step_px):
        a = major_grid_alpha if (y % major_step_px) == 0 else grid_alpha
        draw.line([(0, y), (w - 1, y)], fill=(0, 0, 0, a), width=1)
    
    # バウンディングボックスを完全に含む200px単位のグリッド線を赤く描画
    for x in highlighted_x_lines:
        draw.line([(x, 0), (x, h - 1)], fill=(255, 0, 0, 200), width=2)
    for y in highlighted_y_lines:
        draw.line([(0, y), (w - 1, y)], fill=(255, 0, 0, 200), width=2)

    # バウンディングボックスの境界に近い50px単位のグリッド線をオレンジで描画
    for x in boundary_x_lines:
        draw.line([(x, 0), (x, h - 1)], fill=(255, 140, 0, 180), width=2)
    for y in boundary_y_lines:
        draw.line([(0, y), (w - 1, y)], fill=(255, 140, 0, 180), width=2)

    # 半透明の帯（上・下・左・右）
    band_fill = (255, 255, 255, 170)
    draw.rectangle([0, 0, w - 1, band_px], fill=band_fill)  # top
    draw.rectangle([0, h - band_px, w - 1, h - 1], fill=band_fill)  # bottom
    draw.rectangle([0, 0, band_px, h - 1], fill=band_fill)  # left
    draw.rectangle([w - band_px, 0, w - 1, h - 1], fill=band_fill)  # right

    # 目盛り（上/下：x、左/右：y）
    for x in range(0, w, tick_step_px):
        is_major = (x % major_step_px) == 0
        is_highlighted = x in highlighted_x_lines
        is_boundary = x in boundary_x_lines
        tick_len = band_px - 6 if is_major else (band_px // 2)
        # 強調された目盛りは長くする
        if is_highlighted or is_boundary:
            tick_len = band_px - 4
        # 色とスタイルを決定
        if is_highlighted:
            tick_color = (255, 0, 0, 255)  # 赤
            tick_width = 3
        elif is_boundary:
            tick_color = (255, 140, 0, 255)  # オレンジ
            tick_width = 2
        elif is_major:
            tick_color = (0, 0, 0, 255)
            tick_width = 2
        else:
            tick_color = (0, 0, 0, 255)
            tick_width = 1
        # top
        y0 = band_px - tick_len
        draw.line([(x, y0), (x, band_px)], fill=tick_color, width=tick_width)
        # bottom
        y1 = h - band_px
        draw.line([(x, y1), (x, y1 + tick_len)], fill=tick_color, width=tick_width)
        # ラベル表示（200px単位 or 境界線）
        if is_major or is_boundary:
            if is_highlighted:
                text_font = large_font
                text_color = (255, 0, 0, 255)
            elif is_boundary:
                text_font = font
                text_color = (255, 140, 0, 255)
            else:
                text_font = font
                text_color = (0, 0, 0, 255)
            draw.text((x + 2, 2), str(x), fill=text_color, font=text_font)
            draw.text((x + 2, h - band_px + 2), str(x), fill=text_color, font=text_font)

    for y in range(0, h, tick_step_px):
        is_major = (y % major_step_px) == 0
        is_highlighted = y in highlighted_y_lines
        is_boundary = y in boundary_y_lines
        tick_len = band_px - 6 if is_major else (band_px // 2)
        # 強調された目盛りは長くする
        if is_highlighted or is_boundary:
            tick_len = band_px - 4
        # 色とスタイルを決定
        if is_highlighted:
            tick_color = (255, 0, 0, 255)  # 赤
            tick_width = 3
        elif is_boundary:
            tick_color = (255, 140, 0, 255)  # オレンジ
            tick_width = 2
        elif is_major:
            tick_color = (0, 0, 0, 255)
            tick_width = 2
        else:
            tick_color = (0, 0, 0, 255)
            tick_width = 1
        # left
        x0 = band_px - tick_len
        draw.line([(x0, y), (band_px, y)], fill=tick_color, width=tick_width)
        # right
        x1 = w - band_px
        draw.line([(x1, y), (x1 + tick_len, y)], fill=tick_color, width=tick_width)
        # ラベル表示（200px単位 or 境界線）
        if is_major or is_boundary:
            if is_highlighted:
                text_font = large_font
                text_color = (255, 0, 0, 255)
            elif is_boundary:
                text_font = font
                text_color = (255, 140, 0, 255)
            else:
                text_font = font
                text_color = (0, 0, 0, 255)
            draw.text((2, y + 2), str(y), fill=text_color, font=text_font)
            draw.text((w - band_px + 2, y + 2), str(y), fill=text_color, font=text_font)

    # 原点ラベル
    draw.text((2, 2), "0,0", fill=(200, 0, 0, 255), font=font)
    draw.text((w - band_px + 2, h - band_px + 2), f"{w-1},{h-1}", fill=(200, 0, 0, 255), font=font)

    return Image.alpha_composite(base, overlay).convert("RGB")


def _save_ruler_image(
    *,
    image_path: Path,
    output_path: Path,
    band_px: int = 36,
    tick_step_px: int = 50,
    major_step_px: int = 200,
    grid_step_px: int = 50,
    grid_alpha: int = 40,
    major_grid_alpha: int = 130,
    font_size: int = 16,
    boxes: Optional[list[dict[str, int]]] = None,
) -> Path:
    im = Image.open(image_path).convert("RGB")
    ruled = _add_pixel_ruler_overlay(
        im,
        band_px=band_px,
        tick_step_px=tick_step_px,
        major_step_px=major_step_px,
        grid_step_px=grid_step_px,
        grid_alpha=grid_alpha,
        major_grid_alpha=major_grid_alpha,
        font_size=font_size,
        boxes=boxes,
    )
    return _save_image_as_png(ruled, output_path)


class BoundingBox(BaseModel):
    """画像のピクセル座標（左上原点）。"""

    x1: int = Field(..., description="left (px)")
    y1: int = Field(..., description="top (px)")
    x2: int = Field(..., description="right (px)")
    y2: int = Field(..., description="bottom (px)")


class AnnotationInfo(BaseModel):
    """アノテーション情報（Excelテキスト挿入用）。"""
    phrase: str = Field(..., description="検出した文言")
    reason: str = Field("", description="根拠")
    box: BoundingBox = Field(..., description="バウンディングボックス")


class AnnotationResult(BaseModel):
    """annotate_image_with_llm_red_boxes の戻り値。"""
    image_path: Path = Field(..., description="処理後の画像パス（赤枠付き）")
    original_image_path: Optional[Path] = Field(None, description="元画像パス（赤枠なし）")
    annotations: list[AnnotationInfo] = Field(default_factory=list, description="アノテーション情報のリスト")
    image_width: int = Field(0, description="画像の幅（px）")
    image_height: int = Field(0, description="画像の高さ（px）")
    model_config = ConfigDict(arbitrary_types_allowed=True)


class PhraseMatch(BaseModel):
    phrase: str = Field(..., description="検出した文言（target_phrasesのうち最も近いもの）")
    box: BoundingBox
    reason: str = Field("", description="根拠（任意）")
    evidence_role: str = Field("", description="direct_value, source, result, context, or combined")
    confidence: str = Field("", description="high, medium, or low")


class FindPhraseBoundingBoxesOutput(BaseModel):
    contains: bool
    matches: list[PhraseMatch] = Field(default_factory=list)


class BoxAdjustment(BaseModel):
    """各バウンディングボックスの相対調整（50px単位）

    調整量は各辺の移動方向を表す:
    - 正の値: 座標が増加する方向（右/下）に移動
    - 負の値: 座標が減少する方向（左/上）に移動

    枠を広げる場合:
    - 左に広げる → dx1を負に (例: dx1=-50)
    - 右に広げる → dx2を正に (例: dx2=50)
    - 上に広げる → dy1を負に (例: dy1=-50)
    - 下に広げる → dy2を正に (例: dy2=50)

    枠を縮める場合:
    - 左辺を右に → dx1を正に (例: dx1=50)
    - 右辺を左に → dx2を負に (例: dx2=-50)
    - 上辺を下に → dy1を正に (例: dy1=50)
    - 下辺を上に → dy2を負に (例: dy2=-50)

    削除する場合:
    - delete=True にすると、このボックスは削除される
    """
    box_index: int  # どのBBを調整するか（0から始まるインデックス）
    dx1: int = 0  # 左辺の移動量（正=右へ、負=左へ）
    dy1: int = 0  # 上辺の移動量（正=下へ、負=上へ）
    dx2: int = 0  # 右辺の移動量（正=右へ、負=左へ）
    dy2: int = 0  # 下辺の移動量（正=下へ、負=上へ）
    delete: bool = False  # このボックスを削除するか


class NewBox(BaseModel):
    """新しく追加するバウンディングボックス（50px単位）"""
    x1: int  # 左端（px）
    y1: int  # 上端（px）
    x2: int  # 右端（px）
    y2: int  # 下端（px）
    phrase: str = ""  # この枠が囲む対象のフレーズ


class VerifyBoxesOutput(BaseModel):
    ok: bool
    adjustments: list[BoxAdjustment] = Field(default_factory=list)
    new_boxes: list[NewBox] = Field(default_factory=list)  # 新規追加するボックス


def _invoke_structured_output(llm: Any, schema: Any, messages: list[Any]) -> Any:
    """
    LangChainの structured output を使ってschemaに沿った出力を得る。
    実装差異（schemaを位置引数/kwで渡す等）を吸収する。
    """
    try:
        return invoke_structured_with_trace(llm, schema, messages, trace_name=getattr(schema, "__name__", "structured_output"))
    except Exception as e:
        raise RuntimeError("structured output の初期化に失敗しました") from e


# ---------------------------------------------------------------------------
# Agent-based annotation: ツール定義 + create_agent
# ---------------------------------------------------------------------------

def _build_annotation_agent_tools(
    *,
    image_path: Path,
    output_dir: Path,
    stroke_width: int = 6,
    padding_px: int = 6,
    crop_for_verification: bool = True,
    crop_margin_px: int = 100,
    merge_overlapping: bool = False,
):
    """
    annotate_image_with_llm_red_boxes 用のエージェントツールを構築する。

    ツール間で共有する可変状態を closure 内に保持し、
    エージェントが自律的にバウンディングボックスの検出→描画→検証→調整→完了を行えるようにする。
    """
    from langchain_core.tools import tool

    # --- closure 内の共有状態 ---
    with Image.open(image_path) as _im:
        _width, _height = _im.size

    _state: dict[str, Any] = {
        "current_boxes": [],          # 現在のバウンディングボックス (検証画像座標)
        "current_annotations": [],    # 各ボックスに対応する注釈テキスト
        "crop_info": None,            # CropInfo (トリミング情報)
        "iteration": 0,              # 現在のイテレーション
        "finalized": False,          # 完了フラグ
        "verification_image_path": image_path,
        "verification_ruler_path": None,
        "verification_width": _width,
        "verification_height": _height,
    }

    # 定規付き元画像を準備
    ruler_original_path = output_dir / f"{image_path.stem}__ruler.png"
    _save_ruler_image(image_path=image_path, output_path=ruler_original_path)

    @tool
    def detect_phrases(target_phrases: list[str]) -> str:
        """画像内の対象フレーズを検出するための定規付き画像情報を返す。
        最初に必ずこのツールを呼んでください。
        返されたdata URLの画像を確認し、対象フレーズの位置を特定してください。

        Args:
            target_phrases: 検出対象のフレーズリスト
        """
        data_url = _encode_image_as_data_url(ruler_original_path)

        return json.dumps({
            "status": "image_ready",
            "image_data_url": data_url,
            "image_width": _width,
            "image_height": _height,
            "instruction": (
                "この定規付き画像を確認し、対象フレーズの位置を50px単位のピクセル座標で特定してください。"
                "座標は画像のピクセル座標（左上原点）です。"
                "定規の目盛りとグリッド線を参考にしてください（200pxごとに数値ラベル、50px間隔のグリッド）。"
                "特定できたら draw_and_verify ツールを呼んで赤枠を描画・検証してください。"
                "対象フレーズが画像内に見つからない場合はその旨を回答してください。"
            ),
        }, ensure_ascii=False)

    @tool
    def draw_and_verify(
        boxes_json: str,
        annotations_json: str,
        target_phrases: list[str],
    ) -> str:
        """バウンディングボックスを描画し、定規付き検証画像を生成する。
        結果画像のdata URLが返されるので、赤枠が正しいか確認してください。

        Args:
            boxes_json: ボックス座標のJSON配列。例: [{"x1":100,"y1":200,"x2":300,"y2":400}]
            annotations_json: 各ボックスの注釈テキストのJSON配列。例: ["フレーズ1","フレーズ2"]
            target_phrases: 検出対象のフレーズリスト
        """
        try:
            boxes_input = json.loads(boxes_json)
        except json.JSONDecodeError as e:
            return json.dumps({"error": f"boxes_json のパースに失敗: {e}"}, ensure_ascii=False)
        try:
            annotations_input = json.loads(annotations_json)
        except json.JSONDecodeError as e:
            return json.dumps({"error": f"annotations_json のパースに失敗: {e}"}, ensure_ascii=False)

        # clamp & validate
        valid_boxes = []
        valid_annotations = []
        for i, b in enumerate(boxes_input):
            clamped = _clamp_box(b, _width, _height)
            if clamped is not None:
                valid_boxes.append(clamped)
                ann = annotations_input[i] if i < len(annotations_input) else ""
                valid_annotations.append(ann)

        if not valid_boxes:
            return json.dumps({"error": "有効なボックスがありません。座標を確認してください。"}, ensure_ascii=False)

        # 重複統合
        if merge_overlapping:
            valid_boxes, valid_annotations = _merge_overlapping_boxes(valid_boxes, valid_annotations)

        # トリミング処理
        crop_info: Optional[CropInfo] = None
        verification_image_path = image_path
        if crop_for_verification:
            cropped_path = output_dir / f"{image_path.stem}__cropped.png"
            cropped_path, crop_info = _crop_image_to_boxes(
                image_path=image_path,
                boxes=valid_boxes,
                output_path=cropped_path,
                margin_px=crop_margin_px,
                snap_to_grid=50,
            )
            verification_image_path = cropped_path
            _state["crop_info"] = crop_info
            v_width = crop_info.crop_x2 - crop_info.crop_x1
            v_height = crop_info.crop_y2 - crop_info.crop_y1
            current_boxes = [crop_info.to_cropped_coords(b) for b in valid_boxes]
        else:
            v_width = _width
            v_height = _height
            current_boxes = valid_boxes

        _state["current_boxes"] = current_boxes
        _state["current_annotations"] = valid_annotations
        _state["verification_image_path"] = verification_image_path
        _state["verification_width"] = v_width
        _state["verification_height"] = v_height
        _state["iteration"] += 1
        iteration = _state["iteration"]

        # 赤枠を描画
        iter_path = output_dir / f"{image_path.stem}__boxed_iter{iteration:02}.png"
        boxed_im = _draw_red_boxes_on_image(
            verification_image_path,
            current_boxes,
            stroke_width=stroke_width,
            padding_px=padding_px,
            annotations=None,
        )
        _save_image_as_png(boxed_im, iter_path)

        # 定規付き検証画像を生成
        iter_ruler_path = output_dir / f"{image_path.stem}__boxed_iter{iteration:02}__ruler.png"
        _save_ruler_image(
            image_path=iter_path,
            output_path=iter_ruler_path,
            boxes=current_boxes if iteration > 1 else None,
        )

        # 検証用の定規付き元画像
        if crop_info:
            cropped_ruler_path = output_dir / f"{image_path.stem}__cropped__ruler.png"
            _save_ruler_image(image_path=verification_image_path, output_path=cropped_ruler_path)
            _state["verification_ruler_path"] = cropped_ruler_path
        else:
            _state["verification_ruler_path"] = ruler_original_path

        # 結果をdata URLで返す（エージェントが Vision で確認できるように）
        boxed_data_url = _encode_image_as_data_url(iter_ruler_path)
        original_data_url = _encode_image_as_data_url(_state["verification_ruler_path"])

        boxes_info = []
        for i, box in enumerate(current_boxes):
            boxes_info.append(f"  box_index={i}: x1={box['x1']}, y1={box['y1']}, x2={box['x2']}, y2={box['y2']}")

        return json.dumps({
            "status": "drawn",
            "iteration": iteration,
            "boxes": current_boxes,
            "boxes_info": "\n".join(boxes_info),
            "original_image_data_url": original_data_url,
            "boxed_image_data_url": boxed_data_url,
            "verification_width": v_width,
            "verification_height": v_height,
            "instruction": (
                "赤枠付き画像（boxed_image_data_url）と元画像（original_image_data_url）を比較し、"
                "対象フレーズが正しく枠で囲まれているか確認してください。\n"
                "- 正しければ finalize ツールを呼んでください。\n"
                "- 修正が必要なら adjust_boxes ツールで調整してください。"
            ),
        }, ensure_ascii=False)

    @tool
    def adjust_boxes(
        adjustments_json: str,
        new_boxes_json: str,
        target_phrases: list[str],
    ) -> str:
        """バウンディングボックスを調整し、再描画して検証画像を返す。

        Args:
            adjustments_json: 調整のJSON配列。例: [{"box_index":0,"dx1":-50,"dy1":0,"dx2":50,"dy2":0,"delete":false}]
            new_boxes_json: 新規追加ボックスのJSON配列。例: [{"x1":100,"y1":200,"x2":300,"y2":400,"phrase":"追加フレーズ"}]
            target_phrases: 検出対象のフレーズリスト
        """
        try:
            adjustments = json.loads(adjustments_json)
        except json.JSONDecodeError as e:
            return json.dumps({"error": f"adjustments_json のパースに失敗: {e}"}, ensure_ascii=False)
        try:
            new_boxes_to_add = json.loads(new_boxes_json)
        except json.JSONDecodeError as e:
            return json.dumps({"error": f"new_boxes_json のパースに失敗: {e}"}, ensure_ascii=False)

        current_boxes = list(_state["current_boxes"])
        current_annotations = list(_state["current_annotations"])
        v_width = _state["verification_width"]
        v_height = _state["verification_height"]

        # 削除対象のインデックスを収集
        delete_indices: set[int] = set()
        for adj in adjustments:
            box_idx = adj.get("box_index", -1)
            if adj.get("delete", False) and 0 <= box_idx < len(current_boxes):
                delete_indices.add(box_idx)

        # 調整を適用（削除対象以外）
        for adj in adjustments:
            box_idx = adj.get("box_index", -1)
            if box_idx in delete_indices:
                continue
            if 0 <= box_idx < len(current_boxes):
                dx1 = adj.get("dx1", 0)
                dy1 = adj.get("dy1", 0)
                dx2 = adj.get("dx2", 0)
                dy2 = adj.get("dy2", 0)
                old_box = current_boxes[box_idx]
                adjusted_box = {
                    "x1": old_box["x1"] + dx1,
                    "y1": old_box["y1"] + dy1,
                    "x2": old_box["x2"] + dx2,
                    "y2": old_box["y2"] + dy2,
                }
                clamped = _clamp_box(adjusted_box, v_width, v_height)
                if clamped is not None:
                    current_boxes[box_idx] = clamped

        # 削除処理（インデックス降順）
        for idx in sorted(delete_indices, reverse=True):
            del current_boxes[idx]
            if idx < len(current_annotations):
                del current_annotations[idx]

        # 新規ボックスの追加
        for new_box in new_boxes_to_add:
            if isinstance(new_box, dict):
                box_coords = {
                    "x1": new_box.get("x1", 0),
                    "y1": new_box.get("y1", 0),
                    "x2": new_box.get("x2", 0),
                    "y2": new_box.get("y2", 0),
                }
                clamped = _clamp_box(box_coords, v_width, v_height)
                if clamped is not None:
                    current_boxes.append(clamped)
                    current_annotations.append(new_box.get("phrase", ""))

        _state["current_boxes"] = current_boxes
        _state["current_annotations"] = current_annotations
        _state["iteration"] += 1
        iteration = _state["iteration"]

        verification_image_path = _state["verification_image_path"]

        # 再描画
        iter_path = output_dir / f"{image_path.stem}__boxed_iter{iteration:02}.png"
        boxed_im = _draw_red_boxes_on_image(
            verification_image_path,
            current_boxes,
            stroke_width=stroke_width,
            padding_px=padding_px,
            annotations=None,
        )
        _save_image_as_png(boxed_im, iter_path)

        iter_ruler_path = output_dir / f"{image_path.stem}__boxed_iter{iteration:02}__ruler.png"
        _save_ruler_image(
            image_path=iter_path,
            output_path=iter_ruler_path,
            boxes=current_boxes,
        )

        boxed_data_url = _encode_image_as_data_url(iter_ruler_path)
        original_data_url = _encode_image_as_data_url(_state["verification_ruler_path"])

        boxes_info = []
        for i, box in enumerate(current_boxes):
            boxes_info.append(f"  box_index={i}: x1={box['x1']}, y1={box['y1']}, x2={box['x2']}, y2={box['y2']}")

        return json.dumps({
            "status": "adjusted",
            "iteration": iteration,
            "boxes": current_boxes,
            "boxes_info": "\n".join(boxes_info),
            "original_image_data_url": original_data_url,
            "boxed_image_data_url": boxed_data_url,
            "verification_width": v_width,
            "verification_height": v_height,
            "instruction": (
                "調整後の赤枠付き画像を確認してください。\n"
                "- 正しければ finalize ツールを呼んでください。\n"
                "- さらに修正が必要なら adjust_boxes ツールで再度調整してください。"
            ),
        }, ensure_ascii=False)

    @tool
    def finalize() -> str:
        """バウンディングボックスが正しいと判断した場合に呼ぶ。最終画像を生成して完了する。"""
        current_boxes = _state["current_boxes"]
        current_annotations = _state["current_annotations"]
        crop_info = _state["crop_info"]

        # トリミング座標を元画像座標に変換
        if crop_info:
            final_boxes = [crop_info.to_original_coords(b) for b in current_boxes]
        else:
            final_boxes = current_boxes

        # 最終画像を描画
        final_path = output_dir / f"{image_path.stem}__boxed_final.png"
        final_im = _draw_red_boxes_on_image(
            image_path,
            final_boxes,
            stroke_width=stroke_width,
            padding_px=padding_px,
            annotations=None,
        )
        _save_image_as_png(final_im, final_path)

        final_ruler_path = output_dir / f"{image_path.stem}__boxed_final__ruler.png"
        _save_ruler_image(image_path=final_path, output_path=final_ruler_path, boxes=final_boxes)

        _state["finalized"] = True

        # アノテーション情報を構築
        result_annotations = []
        for j, box in enumerate(final_boxes):
            annotation_text = current_annotations[j] if j < len(current_annotations) else ""
            parts = annotation_text.split('\n', 1)
            phrase = parts[0] if parts else ""
            reason = parts[1].strip("()") if len(parts) > 1 else ""
            result_annotations.append({
                "phrase": phrase,
                "reason": reason,
                "box": box,
            })

        return json.dumps({
            "status": "finalized",
            "final_image_path": str(final_path),
            "final_boxes": final_boxes,
            "annotations": result_annotations,
            "image_width": _width,
            "image_height": _height,
        }, ensure_ascii=False)

    return [detect_phrases, draw_and_verify, adjust_boxes, finalize], _state


def _annotate_image_with_interactive_agent(
    *,
    llm: Any,
    image_path: Path,
    target_phrases: list[str],
    output_dir: Path,
    stroke_width: int = 6,
    padding_px: int = 6,
    embed_text_in_image: bool = False,
    crop_for_verification: bool = True,
    crop_margin_px: int = 100,
    merge_overlapping: bool = False,
) -> AnnotationResult:
    """
    create_agent を使ったエージェントベースのアノテーション（代替フロー）。

    NOTE: 現行の既定フローは後方で定義される _annotate_image_with_agent
    （Vision直接検出）。この関数は同名でシャドーイングされ事実上デッドコード
    になっていたため、明示的に別名へ変更して残している。

    エージェントが会話履歴を保持しながら、自律的に以下のフローを実行する:
    1) detect_phrases ツールで対象フレーズの位置を取得
    2) draw_and_verify ツールで赤枠を描画し、検証画像を確認
    3) 正しければ finalize、修正が必要なら adjust_boxes → 再確認
    4) エージェントが完了と判断するまでループ
    """
    from langchain.agents import create_agent

    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    with Image.open(image_path) as im:
        width, height = im.size

    tools, agent_state = _build_annotation_agent_tools(
        image_path=image_path,
        output_dir=output_dir,
        stroke_width=stroke_width,
        padding_px=padding_px,
        crop_for_verification=crop_for_verification,
        crop_margin_px=crop_margin_px,
        merge_overlapping=merge_overlapping,
    )

    phrases_str = "\n".join([f"- {p}" for p in target_phrases])

    system_prompt = f"""あなたは画像内の特定のフレーズを検出し、バウンディングボックスで囲むタスクを行うエージェントです。

# 作業手順
1. detect_phrases ツールを使って、画像内の対象フレーズの位置を検出してください。
2. 検出結果に基づき、draw_and_verify ツールでバウンディングボックスを描画してください。
3. 返された検証画像を確認し、赤枠が正しいか判断してください。
   - 正しい場合: finalize ツールを呼んで完了してください。
   - 修正が必要な場合: adjust_boxes ツールで座標を調整してください。
4. 調整後は再度検証画像を確認し、満足するまで繰り返してください。

# ルール
- 座標は50px単位で指定してください。
- バウンディングボックスは対象フレーズを適切に囲むようにしてください。
- 余白が少し含まれていても、対象が全て囲まれていれば問題ありません。
- 不要な枠は削除してください。
- 最終的に満足できたら必ず finalize ツールを呼んでください。

# 画像情報
- 画像サイズ: width={width}, height={height}
- 画像には「ピクセル定規」と「薄いグリッド」が重ねられています。
"""

    user_message = f"""以下のフレーズを画像内で検出し、バウンディングボックスで囲んでください。

対象フレーズ:
{phrases_str}

まず detect_phrases ツールで画像を確認してください。"""

    agent = create_agent(
        model=llm,
        tools=tools,
        system_prompt=system_prompt,
    )

    result = agent.invoke({
        "messages": [{"role": "user", "content": user_message}],
    })

    # エージェント結果からアノテーション情報を構築
    if agent_state["finalized"]:
        current_boxes = agent_state["current_boxes"]
        current_annotations = agent_state["current_annotations"]
        crop_info = agent_state["crop_info"]

        if crop_info:
            final_boxes = [crop_info.to_original_coords(b) for b in current_boxes]
        else:
            final_boxes = current_boxes

        final_path = output_dir / f"{image_path.stem}__boxed_final.png"

        result_annotations = []
        for j, box in enumerate(final_boxes):
            annotation_text = current_annotations[j] if j < len(current_annotations) else ""
            parts = annotation_text.split('\n', 1)
            phrase = parts[0] if parts else ""
            reason = parts[1].strip("()") if len(parts) > 1 else ""
            result_annotations.append(AnnotationInfo(
                phrase=phrase,
                reason=reason,
                box=BoundingBox(x1=box["x1"], y1=box["y1"], x2=box["x2"], y2=box["y2"]),
            ))

        if embed_text_in_image and final_boxes:
            final_annotated_path = output_dir / f"{image_path.stem}__boxed_final_annotated.png"
            final_annotations_text = [
                current_annotations[j] if j < len(current_annotations) else ""
                for j in range(len(final_boxes))
            ]
            final_annotated_im = _draw_red_boxes_on_image(
                image_path,
                final_boxes,
                stroke_width=stroke_width,
                padding_px=padding_px,
                annotations=final_annotations_text,
            )
            _save_image_as_png(final_annotated_im, final_annotated_path)
            return AnnotationResult(
                image_path=final_annotated_path,
                original_image_path=image_path,
                annotations=result_annotations,
                image_width=width,
                image_height=height,
            )

        return AnnotationResult(
            image_path=final_path,
            original_image_path=image_path,
            annotations=result_annotations,
            image_width=width,
            image_height=height,
        )

    # finalize されなかった場合（対象なし等）
    return AnnotationResult(
        image_path=image_path,
        original_image_path=image_path,
        annotations=[],
        image_width=width,
        image_height=height,
    )


def llm_verify_boxes_on_annotated_image(
    *,
    llm: Any,
    original_image_path: Path,
    current_boxes: list[dict[str, int]],
    boxed_image_path: Path,
    target_phrases: list[str],
) -> dict[str, Any]:
    """
    original と boxed を比較し、赤枠が適切かをLLM(Vision)で検証する。
    OKなら {"ok": true}、NGなら50px単位の相対調整を返す。
    """
    from langchain_core.messages import HumanMessage

    with Image.open(original_image_path) as im:
        width, height = im.size

    phrases_str = "\n".join([f"- {p}" for p in target_phrases])
    original_url = _encode_image_as_data_url(original_image_path)
    boxed_url = _encode_image_as_data_url(boxed_image_path)

    # 現在のボックス情報をインデックス付きで表示
    boxes_with_index = []
    for i, box in enumerate(current_boxes):
        boxes_with_index.append(f"  box_index={i}: x1={box['x1']}, y1={box['y1']}, x2={box['x2']}, y2={box['y2']}")
    boxes_info = "\n".join(boxes_with_index)

    prompt = f"""
あなたは画像を見て特定の情報が含まれるバウンディングボックスが正しく枠で囲われているかを評価するタスクを行っています。
# 作業ステップ
Step1: 以下の情報が画像内に含まれているか確認してください。
- 対象情報:
{phrases_str}

Step2: Step1で特定した情報が枠に全て囲われているかを評価してください。
※全ての情報が枠に入っていれば、余白が含まれていても厳密に指摘する必要はありません。

Step3: Step2で評価した結果:
- 対象の一部分しか枠で囲えていない箇所は、50px単位で相対的な調整量を指定してください
- 不要な枠がある場合は、その枠をdelete=trueで削除してください
- 対象情報が囲まれていない箇所がある場合は、new_boxesで新しい枠を追加してください

# 対象の画像についての情報
- 画像サイズ: width={width}, height={height}
- 画像には「ピクセル定規」と「薄いグリッド」が重ねられています（上下左右=目盛り、200pxごとに数値ラベル、グリッドは50px間隔）。
- 各ボックスは異なる色で描画され、左上に[0], [1]のようなインデックス番号が表示されています。
- 現在描画されているバウンディングボックス（インデックス付き）:
{boxes_info}

# 出力形式
{{
  "ok": boolean,
  "adjustments": [
    {{
      "box_index": number,  // 調整対象のボックスのインデックス（画像左上の[N]に対応）
      "dx1": number,  // 左辺の移動量（正=右へ、負=左へ）
      "dy1": number,  // 上辺の移動量（正=下へ、負=上へ）
      "dx2": number,  // 右辺の移動量（正=右へ、負=左へ）
      "dy2": number,  // 下辺の移動量（正=下へ、負=上へ）
      "delete": boolean  // このボックスを削除する場合はtrue
    }}
  ],
  "new_boxes": [
    {{
      "x1": number,  // 左端（50px単位）
      "y1": number,  // 上端（50px単位）
      "x2": number,  // 右端（50px単位）
      "y2": number,  // 下端（50px単位）
      "phrase": string  // この枠が囲む対象のフレーズ
    }}
  ]
}}

ルール:
- 十分に正しければ ok=true, adjustments=[], new_boxes=[]
- 不十分なら ok=false とし、必要な操作を指定
- 座標と調整量は必ず50px単位で指定（例: -50, 0, 50, 100, -100 など）
- 修正不要なボックスは adjustments に含めない（調整または削除が必要なボックスのみ列挙）
- ボックスの削除: 不要なボックスはdelete=trueを指定（調整量dx1,dy1,dx2,dy2は0でOK）
- ボックスの追加: 対象情報が囲まれていない箇所はnew_boxesに新しい枠を追加
- 調整の例（枠を広げたい場合）:
  - 左に50px広げたい → dx1=-50（左辺を左へ移動）
  - 右に100px広げたい → dx2=100（右辺を右へ移動）
  - 上に50px広げたい → dy1=-50（上辺を上へ移動）
  - 下に50px広げたい → dy2=50（下辺を下へ移動）
- 調整の例（枠を縮めたい場合）:
  - 左側を50px縮めたい → dx1=50（左辺を右へ移動）
  - 右側を50px縮めたい → dx2=-50（右辺を左へ移動）
- 削除の例:
  - ボックス[2]を削除したい → {{"box_index": 2, "delete": true}}
""".strip()

    msg = HumanMessage(
        content=[
            {"type": "text", "text": prompt},
            {"type": "image_url", "image_url": {"url": original_url, "detail": "original"}},
            {"type": "image_url", "image_url": {"url": boxed_url, "detail": "original"}},
        ]
    )

    out = _invoke_structured_output(llm, VerifyBoxesOutput, [msg])
    if isinstance(out, BaseModel):
        return out.model_dump()
    if isinstance(out, dict):
        return out
    raise ValueError(f"structured output の戻り値が想定外です: type={type(out).__name__}, content={out!r}")


def _apply_one_pass_box_verification(
    *,
    llm: Any,
    image_path: Path,
    output_dir: Path,
    target_phrases: list[str],
    boxes: list[dict[str, int]],
    annotation_texts: list[str],
    width: int,
    height: int,
    stroke_width: int,
    padding_px: int,
) -> tuple[list[dict[str, int]], list[str], dict[str, Any]]:
    """Verify once with Vision and apply the returned box edits at most once."""
    if not boxes:
        return boxes, annotation_texts, {"ok": True, "adjustments": [], "new_boxes": []}

    output_dir.mkdir(parents=True, exist_ok=True)
    initial_path = output_dir / f"{image_path.stem}__boxed_initial.png"
    initial_im = _draw_red_boxes_on_image(
        image_path,
        boxes,
        stroke_width=stroke_width,
        padding_px=padding_px,
        annotations=None,
    )
    _save_image_as_png(initial_im, initial_path)

    original_ruler_path = output_dir / f"{image_path.stem}__verify_original_grid.png"
    boxed_ruler_path = output_dir / f"{image_path.stem}__boxed_initial__grid.png"
    _save_ruler_image(image_path=image_path, output_path=original_ruler_path, boxes=boxes)
    _save_ruler_image(image_path=initial_path, output_path=boxed_ruler_path, boxes=boxes)

    verification = llm_verify_boxes_on_annotated_image(
        llm=llm,
        original_image_path=original_ruler_path,
        current_boxes=boxes,
        boxed_image_path=boxed_ruler_path,
        target_phrases=target_phrases,
    )
    if isinstance(verification, BaseModel):
        verification = verification.model_dump()
    elif not isinstance(verification, dict):
        verification = json.loads(str(verification))

    if verification.get("ok"):
        return boxes, annotation_texts, verification

    current_boxes = [dict(box) for box in boxes]
    current_annotations = list(annotation_texts)

    adjustments = verification.get("adjustments", []) or []
    new_boxes = verification.get("new_boxes", []) or []
    normalized_adjustments: list[dict[str, Any]] = []
    for adjustment in adjustments:
        if isinstance(adjustment, BaseModel):
            adjustment = adjustment.model_dump()
        if isinstance(adjustment, dict):
            normalized_adjustments.append(adjustment)

    for adj in normalized_adjustments:
        box_idx = int(adj.get("box_index", -1))
        if adj.get("delete", False) or not (0 <= box_idx < len(current_boxes)):
            continue
        old_box = current_boxes[box_idx]
        adjusted = {
            "x1": old_box["x1"] + int(adj.get("dx1", 0) or 0),
            "y1": old_box["y1"] + int(adj.get("dy1", 0) or 0),
            "x2": old_box["x2"] + int(adj.get("dx2", 0) or 0),
            "y2": old_box["y2"] + int(adj.get("dy2", 0) or 0),
        }
        clamped = _clamp_box(adjusted, width, height)
        if clamped is not None:
            current_boxes[box_idx] = clamped

    for new_box in new_boxes:
        if isinstance(new_box, BaseModel):
            new_box = new_box.model_dump()
        if not isinstance(new_box, dict):
            continue
        clamped = _clamp_box(
            {
                "x1": int(new_box.get("x1", 0) or 0),
                "y1": int(new_box.get("y1", 0) or 0),
                "x2": int(new_box.get("x2", 0) or 0),
                "y2": int(new_box.get("y2", 0) or 0),
            },
            width,
            height,
        )
        if clamped is None:
            continue
        if any(_box_iou(clamped, existing) >= 0.70 for existing in current_boxes):
            continue
        current_boxes.append(clamped)
        phrase = _resolve_display_phrase(
            match_phrase=str(new_box.get("phrase", "")).strip(),
            target_phrases=target_phrases,
            match_index=len(current_annotations),
        )
        current_annotations.append(f"{phrase}\n(Added during one-pass verification)")

    return current_boxes, current_annotations, verification


def llm_find_phrase_bounding_boxes(
    *,
    llm: Any,
    image_path: Path,
    target_phrases: list[str],
    use_candidate_guides: bool = True,
    image_detail: str = "original",
    max_long_side: int = 1536,
) -> dict[str, Any]:
    """
    Find target phrase bounding boxes in an image with a Vision-capable LLM.

    Args:
        max_long_side: LLMに送る検出用画像の長辺の上限（px）。長辺がこれを超える場合のみ、
            アスペクト比を維持して縮小してからLLMに送る（入力解像度正規化）。
            LLMプロバイダはAPI内部で大きな画像を独自にリサイズしてからモデルに見せることがあり、
            それを考慮せず元画像の座標系で回答させると系統的な座標ずれが生じ得るため、
            事前に既知のサイズへ縮小してその座標系で回答させ、戻り値は決定的に元画像座標へ
            スケールバックする。0以下を指定するとこの正規化を無効化する（既定は1536）。
    """
    from langchain_core.messages import HumanMessage

    image_path = Path(image_path)
    with Image.open(image_path) as im:
        width, height = im.size

    phrases_str = "\n".join(f"- {p}" for p in target_phrases)
    llm_work_dir = image_path.parent / ".capture_frame_work"
    llm_work_dir.mkdir(parents=True, exist_ok=True)
    prepared_image_path = llm_work_dir / f"{image_path.stem}__llm_prepared.png"
    _prepare_llm_detection_image(image_path, prepared_image_path)

    # 入力解像度正規化: LLMプロバイダ側の内部リサイズと座標系がずれるのを防ぐため、
    # 長辺が max_long_side を超える場合のみ、送信前に自前で既知のサイズへ縮小する。
    # 以降のルーラー重畳・候補ガイド検出・LLMへの送信は、すべてこの縮小後画像に対して行い、
    # LLMにはこの縮小画像の座標系で回答させたうえで、最後に元画像座標へスケールバックする。
    detection_image_path = prepared_image_path
    detect_width, detect_height = width, height
    scale_sx, scale_sy = 1.0, 1.0
    resized_width, resized_height = _compute_detection_scale(width, height, max_long_side)
    if (resized_width, resized_height) != (width, height):
        scaled_image_path = llm_work_dir / f"{image_path.stem}__llm_scaled.png"
        with Image.open(prepared_image_path) as prepared_im:
            scaled_im = prepared_im.convert("RGB").resize((resized_width, resized_height), Image.LANCZOS)
        scaled_im.save(scaled_image_path, format="PNG")
        detection_image_path = scaled_image_path
        detect_width, detect_height = resized_width, resized_height
        scale_sx = width / resized_width
        scale_sy = height / resized_height
        scale_meta_path = llm_work_dir / f"{image_path.stem}__llm_scale_meta.json"
        scale_meta_path.write_text(
            json.dumps(
                {
                    "original_width": width,
                    "original_height": height,
                    "resized_width": resized_width,
                    "resized_height": resized_height,
                    "sx": scale_sx,
                    "sy": scale_sy,
                },
                ensure_ascii=False,
                indent=2,
            ),
            encoding="utf-8",
        )

    ruler_image_path = llm_work_dir / f"{image_path.stem}__llm_grid.png"
    _save_ruler_image(
        image_path=detection_image_path,
        output_path=ruler_image_path,
        band_px=48,
        tick_step_px=50,
        major_step_px=200,
        grid_step_px=50,
        font_size=22,
    )
    llm_image_path = ruler_image_path
    candidate_guides: list[CandidateGuideBox] = []
    candidate_guide_records: list[dict[str, Any]] = []
    if use_candidate_guides:
        candidate_guides = _detect_candidate_guide_boxes(detection_image_path, max_guides=36)
        candidate_guide_records = [
            {
                "kind": guide.kind,
                "box": guide.box,
                "score": round(float(guide.score), 2),
            }
            for guide in candidate_guides
        ]
        if candidate_guides:
            guide_image_path = llm_work_dir / f"{image_path.stem}__llm_grid_guides.png"
            _draw_candidate_guide_overlay(ruler_image_path, guide_image_path, candidate_guide_records)
            llm_image_path = guide_image_path
            guide_json_path = llm_work_dir / f"{image_path.stem}__llm_candidate_guides.json"
            guide_json_path.write_text(
                json.dumps(candidate_guide_records, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
    data_url = _encode_image_as_data_url(llm_image_path)
    reference_data_url = _encode_image_as_data_url(detection_image_path)
    candidate_guides_json = json.dumps(candidate_guide_records, ensure_ascii=False, indent=2)
    prompt = f"""
You are a vision evidence locator.

Your task is to find the visible image regions that best support each user instruction below.
The user may provide a simple phrase, a concrete field name, or a long free-form statement.
Interpret each user instruction semantically, then identify the smallest sufficient visible evidence regions in the image.
You will receive two images:
- Image 1 is a clean readability-enhanced reference image with no coordinate overlays.
- Image 2 is the same image with a full-page pixel ruler/grid and optional candidate boundary hints.
Use Image 1 to read the content accurately, and Image 2 only to estimate coordinates.

User instructions:
{phrases_str}

Image size:
- width: {detect_width}px
- height: {detect_height}px

Candidate boundary hint JSON:
{candidate_guides_json}

The image includes a full-page pixel ruler/grid overlay and optional candidate boundary hints:
- The width/height above are the actual dimensions of the images you are shown; answer coordinates in that same coordinate system.
- The visual content may be contrast/sharpness enhanced and resized for readability, but geometry and coordinates match the images you are shown (not any other resolution).
- Thin grid lines are spaced every 50 px.
- Numeric ruler labels appear every 200 px along the edges.
- The full-page ruler and grid are the primary coordinate aids. Do not treat them as target text.
- Optional orange vertical and cyan horizontal lines may appear as local image-analysis boundary hints for text lines, blocks, table columns, and table-like regions.
- Candidate boundary hints are not authoritative answers. Use them only as rough edges that can help estimate coordinates.
- You may ignore, shrink, expand, merge, split, or cross candidate boundary hints as needed.
- Do not return candidate-guide references. Return final pixel coordinates yourself.

Coordinate rules:
- Coordinates are pixels in the image you are shown (the width/height given above), origin at the top-left.
- Use x1,y1 for the top-left corner and x2,y2 for the bottom-right corner.
- Treat each instruction as user intent, not only literal text to search for.
- The "phrase" field in each returned match must be exactly one of the User instructions listed above. Do not translate it or replace it with a visible label.
- If returning multiple boxes for the same instruction, repeat the same instruction in each match.

Evidence selection rules:
- Do not assume a fixed document type, screen type, or business domain.
- Use only visible evidence in the image. Do not invent facts that are not shown.
- If the instruction asks for a concrete visible phrase, field, cell, row, object, status, amount, date, name, or label, box that visible region directly.
- When the instruction contains explicit visible words, numbers, dates, identifiers, or names, anchor the box on those actual visible tokens in the image. Do not choose a semantically related header, title, or nearby area that does not contain them.
- If a visible label and its adjacent value are both needed to identify the evidence, include both.
- If the instruction gives an abstract statement, judgement, consistency check, comparison, calculation, approval, exception, risk, or audit conclusion, identify the visible regions needed to support that statement.
- If the image contains an audit note, comment, narrative statement, or conclusion that merely says something was checked, approved, agreed, or confirmed, do not use that note as the evidence unless the user explicitly asks for the note/comment itself.
- For consistency, reconciliation, calculation, basis, or verification instructions, prefer the underlying visible source fields, rows, values, and result values over narrative conclusion text.
- Do not apply a global preference for either one box or many boxes.
- Decide the evidence unit from the image and instruction: use one box when the evidence can be read as one coherent region without hiding what supports the claim.
- Use multiple boxes when the required evidence has different roles, is visually separated, or one combined box would include too much unrelated content.
- If multiple pieces of evidence are visually close and form one coherent evidence area, return one enclosing box around that area.
- If required evidence is visually separated, return multiple boxes.
- If the instruction explicitly asks to box items individually or separately, return separate boxes for each item.
- If the instruction asks for a basis, reason, consistency, reconciliation, comparison, or verification, include both the visible source evidence and the visible result or conclusion when they are shown.
- If the visible source evidence and visible result/conclusion cannot both fit in one coherent minimal box, return separate boxes for the source and result rather than omitting either one.
- Prefer minimal sufficient boxes. Do not box the whole page unless the whole page is necessary.
- Avoid decorative headers, unrelated notes, unrelated rows, unrelated columns, and surrounding whitespace unless they are needed to understand the evidence.
- For tables, choose the relevant cells, rows, columns, or table section based on the user's intent. Do not default to all rows or all columns.
- If the image is a diagram, dashboard, form, screenshot, scanned page, or general photo-like image, use visual cues as well as text.
- Omit only instructions that cannot be satisfied from visible content.
- Keep a small margin of 2-8 pixels around the selected evidence where practical.
- Before finalizing, self-check every match: each visible item cited in the reason must be inside that match's box. If it is not inside the box, enlarge the box or return an additional match.
- Before finalizing, self-check that the box overlaps the actual visible evidence, not just whitespace or an unrelated section.

For each match, set:
- evidence_role="direct_value" for a directly requested visible value or phrase.
- evidence_role="source" for source data used as a basis.
- evidence_role="result" for a visible result, status, conclusion, or output.
- evidence_role="context" for surrounding context needed to understand the evidence.
- evidence_role="combined" when one box contains multiple roles.
- confidence="high", "medium", or "low" based on how clearly the region supports the instruction.
""".strip()

    msg = HumanMessage(
        content=[
            {"type": "text", "text": prompt},
            {"type": "image_url", "image_url": {"url": reference_data_url, "detail": image_detail}},
            {"type": "image_url", "image_url": {"url": data_url, "detail": image_detail}},
        ]
    )
    out = _invoke_structured_output(llm, FindPhraseBoundingBoxesOutput, [msg])
    if isinstance(out, BaseModel):
        result = out.model_dump()
    elif isinstance(out, dict):
        result = out
    else:
        raise ValueError(f"Unexpected structured output: type={type(out).__name__}, content={out!r}")

    # LLMには縮小画像の座標系で回答させているため、返ってきた各boxを決定的に元画像座標へ
    # スケールバックする（呼び出し元は元画像座標系のboxを前提に後続処理を行うため）。
    if (scale_sx, scale_sy) != (1.0, 1.0):
        scaled_matches: list[dict[str, Any]] = []
        for match in result.get("matches") or []:
            if isinstance(match, BaseModel):
                match = match.model_dump()
            if not isinstance(match, dict):
                scaled_matches.append(match)
                continue
            box = match.get("box")
            if isinstance(box, BaseModel):
                box = box.model_dump()
            if isinstance(box, dict):
                match = {**match, "box": _scale_box_coords(box, scale_sx, scale_sy)}
            scaled_matches.append(match)
        result["matches"] = scaled_matches

    if result.get("matches"):
        result["contains"] = True
    return result


def _annotate_image_with_agent(
    *,
    llm: Any,
    image_path: Path,
    target_phrases: list[str],
    output_dir: Path,
    stroke_width: int = 6,
    padding_px: int = 6,
    embed_text_in_image: bool = False,
    crop_for_verification: bool = True,
    crop_margin_px: int = 100,
    merge_overlapping: bool = False,
    verify_once: bool = False,
    refine_initial_boxes: bool = False,
    use_candidate_guides: bool = True,
    image_detail: str = "original",
    detection_samples: int = 1,
    rescue_empty_boxes: bool = True,
    detection_max_long_side: int = 1536,
) -> AnnotationResult:
    """Direct Vision detection flow used by annotate_image_with_llm_red_boxes."""
    del crop_for_verification, crop_margin_px

    image_path = Path(image_path)
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    with Image.open(image_path) as im:
        width, height = im.size

    if not target_phrases:
        return AnnotationResult(
            image_path=image_path,
            original_image_path=image_path,
            annotations=[],
            image_width=width,
            image_height=height,
        )

    def _detect_once(_: int) -> list[dict[str, Any]]:
        detected_sample = llm_find_phrase_bounding_boxes(
            llm=llm,
            image_path=image_path,
            target_phrases=target_phrases,
            use_candidate_guides=use_candidate_guides,
            image_detail=image_detail,
            max_long_side=detection_max_long_side,
        )
        matches: list[dict[str, Any]] = []
        for match in detected_sample.get("matches", []):
            if isinstance(match, BaseModel):
                match = match.model_dump()
            if not isinstance(match, dict):
                continue
            raw_box = match.get("box", {})
            if isinstance(raw_box, BaseModel):
                match["box"] = raw_box.model_dump()
            matches.append(match)
        return matches

    detection_samples = max(1, int(detection_samples))
    if detection_samples > 1:
        # 複数回検出して多数決+座標中央値で統合し、LLM座標のぶれを平準化する
        with ThreadPoolExecutor(max_workers=detection_samples) as sample_executor:
            sample_matches = list(sample_executor.map(_detect_once, range(detection_samples)))
        consensus = _consensus_matches(sample_matches, width=width, height=height)
        detected: dict[str, Any] = {"contains": bool(consensus), "matches": consensus}
        (output_dir / f"{image_path.stem}__detection_samples.json").write_text(
            json.dumps(
                {"samples": sample_matches, "consensus": consensus},
                ensure_ascii=False,
                indent=2,
            ),
            encoding="utf-8",
        )
    else:
        detected = {"matches": _detect_once(0)}
        detected["contains"] = bool(detected["matches"])

    boxes: list[dict[str, int]] = []
    annotation_texts: list[str] = []
    for match_index, match in enumerate(detected.get("matches", [])):
        if isinstance(match, BaseModel):
            match = match.model_dump()
        box = match.get("box", {})
        if isinstance(box, BaseModel):
            box = box.model_dump()
        clamped = _clamp_box(box, width, height)
        if clamped is None:
            continue
        phrase = _resolve_display_phrase(
            match_phrase=str(match.get("phrase", "")).strip(),
            target_phrases=target_phrases,
            match_index=match_index,
        )
        reason = str(match.get("reason", "")).strip()
        if rescue_empty_boxes and _box_foreground_ratio(image_path, clamped) < 0.003:
            # ほぼ空白の領域を囲んだボックスは誤検出とみなし、近傍のテキスト行へ救済する
            rescued = _snap_box_to_foreground_text(image_path, clamped, width, height)
            if rescued != clamped and _box_foreground_ratio(image_path, rescued) >= 0.003:
                clamped = rescued
                rescue_note = "moved from blank area to nearest text"
                reason = f"{reason}; {rescue_note}" if reason else rescue_note
        if refine_initial_boxes:
            if _should_snap_to_foreground_text(phrase, reason):
                clamped = _snap_box_to_foreground_text(image_path, clamped, width, height)
                if reason:
                    reason = f"{reason}; snapped to nearest foreground text line"
                else:
                    reason = "Snapped to nearest foreground text line"
            else:
                if reason:
                    reason = f"{reason}; kept LLM semantic region"
                else:
                    reason = "Kept LLM semantic region"
            marker_text = f"{phrase} {reason}".lower()
            if "red" in marker_text and ("button" in marker_text or "icon" in marker_text or "indicator" in marker_text):
                refined = _snap_box_to_red_region(image_path, clamped, width, height)
                if refined != clamped:
                    clamped = refined
                    reason = f"{reason}; snapped to nearby red object"
            table_context_markers = (
                "table",
                "row",
                "column",
                "basis:",
                "total",
                "subtotal",
                "audit adj",
                "backorder",
                "shortage",
                "line-item",
            )
            if _is_evidence_request(phrase, reason) and any(marker in marker_text for marker in table_context_markers):
                expanded = _expand_evidence_box_to_nearby_table(image_path, clamped, width, height)
                if expanded != clamped:
                    clamped = expanded
                    reason = f"{reason}; expanded to nearby table context"
        boxes.append(clamped)
        annotation_texts.append(f"{phrase}\n({reason})" if reason else phrase)

    if merge_overlapping and boxes:
        boxes, annotation_texts = _merge_overlapping_boxes(boxes, annotation_texts)

    if verify_once and boxes:
        boxes, annotation_texts, verification = _apply_one_pass_box_verification(
            llm=llm,
            image_path=image_path,
            output_dir=output_dir,
            target_phrases=target_phrases,
            boxes=boxes,
            annotation_texts=annotation_texts,
            width=width,
            height=height,
            stroke_width=stroke_width,
            padding_px=padding_px,
        )
        (output_dir / f"{image_path.stem}__verification_once.json").write_text(
            json.dumps(verification, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    result_annotations: list[AnnotationInfo] = []
    for box, text in zip(boxes, annotation_texts):
        parts = text.split("\n", 1)
        phrase = parts[0] if parts else ""
        reason = parts[1].strip("()") if len(parts) > 1 else ""
        result_annotations.append(
            AnnotationInfo(
                phrase=phrase,
                reason=reason,
                box=BoundingBox(x1=box["x1"], y1=box["y1"], x2=box["x2"], y2=box["y2"]),
            )
        )

    if boxes:
        final_path = output_dir / f"{image_path.stem}__boxed_final.png"
        final_im = _draw_red_boxes_on_image(
            image_path,
            boxes,
            stroke_width=stroke_width,
            padding_px=padding_px,
            annotations=annotation_texts if embed_text_in_image else None,
        )
        _save_image_as_png(final_im, final_path)
    else:
        final_path = image_path

    return AnnotationResult(
        image_path=final_path,
        original_image_path=image_path,
        annotations=result_annotations,
        image_width=width,
        image_height=height,
    )


def annotate_image_with_llm_red_boxes(
    *,
    llm: Any,
    image_path: Path,
    target_phrases: list[str],
    output_dir: Path,
    max_iters: int = 3,
    stroke_width: int = 6,
    padding_px: int = 6,
    embed_text_in_image: bool = False,
    crop_for_verification: bool = True,
    crop_margin_px: int = 100,
    merge_overlapping: bool = False,
    verify_once: bool = False,
    refine_initial_boxes: bool = False,
    use_candidate_guides: bool = True,
    image_detail: str = "original",
    detection_samples: int = 1,
    rescue_empty_boxes: bool = True,
    detection_max_long_side: int = 1536,
) -> AnnotationResult:
    """
    Vision LLMで対象フレーズに対応する領域を1回検出し、赤枠を描画する。
    検証と自動修正は標準では行わない。

    フロー:
    1) LLMが対象フレーズの意味と画像上の根拠領域を検出
    2) 赤枠を描画して完了
    3) verify_once=True が明示された場合のみ、1回だけ検証と保守的な補正を行う

    Args:
        llm: LLMインスタンス（Vision対応）
        image_path: 入力画像パス
        target_phrases: 検出対象フレーズのリスト
        output_dir: 出力ディレクトリ
        max_iters: 未使用
        stroke_width: 赤枠の太さ
        padding_px: 赤枠のパディング
        embed_text_in_image: 注釈テキストを画像に埋め込むか
        crop_for_verification: verify_once=True の検証時にトリミング画像を使用するか
        crop_margin_px: トリミング時のマージン（px）
        merge_overlapping: 重複した枠を一つの大きな枠に統合するか
        verify_once: True の場合のみ、検証と自動修正を1回実行する
        refine_initial_boxes: True の場合のみ、初回検出後の幾何補正を適用する
        use_candidate_guides: True の場合、初回LLM入力画像に候補ガイド枠を重ねる
        detection_samples: 2以上を指定すると検出を複数回実行し、
            多数決+座標中央値で統合する（LLM座標のぶれを平準化。既定は1回）
        rescue_empty_boxes: 検出枠がほぼ空白領域の場合に近傍テキスト行へ救済するか
        detection_max_long_side: LLMに送る検出用画像の長辺の上限（px）。長辺がこれを超える場合のみ、
            アスペクト比を維持して縮小してからLLMに送り、LLMにはその縮小画像の座標系で回答させたうえで
            戻り値を元画像座標へ決定的にスケールバックする（入力解像度正規化。0以下で無効化、既定は1536）
    """
    return _annotate_image_with_agent(
        llm=llm,
        image_path=Path(image_path),
        target_phrases=target_phrases,
        output_dir=Path(output_dir),
        stroke_width=stroke_width,
        padding_px=padding_px,
        embed_text_in_image=embed_text_in_image,
        crop_for_verification=crop_for_verification,
        crop_margin_px=crop_margin_px,
        merge_overlapping=merge_overlapping,
        verify_once=verify_once,
        refine_initial_boxes=refine_initial_boxes,
        use_candidate_guides=use_candidate_guides,
        image_detail=image_detail,
        detection_samples=detection_samples,
        rescue_empty_boxes=rescue_empty_boxes,
        detection_max_long_side=detection_max_long_side,
    )


# %%
# --- CSV capture pipeline -------------------------------------------------

@dataclass
class CsvTable:
    headers: list[str]
    rows: list[list[str]]
    encoding: str
    delimiter: str


@dataclass
class CsvCondition:
    col_index: int
    header: str
    op: str
    value: str
    numeric_value: Optional[float] = None


@dataclass
class CsvTargetRange:
    label: str
    row_start: int
    row_end: int
    col_start: int
    col_end: int


class CsvPlannerCondition(BaseModel):
    column_name: str = Field("", description="Exact CSV header name to filter on.")
    operator: str = Field("=", description="One of =, contains, !=, >=, <=, >, <.")
    value: str = Field("", description="Filter value.")
    reason: str = Field("", description="Why this condition matches the user request.")


class CsvPlannerTarget(BaseModel):
    kind: str = Field(
        "matching_rows",
        description="One of row, column, cell, matching_rows, calculation_column, value.",
    )
    label: str = Field("", description="Short target label.")
    row_number: Optional[int] = Field(None, description="1-based CSV row number including header.")
    column_name: str = Field("", description="Exact CSV header name, if applicable.")
    cell_ref: str = Field("", description="Excel-like cell reference such as A5, if applicable.")
    value: str = Field("", description="Visible cell value to locate, if applicable.")
    reason: str = Field("", description="Why this target should be highlighted.")


class CsvPlannerPlan(BaseModel):
    request_type: str = Field("target", description="target or workflow.")
    operation_type: str = Field(
        "auto",
        description=(
            "One of direct_reference, filter_extract, aggregate, reconciliation, "
            "exception_detection, grouping, ranking, derivation, or auto."
        ),
    )
    interpretation: str = Field("", description="Natural-language interpretation of the user request.")
    target_comment: str = Field("", description="Comment for direct target capture.")
    filters: list[CsvPlannerCondition] = Field(default_factory=list)
    operation: str = Field("none", description="none, sum, average, count, max, or min.")
    calculation_column: str = Field("", description="Exact CSV header name to calculate.")
    targets: list[CsvPlannerTarget] = Field(default_factory=list)
    step1_comment: str = Field("", description="Comment for filter setup.")
    step2_comment: str = Field("", description="Comment for filtered rows.")
    step3_comment: str = Field("", description="Comment for calculation range.")
    step4_comment: str = Field("", description="Comment for result.")


def _read_csv_table(csv_path: Path) -> CsvTable:
    """Read CSV with common Japanese encodings and delimiter sniffing."""
    csv_path = Path(csv_path)
    raw = csv_path.read_bytes()
    last_error: Optional[Exception] = None
    text = ""
    encoding = "utf-8-sig"
    for candidate in ("utf-8-sig", "utf-8", "cp932", "shift_jis"):
        try:
            text = raw.decode(candidate)
            encoding = candidate
            break
        except UnicodeDecodeError as exc:
            last_error = exc
    else:
        raise UnicodeDecodeError(
            "csv",
            raw,
            0,
            min(len(raw), 32),
            f"failed to decode CSV: {last_error}",
        )

    sample = text[:8192]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",\t;|")
    except csv.Error:
        dialect = csv.excel

    reader = csv.reader(io.StringIO(text), dialect)
    rows = [[str(cell).strip() for cell in row] for row in reader]
    rows = [row for row in rows if any(cell != "" for cell in row)]
    if not rows:
        raise ValueError(f"CSV is empty: {csv_path}")

    width = max(len(row) for row in rows)
    normalized = [row + [""] * (width - len(row)) for row in rows]
    headers = [
        header if header else f"Column {idx + 1}"
        for idx, header in enumerate(normalized[0])
    ]
    return CsvTable(
        headers=headers,
        rows=normalized[1:],
        encoding=encoding,
        delimiter=getattr(dialect, "delimiter", ","),
    )


def _csv_table_profile(table: CsvTable, *, sample_limit: int = 20, unique_limit: int = 20) -> dict[str, Any]:
    columns: list[dict[str, Any]] = []
    for col_index, header in enumerate(table.headers, start=1):
        values = [
            row[col_index - 1]
            for row in table.rows
            if col_index - 1 < len(row) and str(row[col_index - 1]).strip() != ""
        ]
        unique_values: list[str] = []
        for value in values:
            text = str(value)
            if text not in unique_values:
                unique_values.append(text)
            if len(unique_values) >= unique_limit:
                break
        numeric_values = [_parse_csv_number(value) for value in values]
        numeric_values = [value for value in numeric_values if value is not None]
        columns.append({
            "index": col_index,
            "letter": get_column_letter(col_index),
            "header": header,
            "unique_values": unique_values,
            "numeric_count": len(numeric_values),
            "numeric_min": min(numeric_values) if numeric_values else None,
            "numeric_max": max(numeric_values) if numeric_values else None,
        })
    return {
        "row_count": len(table.rows),
        "headers": table.headers,
        "columns": columns,
        "sample_rows": [
            {header: row[idx] if idx < len(row) else "" for idx, header in enumerate(table.headers)}
            for row in table.rows[:sample_limit]
        ],
    }


def _plan_csv_instruction_with_llm(
    *,
    llm: Any,
    table: CsvTable,
    instruction: str,
) -> CsvPlannerPlan:
    from langchain_core.messages import HumanMessage

    profile = _csv_table_profile(table)
    prompt = f"""
You are a planner for CSV capture annotation.

Interpret the user's free-form instruction into a precise plan for highlighting CSV cells in Excel.
Use the CSV headers and sample values below. Return exact CSV header names whenever possible.

Rules:
- Set operation_type to one of:
  direct_reference: direct row/cell/column/value highlighting only.
  filter_extract: filter rows and show the extracted rows/columns, with no arithmetic calculation.
  aggregate: sum/average/count/max/min over rows.
  reconciliation: show CSV rows/columns used to compare with another source.
  exception_detection: show rows/cells that are missing, inconsistent, out of threshold, or exceptional.
  grouping: group-by or pivot-like summaries.
  ranking: top/bottom/max/min ranking selections.
  derivation: calculated or derived fields that are not a simple aggregate.
- Use request_type="target" only for direct_reference. Use request_type="workflow" for the other operation types.
- Do not create a calculation operation unless arithmetic aggregation/derivation/ranking is explicitly needed. For filtering, matching rows, reconciliation support, or "show columns", set operation="none" and calculation_column="".
- Do not require the user to write formal filter syntax. Infer filters, operation, and calculation column from ordinary language.
- For phrases like "承認売上", "確定売上", or "approved revenue", infer a status-like column/value when the CSV contains values such as 承認済, Approved, 確定.
- When a request contains a revenue/sales term such as "売上" and asks for evidence/basis/root/根拠 or confirmation, include the revenue/sales/amount column as calculation_column and use operation="sum" unless the user asks for a different operation.
- For "売上の合計金額", choose operation="sum" and the revenue/sales/amount-like column.
- For requested display columns after filtering, include each requested column as a target of kind="column"; these columns will be highlighted within the matching rows.
- For direct row numbers, row_number is the physical CSV row number including the header row as row 1.
- For every workflow, write step comments in Japanese. These comments will be placed as-is into A-column text boxes.
- Keep comments concise and specific to the user request.
- If no valid interpretation is possible, still return a plan with interpretation explaining the problem and empty filters/targets.

User instruction:
{instruction}

CSV profile:
{json.dumps(profile, ensure_ascii=False, indent=2)}
""".strip()
    msg = HumanMessage(content=prompt)
    out = _invoke_structured_output(llm, CsvPlannerPlan, [msg])
    if isinstance(out, CsvPlannerPlan):
        return out
    if isinstance(out, BaseModel):
        return CsvPlannerPlan.model_validate(out.model_dump())
    if isinstance(out, dict):
        return CsvPlannerPlan.model_validate(out)
    return CsvPlannerPlan.model_validate(json.loads(str(out)))


def _safe_sheet_title(title: str, fallback: str = "Sheet") -> str:
    cleaned = re.sub(r"[\[\]\:\*\?\/\\：]", "_", str(title)).strip()
    cleaned = cleaned or fallback
    return cleaned[:31]


def _unique_sheet_title(wb: openpyxl.Workbook, title: str) -> str:
    base = _safe_sheet_title(title)
    if base not in wb.sheetnames:
        return base
    for idx in range(2, 1000):
        suffix = f"_{idx}"
        candidate = f"{base[:31 - len(suffix)]}{suffix}"
        if candidate not in wb.sheetnames:
            return candidate
    raise ValueError(f"Could not create unique sheet title for {title!r}")


def _remove_prefixed_sheets(wb: openpyxl.Workbook, prefix: str) -> None:
    for sheet_name in list(wb.sheetnames):
        if sheet_name.startswith(prefix):
            wb.remove(wb[sheet_name])


def _parse_csv_number(value: Any) -> Optional[float]:
    text = str(value).strip()
    if not text:
        return None
    if "/" in text or re.search(r"[A-Za-z][A-Za-z0-9_-]*", text):
        return None

    multiplier = 1.0
    if "\u4e07" in text:
        multiplier = 10000.0
    percent = "%" in text

    cleaned = text
    cleaned = cleaned.replace("\u4e07\u5186", "")
    cleaned = cleaned.replace("\u4e07", "")
    cleaned = cleaned.replace("\u5186", "")
    cleaned = cleaned.replace(",", "")
    cleaned = cleaned.replace("$", "")
    cleaned = cleaned.replace("\uffe5", "")
    cleaned = cleaned.replace("\u00a5", "")
    cleaned = cleaned.replace("%", "")
    cleaned = cleaned.strip()
    if not re.fullmatch(r"[-+]?\d+(?:\.\d+)?", cleaned):
        return None
    number = float(cleaned) * multiplier
    return number / 100.0 if percent else number


def _coerce_csv_cell_value(value: str) -> Any:
    number = _parse_csv_number(value)
    if number is None:
        return value
    if float(number).is_integer():
        return int(number)
    return number


def _find_header_index(headers: list[str], query: str) -> Optional[int]:
    query_norm = str(query).strip().casefold()
    if not query_norm:
        return None
    for idx, header in enumerate(headers, start=1):
        if header.strip().casefold() == query_norm:
            return idx
    for idx, header in enumerate(headers, start=1):
        header_norm = header.strip().casefold()
        if header_norm and (header_norm in query_norm or query_norm in header_norm):
            return idx
    return None


def _extract_condition_value(instruction: str, header: str) -> Optional[tuple[str, str]]:
    markers = [
        "\u304c",
        "\u306f",
        "\u3092",
        "=",
        ":",
        "\uff1a",
        ">=",
        "<=",
        ">",
        "<",
    ]
    positions: list[tuple[int, str]] = []
    for marker in markers:
        pos = instruction.find(f"{header}{marker}")
        if pos >= 0:
            positions.append((pos + len(header), marker))
    if not positions:
        return None
    _, marker = min(positions, key=lambda item: item[0])
    start = instruction.find(marker, instruction.find(header)) + len(marker)
    remainder = instruction[start:].strip()

    op = "="
    if marker in {">=", "<=", ">", "<"}:
        op = marker

    cut_markers = [
        "\u304b\u3064",
        "\u3057\u3066",
        "\u30d5\u30a3\u30eb\u30bf",
        "\u884c",
        "\u5217",
        "\u3067",
        "\u306e",
        "\u3092",
        "\u3001",
        "\u3002",
        ",",
        ";",
        " and ",
        " then ",
    ]
    cut = len(remainder)
    for cut_marker in cut_markers:
        pos = remainder.find(cut_marker)
        if pos > 0:
            cut = min(cut, pos)
    value = remainder[:cut].strip()
    if not value:
        return None

    suffix_ops = [
        ("\u4ee5\u4e0a", ">="),
        ("\u4ee5\u4e0b", "<="),
        ("\u672a\u6e80", "<"),
        ("\u8d85", ">"),
        ("\u3088\u308a\u5927\u304d\u3044", ">"),
        ("\u3088\u308a\u5c0f\u3055\u3044", "<"),
    ]
    for suffix, suffix_op in suffix_ops:
        if value.endswith(suffix):
            value = value[: -len(suffix)].strip()
            op = suffix_op
            break
    if value.startswith(">="):
        value, op = value[2:].strip(), ">="
    elif value.startswith("<="):
        value, op = value[2:].strip(), "<="
    elif value.startswith(">"):
        value, op = value[1:].strip(), ">"
    elif value.startswith("<"):
        value, op = value[1:].strip(), "<"

    if value.casefold() in {"sum", "average", "avg", "count", "max", "min"}:
        return None
    return value, op


def _parse_csv_conditions(table: CsvTable, instruction: str) -> list[CsvCondition]:
    conditions: list[CsvCondition] = []
    used_cols: set[int] = set()
    for idx, header in sorted(
        enumerate(table.headers, start=1),
        key=lambda item: len(item[1]),
        reverse=True,
    ):
        extracted = _extract_condition_value(instruction, header)
        if extracted is None or idx in used_cols:
            continue
        value, op = extracted
        conditions.append(
            CsvCondition(
                col_index=idx,
                header=header,
                op=op,
                value=value,
                numeric_value=_parse_csv_number(value),
            )
        )
        used_cols.add(idx)
    return conditions


def _row_matches_conditions(row: list[str], conditions: list[CsvCondition]) -> bool:
    for condition in conditions:
        value = row[condition.col_index - 1] if condition.col_index - 1 < len(row) else ""
        if condition.numeric_value is not None or condition.op in {">=", "<=", ">", "<"}:
            row_num = _parse_csv_number(value)
            if row_num is None or condition.numeric_value is None:
                return False
            if condition.op == ">=" and not (row_num >= condition.numeric_value):
                return False
            if condition.op == "<=" and not (row_num <= condition.numeric_value):
                return False
            if condition.op == ">" and not (row_num > condition.numeric_value):
                return False
            if condition.op == "<" and not (row_num < condition.numeric_value):
                return False
            if condition.op == "=" and not (row_num == condition.numeric_value):
                return False
        else:
            lhs = str(value).strip().casefold()
            rhs = str(condition.value).strip().casefold()
            if condition.op == "!=":
                if rhs in lhs:
                    return False
            elif condition.op == "contains":
                if rhs not in lhs:
                    return False
            elif rhs not in lhs:
                return False
    return True


def _normalize_csv_operator(operator: str) -> str:
    op = str(operator or "=").strip().lower()
    aliases = {
        "eq": "=",
        "equals": "=",
        "equal": "=",
        "==": "=",
        "\uff1d": "=",
        "is": "=",
        "not": "!=",
        "not equals": "!=",
        "neq": "!=",
        "contains": "contains",
        "include": "contains",
        "includes": "contains",
        ">=": ">=",
        "<=": "<=",
        ">": ">",
        "<": "<",
    }
    return aliases.get(op, op if op in {"=", "!=", "contains", ">=", "<=", ">", "<"} else "=")


def _planner_conditions_to_csv_conditions(
    table: CsvTable,
    plan: CsvPlannerPlan,
) -> list[CsvCondition]:
    conditions: list[CsvCondition] = []
    for planned in plan.filters:
        col_index = _find_header_index(table.headers, planned.column_name)
        if col_index is None:
            raise ValueError(f"LLM planner returned an unknown CSV filter column: {planned.column_name!r}")
        value = str(planned.value).strip()
        if value == "":
            raise ValueError(f"LLM planner returned an empty filter value for column: {planned.column_name!r}")
        conditions.append(
            CsvCondition(
                col_index=col_index,
                header=table.headers[col_index - 1],
                op=_normalize_csv_operator(planned.operator),
                value=value,
                numeric_value=_parse_csv_number(value),
            )
        )
    return conditions


def _normalize_csv_operation(operation: str) -> str:
    op = str(operation or "none").strip().lower()
    aliases = {
        "none": "none",
        "no calculation": "none",
        "sum": "sum",
        "total": "sum",
        "\u5408\u8a08": "sum",
        "average": "average",
        "avg": "average",
        "\u5e73\u5747": "average",
        "count": "count",
        "\u4ef6\u6570": "count",
        "max": "max",
        "\u6700\u5927": "max",
        "min": "min",
        "\u6700\u5c0f": "min",
    }
    return aliases.get(op, op if op in {"none", "sum", "average", "count", "max", "min"} else "none")


def _planner_calculation_column(table: CsvTable, plan: CsvPlannerPlan) -> Optional[int]:
    if not plan.calculation_column:
        return None
    col_index = _find_header_index(table.headers, plan.calculation_column)
    if col_index is None:
        raise ValueError(f"LLM planner returned an unknown CSV calculation column: {plan.calculation_column!r}")
    return col_index


def _matching_data_indices(table: CsvTable, conditions: list[CsvCondition]) -> list[int]:
    if not conditions:
        return []
    return [
        row_idx
        for row_idx, row in enumerate(table.rows)
        if _row_matches_conditions(row, conditions)
    ]


def _instruction_has_any(instruction: str, markers: Iterable[str]) -> bool:
    text = instruction.casefold()
    return any(marker.casefold() in text for marker in markers)


def _csv_operation_from_instruction(instruction: str) -> str:
    if _instruction_has_any(instruction, ["average", "avg", "\u5e73\u5747"]):
        return "average"
    if _instruction_has_any(instruction, ["count", "\u4ef6\u6570"]):
        return "count"
    if _instruction_has_any(instruction, ["max", "\u6700\u5927"]):
        return "max"
    if _instruction_has_any(instruction, ["min", "\u6700\u5c0f"]):
        return "min"
    return "sum"


def _numeric_column_score(table: CsvTable, col_index: int) -> int:
    score = 0
    for row in table.rows:
        if col_index - 1 < len(row) and _parse_csv_number(row[col_index - 1]) is not None:
            score += 1
    return score


def _find_calculation_column(table: CsvTable, instruction: str, conditions: list[CsvCondition]) -> Optional[int]:
    condition_cols = {condition.col_index for condition in conditions}
    calc_markers = ["sum", "\u5408\u8a08", "\u8a08\u7b97", "\u6f14\u7b97", "\u5e73\u5747", "\u4ef6\u6570", "max", "min"]
    candidates: list[tuple[int, int]] = []
    for idx, header in enumerate(table.headers, start=1):
        if idx in condition_cols:
            continue
        if header and header in instruction and _numeric_column_score(table, idx) > 0:
            proximity = 2 if any(marker in instruction for marker in calc_markers) else 1
            if f"{header}\u5217" in instruction:
                proximity += 2
            candidates.append((proximity, idx))
    if candidates:
        return max(candidates, key=lambda item: item[0])[1]

    preferred_terms = [
        "\u58f2\u4e0a",
        "\u91d1\u984d",
        "\u5408\u8a08",
        "amount",
        "revenue",
        "sales",
        "total",
    ]
    preferred = [
        idx
        for idx, header in enumerate(table.headers, start=1)
        if idx not in condition_cols
        and any(term.casefold() in header.casefold() for term in preferred_terms)
        and _numeric_column_score(table, idx) > 0
    ]
    if preferred:
        return preferred[0]

    numeric = [
        idx
        for idx in range(1, len(table.headers) + 1)
        if idx not in condition_cols and _numeric_column_score(table, idx) > 0
    ]
    return numeric[0] if numeric else None


def _is_csv_workflow_instruction(instruction: str) -> bool:
    filter_markers = ["filter", "\u30d5\u30a3\u30eb\u30bf", "\u7d5e", "\u62bd\u51fa"]
    calc_markers = ["sum", "\u5408\u8a08", "\u8a08\u7b97", "\u6f14\u7b97", "\u5e73\u5747", "\u4ef6\u6570", "max", "min"]
    step_markers = ["step", "\u624b\u9806", "\u6d41\u308c"]
    return (
        _instruction_has_any(instruction, filter_markers)
        and _instruction_has_any(instruction, calc_markers + step_markers)
    )


def _dedupe_csv_targets(targets: list[CsvTargetRange]) -> list[CsvTargetRange]:
    seen: set[tuple[int, int, int, int, str]] = set()
    unique: list[CsvTargetRange] = []
    for target in targets:
        key = (
            target.row_start,
            target.row_end,
            target.col_start,
            target.col_end,
            target.label,
        )
        if key not in seen:
            unique.append(target)
            seen.add(key)
    return unique


def _simple_csv_targets(table: CsvTable, instruction: str) -> list[CsvTargetRange]:
    targets: list[CsvTargetRange] = []
    max_row = len(table.rows) + 1
    max_col = len(table.headers)

    for col_letters, row_text in re.findall(r"\b([A-Z]{1,3})(\d{1,7})\b", instruction.upper()):
        try:
            col = column_index_from_string(col_letters)
        except ValueError:
            continue
        row = int(row_text)
        if 1 <= row <= max_row and 1 <= col <= max_col:
            targets.append(CsvTargetRange(f"cell {col_letters}{row}", row, row, col, col))

    row_patterns = [
        r"(\d+)\s*(?:\u884c\u76ee|\u884c)",
        r"\brow\s*(\d+)\b",
    ]
    for pattern in row_patterns:
        for row_text in re.findall(pattern, instruction.casefold()):
            row = int(row_text)
            if 1 <= row <= max_row:
                targets.append(CsvTargetRange(f"row {row}", row, row, 1, max_col))

    for col_letters in re.findall(r"\b([A-Z]{1,3})\s*(?:\u5217|column|col)\b", instruction.upper()):
        try:
            col = column_index_from_string(col_letters)
        except ValueError:
            continue
        if 1 <= col <= max_col:
            targets.append(CsvTargetRange(f"column {col_letters}", 1, max_row, col, col))

    for idx, header in enumerate(table.headers, start=1):
        if not header:
            continue
        if f"{header}\u5217" in instruction or f"{header} column" in instruction.casefold():
            targets.append(CsvTargetRange(f"column {header}", 1, max_row, idx, idx))

    conditions = _parse_csv_conditions(table, instruction)
    if conditions and _instruction_has_any(instruction, ["\u884c", "row", "\u56f2"]):
        for data_idx in _matching_data_indices(table, conditions):
            csv_row = data_idx + 2
            targets.append(CsvTargetRange(f"matched row {csv_row}", csv_row, csv_row, 1, max_col))

    if not targets:
        wants_row = _instruction_has_any(instruction, ["\u884c", "row"])
        for data_idx, row in enumerate(table.rows):
            for col_idx, value in enumerate(row, start=1):
                value_text = str(value).strip()
                if len(value_text) >= 2 and value_text in instruction:
                    csv_row = data_idx + 2
                    if wants_row:
                        targets.append(CsvTargetRange(f"value row {value_text}", csv_row, csv_row, 1, max_col))
                    else:
                        targets.append(CsvTargetRange(f"value {value_text}", csv_row, csv_row, col_idx, col_idx))
        for col_idx, header in enumerate(table.headers, start=1):
            if header and header in instruction:
                targets.append(CsvTargetRange(f"header {header}", 1, max_row, col_idx, col_idx))

    return _dedupe_csv_targets(targets)


def _cell_ref_to_csv_target(cell_ref: str, label: str) -> Optional[CsvTargetRange]:
    match = re.fullmatch(r"\s*([A-Za-z]{1,3})(\d{1,7})\s*", str(cell_ref or ""))
    if not match:
        return None
    col = column_index_from_string(match.group(1).upper())
    row = int(match.group(2))
    return CsvTargetRange(label or cell_ref, row, row, col, col)


def _planner_targets_to_csv_ranges(
    table: CsvTable,
    plan: CsvPlannerPlan,
    *,
    conditions: list[CsvCondition],
    calculation_col: Optional[int],
) -> list[CsvTargetRange]:
    max_row = len(table.rows) + 1
    max_col = len(table.headers)
    targets: list[CsvTargetRange] = []
    matching_indices = _matching_data_indices(table, conditions)

    for planned in plan.targets:
        kind = str(planned.kind or "").strip().lower()
        label = planned.label or planned.reason or planned.kind
        if kind == "cell" and planned.cell_ref:
            target = _cell_ref_to_csv_target(planned.cell_ref, label)
            if target and 1 <= target.row_start <= max_row and 1 <= target.col_start <= max_col:
                targets.append(target)
        elif kind == "row" and planned.row_number is not None:
            row = int(planned.row_number)
            if 1 <= row <= max_row:
                targets.append(CsvTargetRange(label or f"row {row}", row, row, 1, max_col))
        elif kind == "column" and planned.column_name:
            col = _find_header_index(table.headers, planned.column_name)
            if col is None:
                raise ValueError(f"LLM planner returned an unknown CSV target column: {planned.column_name!r}")
            targets.append(CsvTargetRange(label or planned.column_name, 1, max_row, col, col))
        elif kind == "matching_rows":
            for data_idx in matching_indices:
                csv_row = data_idx + 2
                targets.append(CsvTargetRange(label or f"matched row {csv_row}", csv_row, csv_row, 1, max_col))
        elif kind == "calculation_column":
            col = calculation_col
            if col is None and planned.column_name:
                col = _find_header_index(table.headers, planned.column_name)
            if col is None:
                raise ValueError("LLM planner requested calculation_column but did not resolve a valid column.")
            if matching_indices:
                for data_idx in matching_indices:
                    csv_row = data_idx + 2
                    targets.append(CsvTargetRange(label or table.headers[col - 1], csv_row, csv_row, col, col))
            else:
                targets.append(CsvTargetRange(label or table.headers[col - 1], 1, max_row, col, col))
        elif kind == "value" and planned.value:
            needle = str(planned.value).strip().casefold()
            for row_idx, row in enumerate(table.rows, start=2):
                for col_idx, value in enumerate(row, start=1):
                    if needle and needle in str(value).strip().casefold():
                        targets.append(CsvTargetRange(label or planned.value, row_idx, row_idx, col_idx, col_idx))

    if not targets and conditions:
        for data_idx in matching_indices:
            csv_row = data_idx + 2
            targets.append(CsvTargetRange(plan.interpretation or "matched row", csv_row, csv_row, 1, max_col))
    if not targets and calculation_col is not None:
        targets.append(CsvTargetRange(plan.interpretation or table.headers[calculation_col - 1], 1, max_row, calculation_col, calculation_col))
    return _dedupe_csv_targets(targets)


def _apply_range_outline(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    min_row: int,
    min_col: int,
    max_row: int,
    max_col: int,
    *,
    color: str = "FF0000",
) -> None:
    side = Side(style="thick", color=color)
    for row in range(min_row, max_row + 1):
        for col in range(min_col, max_col + 1):
            cell = ws.cell(row=row, column=col)
            border = cell.border
            cell.border = Border(
                left=side if col == min_col else border.left,
                right=side if col == max_col else border.right,
                top=side if row == min_row else border.top,
                bottom=side if row == max_row else border.bottom,
            )


def _fill_range(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    min_row: int,
    min_col: int,
    max_row: int,
    max_col: int,
    *,
    color: str = "FFF2CC",
) -> None:
    fill = PatternFill(fill_type="solid", fgColor=color)
    for row in range(min_row, max_row + 1):
        for col in range(min_col, max_col + 1):
            ws.cell(row=row, column=col).fill = fill


def _csv_sheet_drawing_bucket(
    sheet_drawings: dict[str, dict[str, list[dict]]],
    sheet_name: str,
) -> dict[str, list[dict]]:
    return sheet_drawings.setdefault(sheet_name, {"shapes": [], "textboxes": []})


def _add_csv_object_outline(
    sheet_drawings: dict[str, dict[str, list[dict]]],
    ws: openpyxl.worksheet.worksheet.Worksheet,
    min_row: int,
    min_col: int,
    max_row: int,
    max_col: int,
    *,
    name: str,
) -> None:
    bucket = _csv_sheet_drawing_bucket(sheet_drawings, ws.title)
    bucket["shapes"].append({
        "name": name,
        "from_col": min_col - 1,
        "from_col_off": 0,
        "from_row": min_row - 1,
        "from_row_off": 0,
        "to_col": max_col,
        "to_col_off": 0,
        "to_row": max_row,
        "to_row_off": 0,
        "line_color": "FF0000",
        "line_width_emu": 38100,
    })


def _add_csv_annotation_textbox(
    sheet_drawings: dict[str, dict[str, list[dict]]],
    ws: openpyxl.worksheet.worksheet.Worksheet,
    *,
    top_row: int,
    text: str,
    name: str,
    width_px: int = 420,
) -> None:
    textbox_rows = _estimate_textbox_rows(text, width_px=width_px, min_rows=4)
    bucket = _csv_sheet_drawing_bucket(sheet_drawings, ws.title)
    bucket["textboxes"].append({
        "name": name,
        "from_col": 0,
        "from_col_off": 0,
        "from_row": top_row - 1,
        "from_row_off": 0,
        "to_col": 0,
        "to_col_off": int(width_px * 9525),
        "to_row": top_row - 1 + textbox_rows,
        "to_row_off": 0,
        "text": text,
        "font_size_pt": 10,
        "font_color": "FF0000",
        "fill_color": "FFFFCC",
        "line_color": "000000",
    })


def _format_csv_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    *,
    max_cols: int,
    start_col: int,
) -> None:
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = ws.cell(row=6, column=start_col).coordinate
    ws.column_dimensions["A"].width = 62
    for col_idx in range(start_col, start_col + max_cols):
        ws.column_dimensions[get_column_letter(col_idx)].width = 18


def _write_csv_table_to_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    table: CsvTable,
    *,
    title: str,
    instruction: str,
    notes: list[str],
    data_indices: Optional[list[int]] = None,
    title_row: int = 1,
    start_row: int = 5,
    start_col: int = 2,
    write_metadata: bool = True,
) -> tuple[dict[int, int], dict[int, int], int]:
    ws.cell(row=title_row, column=start_col).value = title
    ws.cell(row=title_row, column=start_col).font = Font(bold=True, size=14)
    if write_metadata:
        ws.cell(row=title_row + 1, column=start_col).value = instruction
        ws.cell(row=title_row + 1, column=start_col).alignment = Alignment(wrap_text=True, vertical="top")
        for idx, note in enumerate(notes, start=title_row + 2):
            ws.cell(row=idx, column=start_col).value = note
            ws.cell(row=idx, column=start_col).alignment = Alignment(wrap_text=True, vertical="top")

    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    thin_gray = Side(style="thin", color="B7B7B7")
    table_border = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)

    csv_row_to_sheet: dict[int, int] = {1: start_row}
    csv_col_to_sheet: dict[int, int] = {
        idx: start_col + idx - 1 for idx in range(1, len(table.headers) + 1)
    }

    for col_offset, header in enumerate(table.headers):
        cell = ws.cell(row=start_row, column=start_col + col_offset)
        cell.value = header
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.border = table_border
        cell.alignment = Alignment(wrap_text=True, vertical="top")

    if data_indices is None:
        data_indices = list(range(len(table.rows)))

    current_row = start_row + 1
    for data_idx in data_indices:
        csv_row = data_idx + 2
        csv_row_to_sheet[csv_row] = current_row
        source_row = table.rows[data_idx]
        for col_offset, value in enumerate(source_row):
            cell = ws.cell(row=current_row, column=start_col + col_offset)
            cell.value = _coerce_csv_cell_value(value)
            if "$" in str(value):
                cell.number_format = '$#,##0.00'
            elif "\uffe5" in str(value) or "\u00a5" in str(value) or "\u5186" in str(value):
                cell.number_format = '#,##0'
            elif "," in str(value) and _parse_csv_number(value) is not None:
                cell.number_format = '#,##0.00'
            cell.border = table_border
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        current_row += 1

    last_row = max(start_row, current_row - 1)
    last_col = start_col + len(table.headers) - 1
    ws.auto_filter.ref = f"{get_column_letter(start_col)}{start_row}:{get_column_letter(last_col)}{last_row}"
    _format_csv_sheet(ws, max_cols=len(table.headers), start_col=start_col)
    return csv_row_to_sheet, csv_col_to_sheet, last_row


def _sheet_range_for_csv_target(
    target: CsvTargetRange,
    row_map: dict[int, int],
    col_map: dict[int, int],
) -> Optional[tuple[int, int, int, int]]:
    rows = [row_map.get(row) for row in range(target.row_start, target.row_end + 1)]
    cols = [col_map.get(col) for col in range(target.col_start, target.col_end + 1)]
    rows = [row for row in rows if row is not None]
    cols = [col for col in cols if col is not None]
    if not rows or not cols:
        return None
    return min(rows), min(cols), max(rows), max(cols)


def _condition_summary(conditions: list[CsvCondition], instruction: str = "") -> str:
    if not conditions:
        return "\u6761\u4ef6\u306f\u89e3\u6c7a\u3067\u304d\u307e\u305b\u3093\u3067\u3057\u305f"
    ordered = list(conditions)
    if instruction:
        ordered.sort(
            key=lambda condition: (
                instruction.find(condition.header)
                if instruction.find(condition.header) >= 0
                else 10**9
            )
        )
    return " / ".join(
        f"{condition.header} {condition.op} {condition.value}"
        for condition in ordered
    )


def _csv_operation_label(operation: str) -> str:
    labels = {
        "sum": "\u5408\u8a08(SUM)",
        "average": "\u5e73\u5747(AVERAGE)",
        "count": "\u4ef6\u6570(COUNT)",
        "max": "\u6700\u5927(MAX)",
        "min": "\u6700\u5c0f(MIN)",
    }
    return labels.get(operation, operation)


_CSV_OPERATION_TYPES = {
    "direct_reference",
    "filter_extract",
    "aggregate",
    "reconciliation",
    "exception_detection",
    "grouping",
    "ranking",
    "derivation",
}


def _normalize_csv_operation_type(
    plan: CsvPlannerPlan,
    *,
    instruction: str,
    operation: str,
    calculation_col: Optional[int],
    conditions: list[CsvCondition],
) -> str:
    requested = str(getattr(plan, "operation_type", "") or "").strip().lower()
    aliases = {
        "target": "direct_reference",
        "workflow": "filter_extract",
        "filter": "filter_extract",
        "extract": "filter_extract",
        "calculation": "aggregate",
        "calculate": "aggregate",
        "compare": "reconciliation",
        "comparison": "reconciliation",
        "exception": "exception_detection",
        "error": "exception_detection",
        "pivot": "grouping",
        "rank": "ranking",
        "derived": "derivation",
    }
    requested = aliases.get(requested, requested)
    if requested in _CSV_OPERATION_TYPES and requested != "aggregate":
        if requested == "direct_reference" and conditions:
            return "filter_extract"
        return requested
    if operation != "none" or calculation_col is not None:
        return "aggregate"

    text = str(instruction or "").casefold()
    if any(marker in text for marker in ["不一致", "差異", "例外", "欠落", "missing", "exception", "variance"]):
        return "exception_detection"
    if any(marker in text for marker in ["照合", "突合", "一致", "比較", "reconcile", "compare", "match"]):
        return "reconciliation" if conditions else "filter_extract"
    if any(marker in text for marker in ["部門別", "月別", "グループ", "group", "pivot"]):
        return "grouping"
    if any(marker in text for marker in ["上位", "下位", "ランキング", "rank", "top", "bottom"]):
        return "ranking"
    if conditions:
        return "filter_extract"
    return "direct_reference"


def _csv_operation_sheet_suffix(operation_type: str) -> str:
    suffixes = {
        "direct_reference": "Target",
        "filter_extract": "Extract",
        "aggregate": "Aggregate",
        "reconciliation": "Reconcile",
        "exception_detection": "Exceptions",
        "grouping": "Grouping",
        "ranking": "Ranking",
        "derivation": "Derive",
    }
    return suffixes.get(operation_type, "Evidence")


def _csv_operation_title(operation_type: str, index: int) -> str:
    labels = {
        "filter_extract": "フィルター抽出",
        "aggregate": "集計確認",
        "reconciliation": "照合対象",
        "exception_detection": "例外・差異確認",
        "grouping": "グループ別確認",
        "ranking": "ランキング確認",
        "derivation": "導出確認",
    }
    return f"CSV Capture {index}: {labels.get(operation_type, '確認対象')}"


def _csv_target_ranges_for_planned_targets(
    table: CsvTable,
    plan: CsvPlannerPlan,
    *,
    conditions: list[CsvCondition],
    calculation_col: Optional[int],
    scope_to_matching_rows: bool,
    include_matching_rows: bool = True,
) -> list[CsvTargetRange]:
    max_row = len(table.rows) + 1
    max_col = len(table.headers)
    matching_indices = _matching_data_indices(table, conditions)
    targets: list[CsvTargetRange] = []

    for planned in plan.targets:
        kind = str(planned.kind or "").strip().lower()
        label = planned.label or planned.reason or planned.kind
        if kind == "column" and planned.column_name:
            col = _find_header_index(table.headers, planned.column_name)
            if col is None:
                raise ValueError(f"LLM planner returned an unknown CSV target column: {planned.column_name!r}")
            targets.append(CsvTargetRange(label or planned.column_name, 1, 1, col, col))
            if scope_to_matching_rows and matching_indices:
                for data_idx in matching_indices:
                    csv_row = data_idx + 2
                    targets.append(CsvTargetRange(label or planned.column_name, csv_row, csv_row, col, col))
            else:
                targets.append(CsvTargetRange(label or planned.column_name, 2, max_row, col, col))
        elif kind == "matching_rows" and include_matching_rows:
            for data_idx in matching_indices:
                csv_row = data_idx + 2
                targets.append(CsvTargetRange(label or f"matched row {csv_row}", csv_row, csv_row, 1, max_col))
        elif kind == "matching_rows":
            continue
        elif kind == "calculation_column":
            col = calculation_col
            if col is None and planned.column_name:
                col = _find_header_index(table.headers, planned.column_name)
            if col is None:
                continue
            targets.append(CsvTargetRange(label or table.headers[col - 1], 1, 1, col, col))
            for data_idx in matching_indices:
                csv_row = data_idx + 2
                targets.append(CsvTargetRange(label or table.headers[col - 1], csv_row, csv_row, col, col))
        else:
            # Reuse the existing converter for cell, row, and value targets.
            temp_plan = CsvPlannerPlan(targets=[planned])
            targets.extend(
                _planner_targets_to_csv_ranges(
                    table,
                    temp_plan,
                    conditions=conditions,
                    calculation_col=calculation_col,
                )
            )
    return _dedupe_csv_targets(targets)


def _csv_condition_target_ranges(
    table: CsvTable,
    conditions: list[CsvCondition],
) -> list[CsvTargetRange]:
    matching_indices = _matching_data_indices(table, conditions)
    targets: list[CsvTargetRange] = []
    for condition in conditions:
        targets.append(CsvTargetRange(f"filter header {condition.header}", 1, 1, condition.col_index, condition.col_index))
        for data_idx in matching_indices:
            csv_row = data_idx + 2
            targets.append(CsvTargetRange(f"filter value {condition.header}", csv_row, csv_row, condition.col_index, condition.col_index))
    return _dedupe_csv_targets(targets)


def _add_csv_target_outlines(
    sheet_drawings: dict[str, dict[str, list[dict]]],
    ws: openpyxl.worksheet.worksheet.Worksheet,
    targets: list[CsvTargetRange],
    row_map: dict[int, int],
    col_map: dict[int, int],
    *,
    name_prefix: str,
) -> None:
    for target_index, target in enumerate(targets, start=1):
        sheet_range = _sheet_range_for_csv_target(target, row_map, col_map)
        if not sheet_range:
            continue
        _add_csv_object_outline(
            sheet_drawings,
            ws,
            *sheet_range,
            name=f"{name_prefix} {target_index}",
        )


def _write_csv_plan_debug(
    *,
    plan_output_dir: Optional[Path],
    prefix: str,
    index: int,
    instruction: str,
    plan: CsvPlannerPlan,
    conditions: list[CsvCondition],
    operation: str,
    calculation_col: Optional[int],
    operation_type: str,
    table: CsvTable,
) -> None:
    if plan_output_dir is None:
        return
    plan_output_dir.mkdir(parents=True, exist_ok=True)
    payload = {
        "instruction": instruction,
        "planner_plan": plan.model_dump(mode="json"),
        "normalized": {
            "operation_type": operation_type,
            "operation": operation,
            "calculation_column": table.headers[calculation_col - 1] if calculation_col else "",
            "conditions": [
                {
                    "column": condition.header,
                    "operator": condition.op,
                    "value": condition.value,
                }
                for condition in conditions
            ],
            "matching_csv_rows": [idx + 2 for idx in _matching_data_indices(table, conditions)],
            "target_ranges": [
                {
                    "label": target.label,
                    "row_start": target.row_start,
                    "row_end": target.row_end,
                    "col_start": target.col_start,
                    "col_end": target.col_end,
                }
                for target in _csv_target_ranges_for_planned_targets(
                    table,
                    plan,
                    conditions=conditions,
                    calculation_col=calculation_col,
                    scope_to_matching_rows=bool(conditions),
                    include_matching_rows=False,
                )
            ],
        },
    }
    safe_prefix = _safe_sheet_title(prefix, fallback="CSV")
    out_path = plan_output_dir / f"{safe_prefix}_{index:02d}_plan.json"
    out_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def _add_csv_simple_capture_sheet(
    wb: openpyxl.Workbook,
    table: CsvTable,
    *,
    prefix: str,
    index: int,
    instruction: str,
    sheet_drawings: dict[str, dict[str, list[dict]]],
    plan: CsvPlannerPlan,
    conditions: list[CsvCondition],
    calculation_col: Optional[int],
) -> None:
    ws = wb.create_sheet(_unique_sheet_title(wb, f"{prefix}_{index:02d}_Target"))
    targets = _planner_targets_to_csv_ranges(
        table,
        plan,
        conditions=conditions,
        calculation_col=calculation_col,
    )
    row_map, col_map, _ = _write_csv_table_to_sheet(
        ws,
        table,
        title=f"CSV Capture {index}: Target",
        instruction=instruction,
        notes=[],
        start_row=3,
        write_metadata=False,
    )
    _add_csv_annotation_textbox(
        sheet_drawings,
        ws,
        top_row=3,
        name=f"CSV Annotation {index}",
        text=plan.target_comment or plan.interpretation,
    )
    for target in targets:
        sheet_range = _sheet_range_for_csv_target(target, row_map, col_map)
        if sheet_range:
            _add_csv_object_outline(
                sheet_drawings,
                ws,
                *sheet_range,
                name=f"CSV Range {index}",
            )
    if not targets:
        ws.cell(row=3, column=2).value = "No matching row/cell/column was found."


def _add_csv_operation_capture_sheet(
    wb: openpyxl.Workbook,
    table: CsvTable,
    *,
    prefix: str,
    index: int,
    instruction: str,
    sheet_drawings: dict[str, dict[str, list[dict]]],
    plan: CsvPlannerPlan,
    conditions: list[CsvCondition],
    calc_col: Optional[int],
    operation: str,
    operation_type: str,
) -> None:
    matching_indices = _matching_data_indices(table, conditions)
    start_col = 2
    suffix = _csv_operation_sheet_suffix(operation_type)
    ws = wb.create_sheet(_unique_sheet_title(wb, f"{prefix}_{index:02d}_{suffix}"))

    def _write_block(
        *,
        title: str,
        comment: str,
        top_row: int,
        data_indices: Optional[list[int]] = None,
    ) -> tuple[dict[int, int], dict[int, int], int]:
        table_start_row = top_row + 2
        if comment:
            _add_csv_annotation_textbox(
                sheet_drawings,
                ws,
                top_row=table_start_row,
                name=f"{title} Annotation",
                text=comment,
            )
        return _write_csv_table_to_sheet(
            ws,
            table,
            title=title,
            instruction=instruction,
            notes=[comment] if comment else [],
            data_indices=data_indices,
            title_row=top_row,
            start_row=table_start_row,
            start_col=start_col,
            write_metadata=False,
        )

    section_top = 1
    title_prefix = _csv_operation_title(operation_type, index)

    if conditions:
        row_map, col_map, last_row = _write_block(
            title=f"{title_prefix}: 抽出条件",
            comment=plan.step1_comment or f"抽出条件: {_condition_summary(conditions, instruction)}",
            top_row=section_top,
        )
        _add_csv_target_outlines(
            sheet_drawings,
            ws,
            _csv_condition_target_ranges(table, conditions),
            row_map,
            col_map,
            name_prefix=f"CSV Filter Condition {index}",
        )
        section_top = last_row + 3

    result_comment = plan.step2_comment or plan.interpretation or "条件に一致した行を確認します。"
    result_data_indices = matching_indices if conditions else None
    row_map, col_map, last_row = _write_block(
        title=f"{title_prefix}: 抽出結果" if conditions else title_prefix,
        comment=result_comment,
        data_indices=result_data_indices,
        top_row=section_top,
    )
    if conditions:
        row_targets = [
            CsvTargetRange(f"matched row {data_idx + 2}", data_idx + 2, data_idx + 2, 1, len(table.headers))
            for data_idx in matching_indices
        ]
        _add_csv_target_outlines(
            sheet_drawings,
            ws,
            row_targets,
            row_map,
            col_map,
            name_prefix=f"CSV Matched Row {index}",
        )
    section_top = last_row + 3

    target_ranges = _csv_target_ranges_for_planned_targets(
        table,
        plan,
        conditions=conditions,
        calculation_col=calc_col,
        scope_to_matching_rows=bool(conditions),
        include_matching_rows=False,
    )
    if target_ranges:
        target_comment = (
            plan.target_comment
            or plan.step3_comment
            or "確認対象の列・セルを示します。"
        )
        row_map, col_map, last_row = _write_block(
            title=f"{title_prefix}: 確認対象",
            comment=target_comment,
            data_indices=result_data_indices,
            top_row=section_top,
        )
        _add_csv_target_outlines(
            sheet_drawings,
            ws,
            target_ranges,
            row_map,
            col_map,
            name_prefix=f"CSV Display Target {index}",
        )
        section_top = last_row + 3

    if operation != "none" and calc_col:
        calc_comment = plan.step3_comment or f"{table.headers[calc_col - 1]}列を{_csv_operation_label(operation)}の対象にします。"
        row_map, col_map, last_row = _write_block(
            title=f"{title_prefix}: 計算対象範囲",
            comment=calc_comment,
            data_indices=result_data_indices,
            top_row=section_top,
        )
        calc_targets = [CsvTargetRange(table.headers[calc_col - 1], 1, 1, calc_col, calc_col)]
        calc_targets.extend(
            CsvTargetRange(table.headers[calc_col - 1], data_idx + 2, data_idx + 2, calc_col, calc_col)
            for data_idx in matching_indices
        )
        _add_csv_target_outlines(
            sheet_drawings,
            ws,
            calc_targets,
            row_map,
            col_map,
            name_prefix=f"CSV Calculation Range {index}",
        )
        section_top = last_row + 3

        result_comment = plan.step4_comment or f"{_csv_operation_label(operation)}結果を表示します。"
        row_map, col_map, last_row = _write_block(
            title=f"{title_prefix}: 計算結果",
            comment=result_comment,
            data_indices=result_data_indices,
            top_row=section_top,
        )
        sheet_col = col_map[calc_col]
        data_rows = [row_map.get(data_idx + 2) for data_idx in matching_indices]
        data_rows = [row for row in data_rows if row is not None]
        result_row = last_row + 2
        label_cell = ws.cell(row=result_row, column=start_col)
        result_cell = ws.cell(row=result_row, column=start_col + 1)
        label_cell.value = f"{_csv_operation_label(operation)}結果"
        label_cell.font = Font(bold=True)
        if data_rows:
            calc_letter = get_column_letter(sheet_col)
            calc_range = f"{calc_letter}{min(data_rows)}:{calc_letter}{max(data_rows)}"
            formula_name = {
                "sum": "SUM",
                "average": "AVERAGE",
                "count": "COUNT",
                "max": "MAX",
                "min": "MIN",
            }.get(operation)
            result_cell.value = f"={formula_name}({calc_range})" if formula_name else ""
            result_cell.number_format = "#,##0.00"
            _add_csv_object_outline(
                sheet_drawings,
                ws,
                min(data_rows),
                sheet_col,
                max(data_rows),
                sheet_col,
                name=f"CSV Calculation Source {index}",
            )
        else:
            result_cell.value = 0
        result_cell.font = Font(bold=True)
        _add_csv_object_outline(
            sheet_drawings,
            ws,
            result_row,
            start_col + 1,
            result_row,
            start_col + 1,
            name=f"CSV Calculation Result {index}",
        )


def _add_csv_workflow_capture_sheets(
    wb: openpyxl.Workbook,
    table: CsvTable,
    *,
    prefix: str,
    index: int,
    instruction: str,
    sheet_drawings: dict[str, dict[str, list[dict]]],
    plan: CsvPlannerPlan,
    conditions: list[CsvCondition],
    calc_col: Optional[int],
    operation: str,
) -> None:
    matching_indices = _matching_data_indices(table, conditions)
    operation_text = _csv_operation_label(operation)
    start_col = 2

    ws = wb.create_sheet(_unique_sheet_title(wb, f"{prefix}_{index:02d}_Workflow"))

    def _write_step(
        *,
        title: str,
        notes: list[str],
        top_row: int,
        data_indices: Optional[list[int]] = None,
    ) -> tuple[dict[int, int], dict[int, int], int]:
        table_start_row = top_row + 2
        _add_csv_annotation_textbox(
            sheet_drawings,
            ws,
            top_row=table_start_row,
            name=f"{title} Annotation",
            text="\n".join(notes),
        )
        return _write_csv_table_to_sheet(
            ws,
            table,
            title=title,
            instruction=instruction,
            notes=notes,
            data_indices=data_indices,
            title_row=top_row,
            start_row=table_start_row,
            start_col=start_col,
            write_metadata=False,
        )

    section_top = 1
    row_map, col_map, last_row = _write_step(
        title=f"CSV Capture {index}: Step 1 \u30d5\u30a3\u30eb\u30bf\u30fc\u6761\u4ef6\u306e\u78ba\u8a8d",
        notes=[plan.step1_comment or plan.interpretation],
        top_row=section_top,
    )
    for condition in conditions:
        sheet_col = col_map.get(condition.col_index)
        sheet_row = row_map.get(1)
        if sheet_col and sheet_row:
            _add_csv_object_outline(
                sheet_drawings,
                ws,
                sheet_row,
                sheet_col,
                sheet_row,
                sheet_col,
                name=f"CSV Filter Header {index}",
            )

    section_top = last_row + 3
    row_map, col_map, last_row = _write_step(
        title=f"CSV Capture {index}: Step 2 \u30d5\u30a3\u30eb\u30bf\u30fc\u5f8c\u306e\u5bfe\u8c61\u884c",
        notes=[plan.step2_comment or plan.interpretation],
        data_indices=matching_indices,
        top_row=section_top,
    )
    for data_idx in matching_indices:
        csv_row = data_idx + 2
        sheet_row = row_map.get(csv_row)
        if sheet_row:
            _add_csv_object_outline(
                sheet_drawings,
                ws,
                sheet_row,
                start_col,
                sheet_row,
                start_col + len(table.headers) - 1,
                name=f"CSV Filtered Row {index}",
            )

    section_top = last_row + 3
    row_map, col_map, last_row = _write_step(
        title=f"CSV Capture {index}: Step 3 \u8a08\u7b97\u5bfe\u8c61\u7bc4\u56f2",
        notes=[plan.step3_comment or plan.interpretation],
        data_indices=matching_indices,
        top_row=section_top,
    )
    if calc_col:
        sheet_col = col_map.get(calc_col)
        header_row = row_map.get(1)
        data_rows = [row_map.get(data_idx + 2) for data_idx in matching_indices]
        data_rows = [row for row in data_rows if row is not None]
        if sheet_col and header_row:
            _add_csv_object_outline(
                sheet_drawings,
                ws,
                header_row,
                sheet_col,
                header_row,
                sheet_col,
                name=f"CSV Calculation Header {index}",
            )
        for sheet_row in data_rows:
            _add_csv_object_outline(
                sheet_drawings,
                ws,
                sheet_row,
                sheet_col,
                sheet_row,
                sheet_col,
                name=f"CSV Calculation Cell {index}",
            )

    section_top = last_row + 3
    row_map, col_map, last_row = _write_step(
        title=f"CSV Capture {index}: Step 4 \u8a08\u7b97\u7d50\u679c",
        notes=[plan.step4_comment or plan.interpretation],
        data_indices=matching_indices,
        top_row=section_top,
    )
    if calc_col:
        sheet_col = col_map[calc_col]
        data_start = row_map.get(matching_indices[0] + 2) if matching_indices else None
        data_end = row_map.get(matching_indices[-1] + 2) if matching_indices else None
        result_row = last_row + 2
        label_cell = ws.cell(row=result_row, column=start_col)
        result_cell = ws.cell(row=result_row, column=start_col + 1)
        label_cell.value = f"{operation_text}\u7d50\u679c"
        label_cell.font = Font(bold=True)
        if data_start and data_end:
            calc_letter = get_column_letter(sheet_col)
            calc_range = f"{calc_letter}{data_start}:{calc_letter}{data_end}"
            formula_name = {
                "sum": "SUM",
                "average": "AVERAGE",
                "count": "COUNT",
                "max": "MAX",
                "min": "MIN",
            }.get(operation)
            if formula_name:
                result_cell.value = f"={formula_name}({calc_range})"
                result_cell.number_format = '#,##0.00'
            else:
                result_cell.value = ""
            _add_csv_object_outline(
                sheet_drawings,
                ws,
                data_start,
                sheet_col,
                data_end,
                sheet_col,
                name=f"CSV Result Source {index}",
            )
        else:
            result_cell.value = 0
        result_cell.font = Font(bold=True)
        _add_csv_object_outline(
            sheet_drawings,
            ws,
            result_row,
            start_col + 1,
            result_row,
            start_col + 1,
            name=f"CSV Result Cell {index}",
        )


def capture_insert_csv_sheet(
    excel_path: str,
    csv_path: str,
    instructions: str | list[str],
    output_excel_path: Optional[str] = None,
    output_excel_sheet_prefix: str = "CSV_Capture",
    csv_interpretation_llm: Any = None,
) -> Path:
    """
    Convert CSV instructions into Excel capture sheets with red DrawingML objects.

    Direct row/cell/column/value instructions create one target sheet. Filter +
    calculation instructions create one workflow sheet that stacks setup,
    filtered rows, calculation range, and result sections vertically.
    """
    excel_path_p = Path(excel_path)
    output_path = Path(output_excel_path) if output_excel_path else excel_path_p
    csv_path_p = Path(csv_path)
    instruction_list = [instructions] if isinstance(instructions, str) else list(instructions)
    table = _read_csv_table(csv_path_p)
    planner_llm = csv_interpretation_llm or build_llm(model=os.getenv("CAPTURE_LLM_MODEL", "gpt-5.4"))
    plan_output_dir = output_path.parent / "csv_plans"

    if excel_path_p.exists():
        wb = openpyxl.load_workbook(excel_path_p)
    else:
        wb = openpyxl.Workbook()

    prefix = _safe_sheet_title(output_excel_sheet_prefix, fallback="CSV_Capture")
    _remove_prefixed_sheets(wb, prefix)
    sheet_drawings: dict[str, dict[str, list[dict]]] = {}

    raw_ws = wb.create_sheet(_unique_sheet_title(wb, f"{prefix}_Raw"))
    _write_csv_table_to_sheet(
        raw_ws,
        table,
        title="CSV Raw Data",
        instruction=f"Source: {csv_path_p.name}",
        notes=[],
        start_row=3,
        write_metadata=False,
    )
    _add_csv_annotation_textbox(
        sheet_drawings,
        raw_ws,
        top_row=3,
        name="CSV Raw Annotation",
        text=(
            f"\u30bd\u30fc\u30b9: {csv_path_p.name}\n"
            f"\u6587\u5b57\u30b3\u30fc\u30c9: {table.encoding}\n"
            f"\u533a\u5207\u308a\u6587\u5b57: {repr(table.delimiter)}"
        ),
    )

    for idx, instruction in enumerate(instruction_list, start=1):
        plan = _plan_csv_instruction_with_llm(
            llm=planner_llm,
            table=table,
            instruction=instruction,
        )
        conditions = _planner_conditions_to_csv_conditions(table, plan)
        operation = _normalize_csv_operation(plan.operation)
        calculation_col = _planner_calculation_column(table, plan)
        if operation == "count" and calculation_col is None and table.headers:
            calculation_col = 1
        if operation in {"sum", "average", "max", "min"} and calculation_col is None:
            raise ValueError(
                f"LLM planner did not resolve a calculation column for instruction: {instruction!r}"
            )
        operation_type = _normalize_csv_operation_type(
            plan,
            instruction=instruction,
            operation=operation,
            calculation_col=calculation_col,
            conditions=conditions,
        )
        _write_csv_plan_debug(
            plan_output_dir=plan_output_dir,
            prefix=prefix,
            index=idx,
            instruction=instruction,
            plan=plan,
            conditions=conditions,
            operation=operation,
            calculation_col=calculation_col,
            operation_type=operation_type,
            table=table,
        )
        if operation_type == "direct_reference":
            _add_csv_simple_capture_sheet(
                wb,
                table,
                prefix=prefix,
                index=idx,
                instruction=instruction,
                sheet_drawings=sheet_drawings,
                plan=plan,
                conditions=conditions,
                calculation_col=calculation_col,
            )
        else:
            _add_csv_operation_capture_sheet(
                wb,
                table,
                prefix=prefix,
                index=idx,
                instruction=instruction,
                sheet_drawings=sheet_drawings,
                plan=plan,
                conditions=conditions,
                calc_col=calculation_col,
                operation=operation,
                operation_type=operation_type,
            )

    if "Sheet" in wb.sheetnames and len(wb.sheetnames) > 1:
        default_ws = wb["Sheet"]
        if default_ws.max_row == 1 and default_ws.max_column == 1 and default_ws["A1"].value is None:
            wb.remove(default_ws)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    if sheet_drawings:
        _add_sheet_shapes_to_excel(output_path, sheet_drawings, output_path)
    print(f"CSV capture Excel saved: {output_path}")
    return output_path


def _add_annotation_capture_sheets_to_workbook(
    wb: openpyxl.Workbook,
    *,
    captures: list[dict[str, Any]],
    sheet_drawings: dict[str, dict[str, list[dict[str, Any]]]],
    row_height_pt: float = 15.0,
    margin_rows: int = 2,
    annotation_column: str = "A",
    image_column: str = "B",
    sheet_name_prefix: str = "Capture",
    use_shape_overlay: bool = True,
    use_textbox_annotation: bool = True,
) -> int:
    added = 0
    for capture_index, capture in enumerate(captures, start=1):
        annotation_result = capture.get("annotation_result")
        if not isinstance(annotation_result, AnnotationResult):
            continue
        image_path = Path(capture.get("image_path") or annotation_result.original_image_path or annotation_result.image_path)
        if not image_path.exists():
            continue
        requested_sheet_name = str(capture.get("sheet_name") or f"{sheet_name_prefix} {capture_index}")
        sheet_name = _unique_sheet_title(wb, requested_sheet_name[:31])
        ws = wb.create_sheet(title=sheet_name)
        added += 1
        ws.sheet_view.showGridLines = False
        ws.sheet_format.defaultRowHeight = row_height_pt
        ws.column_dimensions[annotation_column].width = 62
        ws.column_dimensions[image_column].width = 120
        ws.freeze_panes = "B1"

        ws[f"{annotation_column}1"] = str(capture.get("description") or requested_sheet_name)
        ws[f"{annotation_column}1"].font = Font(bold=True, color="404040")
        ws[f"{annotation_column}1"].alignment = Alignment(wrap_text=True, vertical="top")

        img_path_for_excel = image_path
        if not use_shape_overlay:
            img_path_for_excel = Path(annotation_result.image_path)
        img = XLImage(str(img_path_for_excel))

        original_width = annotation_result.image_width
        original_height = annotation_result.image_height
        if original_width <= 0 or original_height <= 0:
            with Image.open(image_path) as pil_im:
                original_width, original_height = pil_im.size

        max_width_px = 900
        scale = 1.0
        if getattr(img, "width", None) and img.width > max_width_px:
            scale = max_width_px / float(img.width)
            img.width = int(img.width * scale)
            img.height = int(img.height * scale)

        start_row = 1
        ws.add_image(img, f"{image_column}{start_row}")

        height_px = int(getattr(img, "height", 0) or 0)
        height_pt = (height_px * 72.0) / 96.0 if height_px > 0 else 300.0
        rows_needed = max(1, int((height_pt / row_height_pt) + margin_rows))
        for row_num in range(start_row, start_row + rows_needed + 2):
            ws.row_dimensions[row_num].height = row_height_pt

        sheet_shapes: list[dict[str, Any]] = []
        sheet_textboxes: list[dict[str, Any]] = []
        next_annotation_row = 3
        sorted_annotations = sorted(
            annotation_result.annotations,
            key=lambda item: (item.box.y1, item.box.x1),
        )
        for ann_index, ann in enumerate(sorted_annotations, start=1):
            target_row = _pixel_y_to_excel_row(
                pixel_y=ann.box.y1,
                image_start_row=start_row,
                image_height_px=original_height,
                rows_for_image=max(1, rows_needed - margin_rows),
            )
            annotation_text = _annotation_display_text(ann)

            if use_textbox_annotation:
                annotation_textbox_width_px = 420
                textbox_rows = _estimate_textbox_rows(
                    annotation_text,
                    width_px=annotation_textbox_width_px,
                    min_rows=4,
                )
                target_row = max(target_row, next_annotation_row)
                next_annotation_row = target_row + textbox_rows + 1
                ann_col_idx = ord(annotation_column.upper()) - ord("A")
                sheet_textboxes.append(
                    {
                        "name": f"{sheet_name} Annotation {ann_index}",
                        "from_col": ann_col_idx,
                        "from_col_off": 0,
                        "from_row": target_row - 1,
                        "from_row_off": 0,
                        "to_col": ann_col_idx,
                        "to_col_off": int(annotation_textbox_width_px * 9525),
                        "to_row": target_row - 1 + textbox_rows,
                        "to_row_off": 0,
                        "text": annotation_text,
                        "font_size_pt": 10,
                        "font_color": "FF0000",
                        "fill_color": "FFFFCC",
                        "line_color": "000000",
                    }
                )
            else:
                cell = ws[f"{annotation_column}{target_row}"]
                cell.value = annotation_text
                cell.alignment = Alignment(wrap_text=True, vertical="top")
                cell.font = Font(color="FF0000", bold=True)

            if use_shape_overlay:
                box_x1 = int(ann.box.x1 * scale)
                box_y1 = int(ann.box.y1 * scale)
                box_x2 = max(box_x1 + 1, int(ann.box.x2 * scale))
                box_y2 = max(box_y1 + 1, int(ann.box.y2 * scale))
                image_col_idx = ord(image_column.upper()) - ord("A")
                from_col_idx, from_col_off, from_row_idx, from_row_off = _excel_marker_from_image_offset(
                    ws,
                    start_col_idx=image_col_idx,
                    start_row_idx=start_row - 1,
                    x_px=box_x1,
                    y_px=box_y1,
                )
                to_col_idx, to_col_off, to_row_idx, to_row_off = _excel_marker_from_image_offset(
                    ws,
                    start_col_idx=image_col_idx,
                    start_row_idx=start_row - 1,
                    x_px=box_x2,
                    y_px=box_y2,
                )
                sheet_shapes.append(
                    {
                        "name": f"{sheet_name} Rectangle {ann_index}",
                        "from_col": from_col_idx,
                        "from_col_off": from_col_off,
                        "from_row": from_row_idx,
                        "from_row_off": from_row_off,
                        "to_col": to_col_idx,
                        "to_col_off": to_col_off,
                        "to_row": to_row_idx,
                        "to_row_off": to_row_off,
                        "line_color": "FF0000",
                        "line_width_emu": 38100,
                    }
                )

        sheet_drawings[sheet_name] = {"shapes": sheet_shapes, "textboxes": sheet_textboxes}
    return added


def _add_csv_capture_sheets_to_workbook(
    wb: openpyxl.Workbook,
    *,
    csv_path: str | Path,
    instructions: str | list[str],
    sheet_drawings: dict[str, dict[str, list[dict[str, Any]]]],
    output_excel_sheet_prefix: str = "CSV_Capture",
    csv_interpretation_llm: Any = None,
    plan_output_dir: Optional[Path] = None,
    include_raw_sheet: bool = True,
) -> int:
    csv_path_p = Path(csv_path)
    instruction_list = [instructions] if isinstance(instructions, str) else list(instructions)
    table = _read_csv_table(csv_path_p)
    planner_llm = csv_interpretation_llm or build_llm(model=os.getenv("CAPTURE_LLM_MODEL", "gpt-5.4"))
    prefix = _safe_sheet_title(output_excel_sheet_prefix, fallback="CSV_Capture")
    added = 0

    if include_raw_sheet:
        raw_ws = wb.create_sheet(_unique_sheet_title(wb, f"{prefix}_Raw"))
        added += 1
        _write_csv_table_to_sheet(
            raw_ws,
            table,
            title="CSV Raw Data",
            instruction=f"Source: {csv_path_p.name}",
            notes=[],
            start_row=3,
            write_metadata=False,
        )
        _add_csv_annotation_textbox(
            sheet_drawings,
            raw_ws,
            top_row=3,
            name="CSV Raw Annotation",
            text=(
                f"\u30bd\u30fc\u30b9: {csv_path_p.name}\n"
                f"\u6587\u5b57\u30b3\u30fc\u30c9: {table.encoding}\n"
                f"\u533a\u5207\u308a\u6587\u5b57: {repr(table.delimiter)}"
            ),
        )

    for idx, instruction in enumerate(instruction_list, start=1):
        before = len(wb.sheetnames)
        plan = _plan_csv_instruction_with_llm(
            llm=planner_llm,
            table=table,
            instruction=instruction,
        )
        conditions = _planner_conditions_to_csv_conditions(table, plan)
        operation = _normalize_csv_operation(plan.operation)
        calculation_col = _planner_calculation_column(table, plan)
        if operation == "count" and calculation_col is None and table.headers:
            calculation_col = 1
        if operation in {"sum", "average", "max", "min"} and calculation_col is None:
            raise ValueError(
                f"LLM planner did not resolve a calculation column for instruction: {instruction!r}"
            )
        operation_type = _normalize_csv_operation_type(
            plan,
            instruction=instruction,
            operation=operation,
            calculation_col=calculation_col,
            conditions=conditions,
        )
        _write_csv_plan_debug(
            plan_output_dir=plan_output_dir,
            prefix=prefix,
            index=idx,
            instruction=instruction,
            plan=plan,
            conditions=conditions,
            operation=operation,
            calculation_col=calculation_col,
            operation_type=operation_type,
            table=table,
        )
        if operation_type == "direct_reference":
            _add_csv_simple_capture_sheet(
                wb,
                table,
                prefix=prefix,
                index=idx,
                instruction=instruction,
                sheet_drawings=sheet_drawings,
                plan=plan,
                conditions=conditions,
                calculation_col=calculation_col,
            )
        else:
            _add_csv_operation_capture_sheet(
                wb,
                table,
                prefix=prefix,
                index=idx,
                instruction=instruction,
                sheet_drawings=sheet_drawings,
                plan=plan,
                conditions=conditions,
                calc_col=calculation_col,
                operation=operation,
                operation_type=operation_type,
            )
        added += max(0, len(wb.sheetnames) - before)
    return added


def create_evidence_workbook_from_items(
    *,
    output_excel_path: str | Path,
    items: list[dict[str, Any]],
    row_height_pt: float = 15.0,
    margin_rows: int = 2,
    annotation_column: str = "A",
    image_column: str = "B",
    use_shape_overlay: bool = True,
    use_textbox_annotation: bool = True,
    csv_interpretation_llm: Any = None,
) -> Path:
    """Create one evidence workbook from mixed image/PDF-page captures and CSV captures."""
    output_path = Path(output_excel_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    if wb.sheetnames:
        wb.remove(wb[wb.sheetnames[0]])
    sheet_drawings: dict[str, dict[str, list[dict[str, Any]]]] = {}
    added = 0

    for index, item in enumerate(items, start=1):
        item_type = str(item.get("type") or "").lower()
        if item_type == "csv":
            prefix = str(item.get("sheet_prefix") or f"CSV_{index:02d}")
            added += _add_csv_capture_sheets_to_workbook(
                wb,
                csv_path=item["csv_path"],
                instructions=item.get("instructions") or item.get("instruction") or "",
                sheet_drawings=sheet_drawings,
                output_excel_sheet_prefix=prefix,
                csv_interpretation_llm=csv_interpretation_llm,
                plan_output_dir=output_path.parent / "csv_plans",
            )
        elif item_type in {"image", "vision"}:
            captures = item.get("captures") or []
            if isinstance(captures, dict):
                captures = [captures]
            added += _add_annotation_capture_sheets_to_workbook(
                wb,
                captures=list(captures),
                sheet_drawings=sheet_drawings,
                row_height_pt=row_height_pt,
                margin_rows=margin_rows,
                annotation_column=annotation_column,
                image_column=image_column,
                sheet_name_prefix=str(item.get("sheet_name_prefix") or f"Evidence_{index:02d}"),
                use_shape_overlay=use_shape_overlay,
                use_textbox_annotation=use_textbox_annotation,
            )

    if added == 0:
        ws = wb.create_sheet(title="Evidence")
        ws["A1"] = "No capture annotations were available."
    if "Sheet" in wb.sheetnames and len(wb.sheetnames) > 1:
        default_ws = wb["Sheet"]
        if default_ws.max_row == 1 and default_ws.max_column == 1 and default_ws["A1"].value is None:
            wb.remove(default_ws)

    wb.save(output_path)
    if sheet_drawings:
        _add_sheet_shapes_to_excel(output_path, sheet_drawings, output_path)
    return output_path


# %%
def capture_insert_sheet(
    excel_path: str,
    images_dir: str = "data/input/sample_image",
    phrases_to_box: Optional[dict[str, list[str]]] = None,
    row_height_pt: float = 15.0,
    margin_rows: int = 2,
    output_excel_path: Optional[str] = None,
    output_excel_sheet_name: str = "キャプチャ",
    max_workers: int = 3,
    use_shape_overlay: bool = False,
    use_textbox_annotation: bool = False,
) -> Path:
    """
    画像をExcelに貼り付け、LLMでアノテーションを検出してA列にテキストを挿入する。

    Args:
        excel_path: 入力Excelファイルパス
        images_dir: 画像フォルダ
        phrases_to_box: 画像ファイル名→検出対象フレーズのマッピング
        row_height_pt: 行の高さ（pt）
        margin_rows: 画像間のマージン行数
        output_excel_path: 出力Excelパス（Noneなら入力ファイルを上書き）
        output_excel_sheet_name: 出力シート名
        max_workers: 並列処理のワーカー数（デフォルト3）
        use_shape_overlay: Trueの場合、画像に赤枠を埋め込む代わりに、
                          元画像をExcelに貼り付けてExcelの図形で赤枠をオーバーレイする。
        use_textbox_annotation: Trueの場合、アノテーションをセルに直接書き込む代わりに、
                               テキストボックス図形として配置する。
    """
    phrases_to_box = phrases_to_box or {}
    llm_complex = build_llm(model=os.getenv("CAPTURE_LLM_MODEL", "gpt-5.4")) if phrases_to_box else None
    output_path = add_capture_sheet_with_images(
        excel_path,
        images_dir=images_dir,
        row_height_pt=row_height_pt,
        margin_rows=margin_rows,
        annotate_phrases=phrases_to_box,
        annotate_llm=llm_complex,  # Vision対応モデル
        annotate_output_dir="data/output/annotated_capture",
        annotate_max_iters=3,
        output_excel_path=output_excel_path,
        output_excel_sheet_name=output_excel_sheet_name,
        max_workers=max_workers,
        use_shape_overlay=use_shape_overlay,
        use_textbox_annotation=use_textbox_annotation,
    )
    print(f"キャプチャ付きExcelを出力しました: {output_path}")
    return output_path


if __name__ == "__main__":
    file_path = "data/input/複数シート型1_セクション別シート.xlsx"
    # 例: 画像内にこれらの文言が含まれていたら赤枠を付ける
    phrases_to_box = {
        "仕訳定義書__p001.png": [
            "<借⽅勘定科⽬についての特別ルール>",
        ],
        "invoice_pattern5_slight_texture.png": [
            "<合計金額を表す箇所>",
            "<押印が含まれる箇所>",
        ],
    }

    output_path = capture_insert_sheet(
        file_path,
        phrases_to_box=phrases_to_box,
        output_excel_path="data/output/複数シート型1_セクション別シート__capture.xlsx",
    )
    print(f"Completed!")

# %%
