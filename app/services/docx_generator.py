from __future__ import annotations

import json
import os
import shutil
import tempfile
import textwrap
import uuid
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from docx.shared import Cm, Pt, Length

try:
    from graphviz import Digraph
except ImportError as graphviz_import_error:  # pragma: no cover - handled at runtime
    Digraph = None  # type: ignore[assignment]
    _GRAPHVIZ_IMPORT_ERROR = graphviz_import_error
else:
    _GRAPHVIZ_IMPORT_ERROR = None
from xml.sax.saxutils import escape

DEFAULT_FONT_NAME = "Times New Roman"
DEFAULT_FONT_SIZE = Pt(13)
TITLE_FONT_SIZE = Pt(14)
LINE_SPACING = 1.15
_TAG_DRAWING = qn("w:drawing")
_TAG_INLINE = qn("wp:inline")
_TAG_DOC_PR = qn("wp:docPr")
_TAG_BLIP = qn("a:blip")
WRAP_DISTANCE = 114_300  # 0.125 inch in EMUs
EMUS_PER_INCH = 914_400
A4_WIDTH_LENGTH = Cm(21)
A4_HEIGHT_LENGTH = Cm(29.7)
A4_WIDTH_EMU = int(A4_WIDTH_LENGTH)
A4_HEIGHT_EMU = int(A4_HEIGHT_LENGTH)
_TAG_EXTENT = qn("wp:extent")
ADDITIONAL_STYLE_MAP: Dict[str, Dict[str, Any]] = {
    "document title": {
        "alignment": WD_ALIGN_PARAGRAPH.CENTER,
        "font_size": TITLE_FONT_SIZE,
        "bold": True,
    },
    "section or subsection": {
        "alignment": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "bold": True,
    },
    "salutation": {
        "alignment": WD_ALIGN_PARAGRAPH.LEFT,
        "italic": True,
    },
    "signing section": {
        "alignment": WD_ALIGN_PARAGRAPH.RIGHT,
        "bold": True,
    },
    "signing with location and date": {
        "alignment": WD_ALIGN_PARAGRAPH.RIGHT,
        "italic": True,
    },
    "location and date": {
        "alignment": WD_ALIGN_PARAGRAPH.RIGHT,
        "italic": True,
    },
    "contact and information": {
        "alignment": WD_ALIGN_PARAGRAPH.LEFT,
    },
}


class DocumentGenerationError(Exception):
    """Raised when DOCX generation fails."""


def _iter_children(element) -> Iterable[Any]:
    iterator = getattr(element, "iterchildren", None)
    return iterator() if callable(iterator) else []


def _find_child(element, tag) -> Optional[Any]:
    for child in _iter_children(element):
        if getattr(child, "tag", None) == tag:
            return child
    return None


def _find_descendant(element, tag) -> Optional[Any]:
    iterator = getattr(element, "iter", None)
    if not callable(iterator):
        return None
    for descendant in iterator():
        if descendant is element:
            continue
        if getattr(descendant, "tag", None) == tag:
            return descendant
    return None


def _determine_image_alignment(image_payload: Dict[str, Any]) -> str:
    explicit = str(image_payload.get("align", "")).strip().lower()
    if explicit in {"left", "right", "center"}:
        return explicit

    position = image_payload.get("position_emu") or {}
    left = float(position.get("left", 0) or 0)
    width = float(position.get("width", 0) or 0)
    page = image_payload.get("page_size_emu") or {}
    page_width = float(page.get("width", 0) or 0)

    if not page_width:
        return "left"

    image_center = left + width / 2.0
    page_center = page_width / 2.0

    if abs(image_center - page_center) <= max(width * 0.1, 10_000):
        return "center"
    if image_center < page_center:
        return "left"
    return "right"


def _set_default_styles(document: Document) -> None:
    normal_style = document.styles["Normal"]
    normal_font = normal_style.font
    normal_font.name = DEFAULT_FONT_NAME
    normal_font.size = DEFAULT_FONT_SIZE
    normal_font.bold = False

    _set_style_fonts(normal_style.element)

    paragraph_format = normal_style.paragraph_format
    paragraph_format.line_spacing = LINE_SPACING
    # 
    for section in document.sections:
        section.page_width = A4_WIDTH_LENGTH
        section.page_height = A4_HEIGHT_LENGTH
        section.top_margin = Cm(2)
        section.bottom_margin = Cm(2)
        section.left_margin = Cm(3)
        section.right_margin = Cm(2)
        section.orientation = WD_ORIENT.PORTRAIT


def _ensure_r_pr(element) -> Any:
    r_pr = element.rPr
    if r_pr is None:
        r_pr = OxmlElement("w:rPr")
        element.append(r_pr)
    return r_pr


def _set_style_fonts(style_element) -> None:
    r_pr = _ensure_r_pr(style_element)
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.append(r_fonts)
    r_fonts.set(qn("w:ascii"), DEFAULT_FONT_NAME)
    r_fonts.set(qn("w:hAnsi"), DEFAULT_FONT_NAME)
    r_fonts.set(qn("w:eastAsia"), DEFAULT_FONT_NAME)


def _apply_run_format(run, font_size: Pt = DEFAULT_FONT_SIZE, *, bold: bool = False, underline: bool = False, italic: bool = False) -> None:
    font = run.font
    font.name = DEFAULT_FONT_NAME
    font.size = font_size
    font.bold = bold
    font.underline = underline
    font.italic = italic

    r_pr = _ensure_r_pr(run._element)
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.append(r_fonts)
    r_fonts.set(qn("w:ascii"), DEFAULT_FONT_NAME)
    r_fonts.set(qn("w:hAnsi"), DEFAULT_FONT_NAME)
    r_fonts.set(qn("w:eastAsia"), DEFAULT_FONT_NAME)

def _format_paragraph(paragraph, alignment: WD_ALIGN_PARAGRAPH) -> None:
    paragraph.alignment = alignment
    paragraph.paragraph_format.line_spacing = LINE_SPACING


def _clear_paragraph(paragraph) -> None:
    p = paragraph._p
    for child in list(p):
        if getattr(child, "tag", None) == qn("w:pPr"):
            continue
        p.remove(child)


def _add_national_header(document: Document) -> None:
    header_1 = document.add_paragraph()
    run_1 = header_1.add_run("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM")
    _apply_run_format(run_1, TITLE_FONT_SIZE, bold=True)
    _format_paragraph(header_1, WD_ALIGN_PARAGRAPH.CENTER)

    header_2 = document.add_paragraph()
    run_2 = header_2.add_run("Độc lập - Tự do - Hạnh phúc")
    _apply_run_format(run_2, DEFAULT_FONT_SIZE, bold=True, underline=True)
    _format_paragraph(header_2, WD_ALIGN_PARAGRAPH.CENTER)


def _get_style_overrides(additional: Optional[str]) -> Dict[str, Any]:
    if not additional:
        return {}
    return ADDITIONAL_STYLE_MAP.get(additional.lower(), {})


def _add_title(document: Document, text: str, additional: Optional[str]) -> None:
    overrides = _get_style_overrides(additional)
    paragraph = document.add_paragraph()

    font_size = overrides.get("font_size", TITLE_FONT_SIZE)
    bold = overrides.get("bold", True)
    alignment = overrides.get("alignment", WD_ALIGN_PARAGRAPH.CENTER)

    run = paragraph.add_run(text)
    _apply_run_format(run, font_size, bold=bold)
    _format_paragraph(paragraph, alignment)


def _add_paragraphs(document: Document, texts: Iterable[str], additional: Optional[str]) -> None:
    overrides = _get_style_overrides(additional)
    font_size = overrides.get("font_size", DEFAULT_FONT_SIZE)
    bold = overrides.get("bold", False)
    italic = overrides.get("italic", False)
    underline = overrides.get("underline", False)
    alignment = overrides.get("alignment", WD_ALIGN_PARAGRAPH.LEFT)

    for text in texts:
        paragraph = document.add_paragraph()
        run = paragraph.add_run(text)
        _apply_run_format(run, font_size, bold=bold, italic=italic, underline=underline)
        _format_paragraph(paragraph, alignment)


def _add_table(document: Document, item: Dict[str, Any]) -> None:
    raw_rows = item.get("rows")
    if not isinstance(raw_rows, list) or not raw_rows:
        return

    normalized_rows: list[list[dict[str, Any]]] = []
    for raw_row in raw_rows:
        if not isinstance(raw_row, (list, tuple)):
            continue

        normalized_row: list[dict[str, Any]] = []
        for raw_cell in raw_row:
            if isinstance(raw_cell, dict):
                value = raw_cell.get("value", "")
                colspan = raw_cell.get("colspan", 1)
                rowspan = raw_cell.get("rowspan", 1)
            else:
                value = raw_cell
                colspan = 1
                rowspan = 1

            try:
                colspan_int = int(colspan)
            except (TypeError, ValueError):
                colspan_int = 1
            try:
                rowspan_int = int(rowspan)
            except (TypeError, ValueError):
                rowspan_int = 1

            normalized_row.append(
                {
                    "value": "" if value is None else str(value),
                    "colspan": max(1, colspan_int),
                    "rowspan": max(1, rowspan_int),
                }
            )

        if not normalized_row:
            normalized_row.append({"value": "", "colspan": 1, "rowspan": 1})

        normalized_rows.append(normalized_row)

    if not normalized_rows:
        return

    required_rows = len(normalized_rows)
    for row_index, row in enumerate(normalized_rows):
        for cell in row:
            required_rows = max(required_rows, row_index + cell["rowspan"])

    if required_rows > len(normalized_rows):
        for _ in range(required_rows - len(normalized_rows)):
            normalized_rows.append([{ "value": "", "colspan": 1, "rowspan": 1 }])

    max_columns = 1
    for row in normalized_rows:
        span_total = sum(cell["colspan"] for cell in row) or 1
        if span_total > max_columns:
            max_columns = span_total

    title = item.get("title")
    additional = item.get("additional")
    if title:
        if isinstance(title, (list, tuple)):
            texts = [str(text) for text in title if text is not None]
        else:
            texts = [str(title)]
        if texts:
            _add_paragraphs(document, texts, additional)

    row_count = len(normalized_rows)
    table = document.add_table(rows=row_count, cols=max_columns)
    occupied = [[False] * max_columns for _ in range(row_count)]

    for row_index, row in enumerate(normalized_rows):
        col_index = 0
        for cell in row:
            while col_index < max_columns and occupied[row_index][col_index]:
                col_index += 1
            if col_index >= max_columns:
                break

            colspan = min(cell["colspan"], max_columns - col_index)
            rowspan = min(cell["rowspan"], row_count - row_index)

            start_cell = table.cell(row_index, col_index)
            end_cell = table.cell(row_index + rowspan - 1, col_index + colspan - 1)
            if rowspan > 1 or colspan > 1:
                start_cell = start_cell.merge(end_cell)

            paragraph = start_cell.paragraphs[0]
            _clear_paragraph(paragraph)
            value_text = cell.get("value") or ""
            if value_text:
                run = paragraph.add_run(str(value_text))
                _apply_run_format(run)
            _format_paragraph(paragraph, WD_ALIGN_PARAGRAPH.JUSTIFY)

            for r_offset in range(row_index, row_index + rowspan):
                for c_offset in range(col_index, col_index + colspan):
                    occupied[r_offset][c_offset] = True

            col_index += colspan

        while col_index < max_columns:
            if not occupied[row_index][col_index]:
                cell = table.cell(row_index, col_index)
                paragraph = cell.paragraphs[0]
                _clear_paragraph(paragraph)
                _format_paragraph(paragraph, WD_ALIGN_PARAGRAPH.JUSTIFY)
                occupied[row_index][col_index] = True
            col_index += 1

    border_type = str(item.get("border") or "solid").lower()
    _apply_table_border(table, border_type)


def _apply_table_border(table, border_type: str) -> None:
    tbl = table._element
    tbl_pr = tbl.tblPr
    tbl_borders = tbl_pr.find(qn("w:tblBorders"))

    if tbl_borders is None:
        tbl_borders = OxmlElement("w:tblBorders")
        tbl_pr.append(tbl_borders)

    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = tbl_borders.find(qn(f"w:{edge}"))
        if element is not None:
            tbl_borders.remove(element)

    if border_type != "none":
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            element = OxmlElement(f"w:{edge}")
            element.set(qn("w:val"), "single")
            element.set(qn("w:sz"), "4")
            element.set(qn("w:space"), "0")
            element.set(qn("w:color"), "000000")
            tbl_borders.append(element)


def _ensure_graphviz_available() -> None:
    if Digraph is None:  # pragma: no cover - depends on environment
        raise DocumentGenerationError(
            "Graphviz is required to render tree graphs. Install the 'graphviz' binary and Python package."
        ) from _GRAPHVIZ_IMPORT_ERROR

    dot_executable = shutil.which("dot")
    if dot_executable:
        return

    # Try configured path from settings if provided
    try:
        from ..core.config import settings
    except Exception:  # pragma: no cover - fallback if settings unavailable
        settings = None

    configured_path = getattr(settings, "graphviz_bin_path", None) if settings else None
    candidates: list[Path] = []
    if configured_path:
        candidate_path = Path(configured_path)
        if candidate_path.is_dir():
            candidates.append(candidate_path)
        elif candidate_path.is_file():
            os.environ.setdefault("GRAPHVIZ_DOT", str(candidate_path))
            candidates.append(candidate_path.parent)

    env_dot = os.environ.get("GRAPHVIZ_DOT")
    if env_dot:
        env_dot_path = Path(env_dot)
        if env_dot_path.exists():
            candidates.append(env_dot_path.parent)

    for candidate in candidates:
        if str(candidate) and candidate.exists():
            os.environ["PATH"] = str(candidate) + os.pathsep + os.environ.get("PATH", "")
            dot_executable = shutil.which("dot")
            if dot_executable:
                return

    raise DocumentGenerationError(
        "Graphviz 'dot' executable not found. Install Graphviz from https://graphviz.org/download/ and ensure its 'bin' directory is on PATH or set GRAPHVIZ_BIN_PATH."
    )


def _pixels_to_emu(pixels: int, dpi: Optional[float]) -> int:
    dpi_value = float(dpi or 0)
    if dpi_value <= 0:
        dpi_value = 96.0
    return int(round(pixels * EMUS_PER_INCH / dpi_value))


def _get_document_content_width(document: Document) -> int:
    if not document.sections:
        return max(A4_WIDTH_EMU - int(Cm(5)), 1)
    section = document.sections[0]
    page_width = int(section.page_width)
    left_margin = int(section.left_margin)
    right_margin = int(section.right_margin)
    usable = page_width - left_margin - right_margin
    return max(usable, 1)


def _add_tree_graph(document: Document, item: Dict[str, Any]) -> None:
    nodes = item.get("nodes")
    if not isinstance(nodes, list) or not nodes:
        return

    _ensure_graphviz_available()

    title = str(item.get("title") or "").strip()

    orientation = str(item.get("orientation") or "vertical").strip().lower()
    if orientation not in {"horizontal", "vertical"}:
        orientation = "vertical"
    rankdir = "LR" if orientation == "horizontal" else "TB"

    graph = Digraph(comment=title or "tree_graph", strict=True)
    graph.attr(rankdir=rankdir, splines="ortho", nodesep="0.9", ranksep="1.0")
    graph.attr("edge", arrowsize="0.8")
    graph.attr("node", shape="box", fontsize="11", margin="0.12", fixedsize="false")
    if title:
        graph.attr(label=title, fontsize="16", labelloc="t")

    node_ids: set[str] = set()
    for node in nodes:
        if not isinstance(node, dict):
            continue
        index = node.get("index")
        if index is None:
            continue
        node_id = str(index)
        node_label = str(node.get("text", node_id))
        if len(node_label) > 18:
            node_label = textwrap.fill(node_label, width=18)
        graph.node(node_id, node_label)
        node_ids.add(node_id)

    for node in nodes:
        if not isinstance(node, dict):
            continue
        source_index = node.get("index")
        if source_index is None:
            continue
        source_id = str(source_index)
        for target_index in node.get("connected", []) or []:
            target_id = str(target_index)
            if target_id not in node_ids:
                continue
            graph.edge(source_id, target_id)

    temp_dir = Path(tempfile.mkdtemp(prefix="tree_graph_"))
    try:
        filename = temp_dir / f"tree_graph_{uuid.uuid4().hex}"
        try:
            rendered_path = Path(graph.render(filename=str(filename), format="png", cleanup=True))
        except Exception as render_error:
            raise DocumentGenerationError(f"Failed to render tree graph: {render_error}") from render_error

        if not rendered_path.exists():
            return

        usable_width = _get_document_content_width(document)
        target_width = max(usable_width, 1)

        paragraph = document.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = paragraph.add_run()
        run.add_picture(rendered_path.as_posix(), width=Length(target_width))
        _set_image_wrap_top_bottom(run)
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)

def _sort_image_payloads(image_payloads: Iterable[Dict[str, Any]]) -> List[Dict[str, Any]]:
    return sorted(
        (payload for payload in image_payloads if isinstance(payload, dict)),
        key=lambda item: (
            int(item.get("page_index", 0) or 0),
            int((item.get("position_emu") or {}).get("top", 0) or 0),
            int((item.get("position_emu") or {}).get("left", 0) or 0),
        ),
    )


def _convert_inline_to_anchor(
    inline_element,
    left: int,
    top: int,
    width: int,
    height: int,
    *,
    wrap_text: str,
    horizontal_ref: str = "page",
    vertical_ref: str = "page",
) -> None:
    drawing = inline_element.getparent()
    if drawing is None:
        return

    blip = _find_descendant(inline_element, _TAG_BLIP)
    if blip is None:
        return

    r_id = blip.get(qn("r:embed"))
    doc_pr = _find_child(inline_element, _TAG_DOC_PR)
    if doc_pr is None:
        doc_pr = _find_descendant(inline_element, _TAG_DOC_PR)
    if doc_pr is None:
        return

    shape_id = doc_pr.get("id", "1")
    name = escape(doc_pr.get("name", f"Picture {shape_id}"))

    wrap_text_value = wrap_text if wrap_text in {"left", "right", "bothSides", "largest"} else "bothSides"

    if wrap_text == "topAndBottom":
        wrap_xml = "<wp:wrapTopAndBottom/>"
    else:
        wrap_xml = f"<wp:wrapSquare wrapText=\"{wrap_text_value}\"/>"

    anchor_xml = (
        f"<wp:anchor {nsdecls('wp', 'a', 'pic', 'r')} distT=\"{WRAP_DISTANCE}\" distB=\"{WRAP_DISTANCE}\" distL=\"{WRAP_DISTANCE}\" distR=\"{WRAP_DISTANCE}\" "
        f"simplePos=\"0\" relativeHeight=\"251658240\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">"
        "<wp:simplePos x=\"0\" y=\"0\"/>"
        f"<wp:positionH relativeFrom=\"{horizontal_ref}\">"
        f"<wp:posOffset>{left}</wp:posOffset>"
        "</wp:positionH>"
        f"<wp:positionV relativeFrom=\"{vertical_ref}\">"
        f"<wp:posOffset>{top}</wp:posOffset>"
        "</wp:positionV>"
        f"<wp:extent cx=\"{width}\" cy=\"{height}\"/>"
        "<wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>"
        f"{wrap_xml}"
        f"<wp:docPr id=\"{shape_id}\" name=\"{name}\"/>"    
        "<wp:cNvGraphicFramePr>"
        "<a:graphicFrameLocks noChangeAspect=\"1\"/>"
        "</wp:cNvGraphicFramePr>"
        "<a:graphic>"
        "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">"
        "<pic:pic>"
        "<pic:nvPicPr>"
        f"<pic:cNvPr id=\"{shape_id}\" name=\"{name}\"/>"
        "<pic:cNvPicPr>"
        "<a:picLocks noChangeAspect=\"1\"/>"
        "</pic:cNvPicPr>"
        "</pic:nvPicPr>"
        "<pic:blipFill>"
        f"<a:blip r:embed=\"{r_id}\"/>"
        "<a:stretch><a:fillRect/></a:stretch>"
        "</pic:blipFill>"
        "<pic:spPr bwMode=\"auto\">"
        "<a:xfrm>"
        "<a:off x=\"0\" y=\"0\"/>"
        f"<a:ext cx=\"{width}\" cy=\"{height}\"/>"
        "</a:xfrm>"
        "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>"
        "<a:noFill/>"
        "<a:ln><a:noFill/></a:ln>"
        "</pic:spPr>"
        "</pic:pic>"
        "</a:graphicData>"
        "</a:graphic>"
        "</wp:anchor>"
    )

    anchor = parse_xml(anchor_xml)
    drawing.remove(inline_element)
    drawing.append(anchor)


def _convert_inline_to_top_bottom_anchor(
    inline_element,
    width: int,
    height: int,
) -> None:
    drawing = inline_element.getparent()
    if drawing is None:
        return

    blip = _find_descendant(inline_element, _TAG_BLIP)
    if blip is None:
        return

    r_id = blip.get(qn("r:embed"))
    doc_pr = _find_child(inline_element, _TAG_DOC_PR)
    if doc_pr is None:
        doc_pr = _find_descendant(inline_element, _TAG_DOC_PR)
    if doc_pr is None:
        return

    shape_id = doc_pr.get("id", "1")
    name = escape(doc_pr.get("name", f"Picture {shape_id}"))

    anchor_xml = (
        f"<wp:anchor {nsdecls('wp', 'a', 'pic', 'r')} distT=\"{WRAP_DISTANCE}\" distB=\"{WRAP_DISTANCE}\" distL=\"0\" distR=\"0\" "
        "simplePos=\"0\" relativeHeight=\"251658240\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"0\">"
        "<wp:simplePos x=\"0\" y=\"0\"/>"
        "<wp:positionH relativeFrom=\"margin\">"
        "<wp:align>center</wp:align>"
        "</wp:positionH>"
        "<wp:positionV relativeFrom=\"paragraph\">"
        "<wp:posOffset>0</wp:posOffset>"
        "</wp:positionV>"
        f"<wp:extent cx=\"{width}\" cy=\"{height}\"/>"
        "<wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>"
        "<wp:wrapTopAndBottom/>"
        f"<wp:docPr id=\"{shape_id}\" name=\"{name}\"/>"
        "<wp:cNvGraphicFramePr>"
        "<a:graphicFrameLocks noChangeAspect=\"1\"/>"
        "</wp:cNvGraphicFramePr>"
        "<a:graphic>"
        "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">"
        "<pic:pic>"
        "<pic:nvPicPr>"
        f"<pic:cNvPr id=\"{shape_id}\" name=\"{name}\"/>"
        "<pic:cNvPicPr>"
        "<a:picLocks noChangeAspect=\"1\"/>"
        "</pic:cNvPicPr>"
        "</pic:nvPicPr>"
        "<pic:blipFill>"
        f"<a:blip r:embed=\"{r_id}\"/>"
        "<a:stretch><a:fillRect/></a:stretch>"
        "</pic:blipFill>"
        "<pic:spPr bwMode=\"auto\">"
        "<a:xfrm>"
        "<a:off x=\"0\" y=\"0\"/>"
        f"<a:ext cx=\"{width}\" cy=\"{height}\"/>"
        "</a:xfrm>"
        "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>"
        "<a:noFill/>"
        "<a:ln><a:noFill/></a:ln>"
        "</pic:spPr>"
        "</pic:pic>"
        "</a:graphicData>"
        "</a:graphic>"
        "</wp:anchor>"
    )

    anchor = parse_xml(anchor_xml)
    drawing.remove(inline_element)
    drawing.append(anchor)


def _set_image_wrap_top_bottom(run) -> None:
    drawing = _find_child(run._r, _TAG_DRAWING)
    if drawing is None:
        drawing = _find_descendant(run._r, _TAG_DRAWING)
    if drawing is None:
        return

    inline_element = _find_child(drawing, _TAG_INLINE)
    if inline_element is None:
        inline_element = _find_descendant(drawing, _TAG_INLINE)
    if inline_element is None:
        return

    extent = _find_child(inline_element, _TAG_EXTENT)
    if extent is None:
        return

    try:
        width = int(extent.get("cx"))
        height = int(extent.get("cy"))
    except (TypeError, ValueError):
        return

    if not width or not height:
        return

    _convert_inline_to_top_bottom_anchor(inline_element, width, height)


def _add_positioned_image(document: Document, image_payload: Dict[str, Any]) -> None:
    image_path_value = image_payload.get("image_path")
    if not image_path_value:
        return

    image_path = Path(image_path_value)
    if not image_path.exists():
        return

    position = image_payload.get("position_emu") or {}
    left = int(position.get("left", 0) or 0)
    top = int(position.get("top", 0) or 0)
    width = int(position.get("width", 0) or 0)
    height = int(position.get("height", 0) or 0)

    if not width or not height:
        return

    section = document.sections[0] if document.sections else None
    target_page_width = int(section.page_width) if section else A4_WIDTH_EMU
    target_page_height = int(section.page_height) if section else A4_HEIGHT_EMU

    page_size = image_payload.get("page_size_emu") or {}
    original_page_width = int(page_size.get("width", 0) or 0)
    original_page_height = int(page_size.get("height", 0) or 0)

    scale = 1.0
    if original_page_width and original_page_height:
        scale_x = target_page_width / original_page_width
        scale_y = target_page_height / original_page_height
        scale = min(scale_x, scale_y)

    left = int(round(left * scale))
    top = int(round(top * scale))
    width = int(round(width * scale))
    height = int(round(height * scale))

    if not width or not height:
        return

    alignment = _determine_image_alignment(image_payload)
    wrap_text_map = {
        "left": "right",
        "right": "left",
        "center": "bothSides",
    }
    wrap_text = wrap_text_map.get(alignment, "bothSides")

    paragraph = document.add_paragraph()
    run = paragraph.add_run()
    run.add_picture(image_path.as_posix(), width=Length(width), height=Length(height))

    drawing = _find_child(run._r, _TAG_DRAWING)
    if drawing is None:
        drawing = _find_descendant(run._r, _TAG_DRAWING)
    if drawing is None:
        return

    inline_element = _find_child(drawing, _TAG_INLINE)
    if inline_element is None:
        inline_element = _find_descendant(drawing, _TAG_INLINE)
    if inline_element is None:
        return

    _convert_inline_to_anchor(
        inline_element,
        left,
        top,
        width,
        height,
        wrap_text=wrap_text,
        horizontal_ref="page",
        vertical_ref="page",
    )

    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT


def _set_image_wrap_top_bottom(run) -> None:
    drawing = _find_child(run._r, _TAG_DRAWING)
    if drawing is None:
        drawing = _find_descendant(run._r, _TAG_DRAWING)
    if drawing is None:
        return

    inline_element = _find_child(drawing, _TAG_INLINE)
    if inline_element is None:
        inline_element = _find_descendant(drawing, _TAG_INLINE)
    if inline_element is None:
        return

    extent = _find_child(inline_element, qn("wp:extent"))
    if extent is None:
        extent = _find_descendant(inline_element, qn("wp:extent"))
    if extent is None:
        return

    try:
        width = int(extent.get("cx", "0"))
        height = int(extent.get("cy", "0"))
    except (TypeError, ValueError):
        return

    if width <= 0 or height <= 0:
        return

    _convert_inline_to_anchor(
        inline_element,
        0,
        0,
        width,
        height,
        wrap_text="topAndBottom",
        horizontal_ref="margin",
        vertical_ref="paragraph",
    )


def _coerce_items(data: Any) -> List[Dict[str, Any]]:
    if isinstance(data, str):
        data = json.loads(data)
    if not isinstance(data, list):
        raise DocumentGenerationError("Expected a list of document blocks from OpenAI response")
    items: List[Dict[str, Any]] = []
    for index, item in enumerate(data):
        if not isinstance(item, dict):
            raise DocumentGenerationError(f"Item at position {index} is not a JSON object")
        items.append(item)
    return items


def build_docx_from_openai_response(
    data: Any,
    destination: Path,
    *,
    images: Optional[Iterable[Dict[str, Any]]] = None,
) -> Path:
    items = _coerce_items(data)
    # create a new document
    document = Document()
    # set styles
    _set_default_styles(document)

    sorted_images = _sort_image_payloads(images or [])
    first_page_images = [
        payload
        for payload in sorted_images
        if int((payload.get("page_index") or 0)) == 0
    ]

    should_add_national_header = any((item.get("type") or "").lower() == "national_header" for item in items)

    if should_add_national_header:
        _add_national_header(document)

    for image_payload in first_page_images:
        _add_positioned_image(document, image_payload)

    for item in items:
        item_type = (item.get("type") or "").lower()
        additional = item.get("additional")

        if item_type == "national_header":
            # Already handled above
            continue

        if item_type == "title":
            text = item.get("text")
            if not text:
                continue
            _add_title(document, str(text), additional)
        elif item_type == "paragraphs":
            texts = item.get("text") or []
            if isinstance(texts, (list, tuple)):
                _add_paragraphs(document, texts, additional)
            elif isinstance(texts, str):
                _add_paragraphs(document, [texts], additional)
        elif item_type == "table":
            _add_table(document, item)
        elif item_type == "tree_graph":
            _add_tree_graph(document, item)
        else:
            # Fallback: treat as paragraph if text exists
            text_content = item.get("text")
            if text_content:
                if isinstance(text_content, (list, tuple)):
                    _add_paragraphs(document, text_content, additional)
                else:
                    _add_paragraphs(document, [str(text_content)], additional)

    document.save(str(destination))
    return destination