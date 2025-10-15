from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from docx.shared import Cm, Pt, Length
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
    title = item.get("title")
    columns = item.get("columns") or []
    rows = item.get("rows") or []
    
    if not columns and not rows:
        return

    additional = item.get("additional")

    if title:
        if isinstance(title, (list, tuple)):
            texts = [str(text) for text in title if text is not None]
        else:
            texts = [str(title)]
        if texts:
            _add_paragraphs(document, texts, additional)

    if columns:
        column_count = len(columns)
        table = document.add_table(rows=1, cols=column_count)
        header_cells = table.rows[0].cells
        for idx, column_name in enumerate(columns):
            paragraph = header_cells[idx].paragraphs[0]
            run = paragraph.add_run(str(column_name))
            _apply_run_format(run, DEFAULT_FONT_SIZE, bold=True)
            _format_paragraph(paragraph, WD_ALIGN_PARAGRAPH.CENTER)
    else:
        column_count = len(rows[0]) if rows else 1
        table = document.add_table(rows=1, cols=column_count)
        first_row_cells = table.rows[0].cells
        if rows:
            first_values = rows[0]
            for cell_index in range(column_count):
                cell_text = first_values[cell_index] if cell_index < len(first_values) else ""
                paragraph = first_row_cells[cell_index].paragraphs[0]
                run = paragraph.add_run(str(cell_text))
                _apply_run_format(run)
                _format_paragraph(paragraph, WD_ALIGN_PARAGRAPH.JUSTIFY)
            rows = rows[1:]

    for row_values in rows:
        row_cells = table.add_row().cells
        for cell_index in range(column_count):
            cell_text = row_values[cell_index] if cell_index < len(row_values) else ""
            paragraph = row_cells[cell_index].paragraphs[0]
            run = paragraph.add_run(str(cell_text))
            _apply_run_format(run)
            _format_paragraph(paragraph, WD_ALIGN_PARAGRAPH.JUSTIFY)

    border_type = (item.get("border") or "solid").lower()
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
 

def _sort_image_payloads(image_payloads: Iterable[Dict[str, Any]]) -> List[Dict[str, Any]]:
    return sorted(
        (payload for payload in image_payloads if isinstance(payload, dict)),
        key=lambda item: (
            int(item.get("page_index", 0) or 0),
            int((item.get("position_emu") or {}).get("top", 0) or 0),
            int((item.get("position_emu") or {}).get("left", 0) or 0),
        ),
    )


def _set_page_size_from_images(document: Document, image_payloads: Sequence[Dict[str, Any]]) -> None:
    if not image_payloads:
        return

    first_with_size = next(
        (
            payload
            for payload in image_payloads
            if isinstance(payload.get("page_size_emu"), dict)
        ),
        None,
    )
    if not first_with_size:
        return

    page_size = first_with_size.get("page_size_emu") or {}
    width = int(page_size.get("width", 0) or 0)
    height = int(page_size.get("height", 0) or 0)
    if not width or not height:
        return

    for section in document.sections:
        section.page_width = Length(width)
        section.page_height = Length(height)


def _convert_inline_to_anchor(
    inline_element,
    left: int,
    top: int,
    width: int,
    height: int,
    *,
    wrap_text: str,
) -> None:
    drawing = inline_element.getparent()
    if drawing is None:
        return

    blip = _find_descendant(inline_element, _TAG_BLIP)
    if blip is None:
        return

    r_id = blip.get(qn("r:embed"))
    doc_pr = _find_child(inline_element, _TAG_DOC_PR) or _find_descendant(inline_element, _TAG_DOC_PR)
    if doc_pr is None:
        return

    shape_id = doc_pr.get("id", "1")
    name = escape(doc_pr.get("name", f"Picture {shape_id}"))

    wrap_text_value = wrap_text if wrap_text in {"left", "right", "bothSides", "largest"} else "bothSides"

    anchor_xml = (
        f"<wp:anchor {nsdecls('wp', 'a', 'pic', 'r')} distT=\"{WRAP_DISTANCE}\" distB=\"{WRAP_DISTANCE}\" distL=\"{WRAP_DISTANCE}\" distR=\"{WRAP_DISTANCE}\" "
        f"simplePos=\"0\" relativeHeight=\"251658240\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">"
        "<wp:simplePos x=\"0\" y=\"0\"/>"
        "<wp:positionH relativeFrom=\"page\">"
        f"<wp:posOffset>{left}</wp:posOffset>"
        "</wp:positionH>"
        "<wp:positionV relativeFrom=\"page\">"
        f"<wp:posOffset>{top}</wp:posOffset>"
        "</wp:positionV>"
        f"<wp:extent cx=\"{width}\" cy=\"{height}\"/>"
        "<wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>"
        f"<wp:wrapSquare wrapText=\"{wrap_text_value}\"/>"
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

    drawing = _find_child(run._r, _TAG_DRAWING) or _find_descendant(run._r, _TAG_DRAWING)
    if drawing is None:
        return

    inline_element = _find_child(drawing, _TAG_INLINE) or _find_descendant(drawing, _TAG_INLINE)
    if inline_element is None:
        return

    _convert_inline_to_anchor(
        inline_element,
        left,
        top,
        width,
        height,
        wrap_text=wrap_text,
    )

    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT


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

    _set_page_size_from_images(document, first_page_images)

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