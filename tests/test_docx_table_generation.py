import os
import tempfile
import zipfile

from docx import Document

from app.services.docx_generator import _add_table

def _extract_document_xml(document: Document) -> str:
    with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp:
        document.save(tmp.name)
        tmp_path = tmp.name
    try:
        with zipfile.ZipFile(tmp_path, "r") as zf:
            xml_bytes = zf.read("word/document.xml")
        return xml_bytes.decode("utf-8")
    finally:
        try:
            os.unlink(tmp_path)
        except OSError:
            pass


def test_table_generation_supports_rowspan_and_colspan():
    document = Document()
    item = {
        "type": "table",
        "border": "solid",
        "rows": [
            [
                {"value": "A", "rowspan": 3},
                {"value": "B", "colspan": 2},
            ],
            [
                {"value": "C"},
                {"value": "D"},
            ],
        ],
    }

    _add_table(document, item)

    xml_content = _extract_document_xml(document)

    assert "w:gridSpan" in xml_content
    assert "w:vMerge" in xml_content
    assert xml_content.count("w:vMerge") >= 2
