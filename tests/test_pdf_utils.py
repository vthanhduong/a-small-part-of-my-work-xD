import tempfile
import unittest
from pathlib import Path

import fitz

from app.services.pdf_utils import convert_pdf_to_docx, is_pdf_text_searchable


def _create_pdf(path: Path, text: str | None) -> None:
    document = fitz.open()
    page = document.new_page()
    if text:
        page.insert_text((72, 72), text)
    document.save(path.as_posix())
    document.close()


def _create_multi_page_pdf(path: Path, page_texts: list[str | None]) -> None:
    document = fitz.open()
    for text in page_texts:
        page = document.new_page()
        if text:
            page.insert_text((72, 72), text)
    document.save(path.as_posix())
    document.close()


class PDFUtilsTestCase(unittest.TestCase):
    def test_detects_text_searchable_pdf(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_path = Path(tmpdir) / "text.pdf"
            _create_pdf(pdf_path, "Hello searchable PDF")

            self.assertTrue(is_pdf_text_searchable(pdf_path))

    def test_detects_scanned_like_pdf(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_path = Path(tmpdir) / "image.pdf"
            _create_pdf(pdf_path, text=None)

            self.assertFalse(is_pdf_text_searchable(pdf_path))

    def test_detects_text_when_late_pages_have_content(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_path = Path(tmpdir) / "late_text.pdf"
            _create_multi_page_pdf(pdf_path, [None, None, None, None, None, "Final page text"])

            self.assertTrue(is_pdf_text_searchable(pdf_path))

    def test_convert_pdf_to_docx_creates_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_path = Path(tmpdir) / "convert.pdf"
            _create_pdf(pdf_path, "Convert me")

            destination = Path(tmpdir) / "convert.docx"
            docx_path = convert_pdf_to_docx(pdf_path, destination=destination)

            self.assertTrue(docx_path.exists())
            self.assertGreater(docx_path.stat().st_size, 0)


if __name__ == "__main__":  # pragma: no cover
    unittest.main()
