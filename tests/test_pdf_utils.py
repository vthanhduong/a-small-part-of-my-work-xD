import io
import tempfile
import unittest
from pathlib import Path

import fitz
from PIL import Image

from app.services.pdf_utils import (
    PDFImageBundlingError,
    bundle_images_to_pdf,
    convert_pdf_to_docx,
    is_pdf_text_searchable,
)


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


def _create_image_bytes(color: str, size: tuple[int, int] = (32, 32)) -> bytes:
    with Image.new("RGB", size, color=color) as image:
        buffer = io.BytesIO()
        image.save(buffer, format="PNG")
        return buffer.getvalue()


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

    def test_bundle_images_to_pdf_creates_pages(self) -> None:
        image_one = _create_image_bytes("red")
        image_two = _create_image_bytes("blue")

        pdf_path = bundle_images_to_pdf([
            ("one.png", image_one),
            ("two.png", image_two),
        ])

        try:
            document = fitz.open(pdf_path.as_posix())
            self.assertEqual(document.page_count, 2)
            for page_index in range(document.page_count):
                page = document.load_page(page_index)
                image_entries = page.get_images(full=True)
                self.assertGreaterEqual(len(image_entries), 1)
                for entry in image_entries:
                    xref = entry[0]
                    image_info = document.extract_image(xref)
                    ext = image_info.get("ext", "").lower()
                    self.assertIn(ext, {"jpg", "jpeg"})
                    data = image_info.get("image", b"")
                    self.assertTrue(data.startswith(b"\xff\xd8"))
        finally:
            document.close()
            pdf_path.unlink(missing_ok=True)

    def test_bundle_images_to_pdf_rejects_empty_input(self) -> None:
        with self.assertRaises(PDFImageBundlingError):
            bundle_images_to_pdf([])

    def test_bundle_images_to_pdf_rejects_empty_bytes(self) -> None:
        with self.assertRaises(PDFImageBundlingError):
            bundle_images_to_pdf([("empty.png", b"")])


if __name__ == "__main__":  # pragma: no cover
    unittest.main()
