import asyncio
import os
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

from fastapi import BackgroundTasks, HTTPException
from fastapi.testclient import TestClient

from app.main import app, process_document


class MultiFileUploadTests(unittest.TestCase):
    def setUp(self) -> None:
        self.client = TestClient(app)

    def test_no_files_uploaded_returns_400(self) -> None:
        with self.assertRaises(HTTPException) as ctx:
            asyncio.run(process_document(BackgroundTasks(), []))

        self.assertEqual(ctx.exception.status_code, 400)
        self.assertEqual(ctx.exception.detail, "No files uploaded")

    def test_pdf_upload_uses_first_file_only(self) -> None:
        with (
            patch("app.main.is_pdf_text_searchable", return_value=True) as mock_is_searchable,
            patch("app.main.convert_pdf_to_docx") as mock_convert,
            patch("app.main.bundle_images_to_pdf") as mock_bundle,
        ):  # noqa: E125
            temp_docx = tempfile.NamedTemporaryFile(delete=False, suffix=".docx")
            temp_docx.write(b"dummy-docx")
            temp_docx.close()
            docx_path = Path(temp_docx.name)
            mock_convert.return_value = docx_path

            response = self.client.post(
                "/process-document",
                files=[
                    ("files", ("primary.pdf", b"%PDF-1.4\n%", "application/pdf")),
                    ("files", ("secondary.png", b"ignored", "image/png")),
                ],
            )

        self.assertEqual(response.status_code, 200)
        mock_bundle.assert_not_called()
        mock_convert.assert_called_once()
        mock_is_searchable.assert_called_once()
        if docx_path.exists():
            os.unlink(docx_path)

    def test_image_upload_bundles_all_files(self) -> None:
        captured_images: list[tuple[str, bytes]] = []
        created_paths: list[Path] = []

        def fake_bundle(images):
            captured_images[:] = list(images)
            temp_pdf = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
            temp_pdf.write(b"%PDF-1.4\n%\n%%EOF")
            temp_pdf.close()
            pdf_path = Path(temp_pdf.name)
            created_paths.append(pdf_path)
            return pdf_path

        def fake_build_docx(_response_text, destination_path: Path, images):
            destination_path.write_bytes(b"fake-docx")

        dummy_client = MagicMock()
        dummy_client.files.create.return_value = SimpleNamespace(id="file-123")
        dummy_client.responses.create.return_value = SimpleNamespace(output_text="[]")

        with (
            patch("app.main.is_pdf_text_searchable", return_value=False) as mock_is_searchable,
            patch("app.main.bundle_images_to_pdf", side_effect=fake_bundle) as mock_bundle,
            patch("app.main.convert_pdf_to_docx") as mock_convert,
            patch("app.main.extract_image_regions_from_pdf", return_value=[]) as mock_extract,
            patch("app.main.build_docx_from_openai_response", side_effect=fake_build_docx) as mock_build,
            patch("app.main.get_openai_client", return_value=dummy_client) as mock_get_client,
        ):  # noqa: E125
            response = self.client.post(
                "/process-document",
                files=[
                    ("files", ("image1.png", b"image-one", "image/png")),
                    ("files", ("image2.jpg", b"image-two", "image/jpeg")),
                ],
            )

        self.assertEqual(response.status_code, 200)
        self.assertEqual(len(captured_images), 2)
        self.assertEqual(captured_images[0][0], "image1.png")
        self.assertEqual(captured_images[1][0], "image2.jpg")
        mock_bundle.assert_called_once()
        mock_is_searchable.assert_called_once()
        mock_convert.assert_not_called()
        mock_extract.assert_called_once()
        mock_build.assert_called_once()
        mock_get_client.assert_called_once()
        for path in created_paths:
            self.assertFalse(path.exists())


if __name__ == "__main__":  # pragma: no cover
    unittest.main()
