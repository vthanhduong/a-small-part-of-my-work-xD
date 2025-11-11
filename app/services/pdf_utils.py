from __future__ import annotations

import io
import tempfile
from pathlib import Path
from typing import Iterable, Optional

import fitz
from PIL import Image
from pdf2docx import Converter


class PDFProcessingError(Exception):
    """Base exception for PDF utility failures."""


class PDFTextDetectionError(PDFProcessingError):
    """Raised when PDF text detection fails."""


class PDFConversionError(PDFProcessingError):
    """Raised when converting PDF to DOCX fails."""


class PDFImageBundlingError(PDFProcessingError):
    """Raised when converting one or more images into a PDF fails."""


_MIN_MEANINGFUL_WORDS = 30


def _count_non_space_characters(text: str) -> int:
    return sum(1 for char in text if not char.isspace())


def _extract_meaningful_words(page) -> list[str]:
    try:
        words = page.get_text("words") or []
    except Exception:
        return []

    meaningful: list[str] = []
    for word in words:
        if not isinstance(word, (list, tuple)) or len(word) < 5:
            continue
        text = str(word[4]).strip()
        if text:
            meaningful.append(text)
    return meaningful


def _page_contains_searchable_text(page, min_chars: int) -> bool:
    try:
        text_content = page.get_text("text") or ""
    except Exception:
        text_content = ""

    if _count_non_space_characters(text_content) >= min_chars:
        return True

    meaningful_words = _extract_meaningful_words(page)
    if meaningful_words:
        char_total = sum(_count_non_space_characters(word) for word in meaningful_words)
        if char_total >= min_chars or len(meaningful_words) >= _MIN_MEANINGFUL_WORDS:
            return True

    return False


def _candidate_page_indices(total_pages: int, pages_to_check: int) -> Iterable[int]:
    if total_pages <= 0:
        return []

    pages_to_check = max(pages_to_check, 1)
    primary_count = min(total_pages, pages_to_check)
    indices = list(range(primary_count))

    if total_pages > primary_count:
        extra_candidates = {
            total_pages - 1,
            max(primary_count, total_pages // 2),
            max(primary_count, (total_pages * 3) // 4),
        }
        for idx in sorted(extra_candidates):
            if 0 <= idx < total_pages and idx not in indices:
                indices.append(idx)

    return indices


def is_pdf_text_searchable(
    pdf_path: str | Path,
    *,
    min_chars: int = 200,
    pages_to_check: int = 8,
) -> bool:
    """Return True if the PDF contains extractable text.

    Parameters
    ----------
    pdf_path:
        Path to the PDF file.
    min_chars:
        Minimum number of non-whitespace characters required to treat a page as textual.
    pages_to_check:
        Number of initial pages to inspect before considering the PDF as scanned.
    """
    path = Path(pdf_path)
    if not path.exists():
        raise FileNotFoundError(path)

    if min_chars <= 0:
        min_chars = 1
    if pages_to_check <= 0:
        pages_to_check = 1

    try:
        document = fitz.open(path.as_posix())
    except Exception as exc:  # pragma: no cover - passthrough for invalid PDFs
        raise PDFTextDetectionError(f"Unable to open PDF: {exc}") from exc

    try:
        page_total = document.page_count
        for page_index in _candidate_page_indices(page_total, pages_to_check):
            try:
                page = document.load_page(page_index)
            except Exception:
                continue

            if _page_contains_searchable_text(page, min_chars):
                return True
        return False
    finally:
        document.close()


def convert_pdf_to_docx(
    pdf_path: str | Path,
    *,
    destination: Optional[str | Path] = None,
    start: int = 0,
    end: Optional[int] = None,
) -> Path:
    """Convert a PDF file to DOCX using pdf2docx and return the destination path."""
    source_path = Path(pdf_path)
    if not source_path.exists():
        raise FileNotFoundError(source_path)

    if destination is None:
        destination_path = source_path.with_suffix(".docx")
    else:
        destination_path = Path(destination)
        if destination_path.suffix.lower() != ".docx":
            destination_path = destination_path.with_suffix(".docx")

    converter: Optional[Converter] = None
    try:
        converter = Converter(source_path.as_posix())
        converter.convert(destination_path.as_posix(), start=start, end=end)
    except Exception as exc:
        raise PDFConversionError(f"Failed to convert PDF to DOCX: {exc}") from exc
    finally:
        if converter is not None:
            converter.close()

    return destination_path.resolve()


def bundle_images_to_pdf(
    images: Iterable[tuple[str, bytes]],
    *,
    temp_dir: str | Path | None = None,
) -> Path:
    """Combine one or more images into a single multi-page PDF.

    Parameters
    ----------
    images:
        Iterable of ``(filename, data)`` pairs. ``data`` must be the raw
        image bytes. Each image becomes a dedicated page in the generated PDF
        in the order provided.
    temp_dir:
        Optional directory in which to materialize the temporary PDF file.
        When omitted the system default temporary directory is used.
    """

    image_items = list(images)
    if not image_items:
        raise PDFImageBundlingError("No images provided for PDF bundling")

    document = fitz.open()
    try:
        for index, (filename, data) in enumerate(image_items):
            if not data:
                raise PDFImageBundlingError(
                    f"Image at position {index + 1} is empty and cannot be added to PDF"
                )

            try:
                with Image.open(io.BytesIO(data)) as source:
                    processed = source.convert("RGB") if source.mode != "RGB" else source.copy()
            except Exception as exc:
                raise PDFImageBundlingError(
                    f"Failed to decode image '{filename or index + 1}': {exc}"
                ) from exc

            try:
                width, height = processed.size
                page = document.new_page(width=float(width), height=float(height))
                buffer = io.BytesIO()
                processed.save(
                    buffer,
                    format="JPEG",
                    quality=70,
                    optimize=True,
                    progressive=True,
                )
                page.insert_image(
                    fitz.Rect(0.0, 0.0, float(width), float(height)),
                    stream=buffer.getvalue(),
                )
            finally:
                processed.close()

        pdf_bytes = document.tobytes()
    except Exception as exc:
        raise PDFImageBundlingError(
            f"Failed to bundle images into PDF: {exc}"
        ) from exc
    finally:
        document.close()

    temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf", dir=temp_dir)
    with temp_file:
        temp_file.write(pdf_bytes)

    return Path(temp_file.name)


def split_pdf_into_chunks(
    pdf_path: str | Path,
    *,
    chunk_size: int,
    output_dir: str | Path,
) -> list[Path]:
    """Splits a PDF into smaller PDFs, each with a maximum of `chunk_size` pages.

    Parameters
    ----------
    pdf_path:
        Path to the source PDF file.
    chunk_size:
        The maximum number of pages per chunk.
    output_dir:
        Directory to save the chunked PDF files.

    Returns
    -------
    A list of paths to the created PDF chunks.
    """
    source_path = Path(pdf_path)
    if not source_path.exists():
        raise FileNotFoundError(source_path)
    if chunk_size <= 0:
        raise ValueError("chunk_size must be positive")

    output_path = Path(output_dir)
    output_path.mkdir(parents=True, exist_ok=True)

    chunk_paths: list[Path] = []
    try:
        document = fitz.open(source_path.as_posix())
    except Exception as exc:
        raise PDFProcessingError(f"Unable to open PDF for splitting: {exc}") from exc

    try:
        total_pages = document.page_count
        for i in range(0, total_pages, chunk_size):
            chunk_doc = fitz.open()
            start_page = i
            end_page = min(i + chunk_size, total_pages)
            chunk_doc.insert_pdf(document, from_page=start_page, to_page=end_page - 1)

            chunk_filename = f"{source_path.stem}_chunk_{i // chunk_size + 1}.pdf"
            chunk_filepath = output_path / chunk_filename
            chunk_doc.save(chunk_filepath.as_posix())
            chunk_doc.close()
            chunk_paths.append(chunk_filepath)
    except Exception as exc:
        raise PDFProcessingError(f"Failed to split PDF into chunks: {exc}") from exc
    finally:
        document.close()

    return chunk_paths


def get_pdf_page_count(pdf_path: str | Path) -> int:
    """Return the number of pages in a PDF file."""
    path = Path(pdf_path)
    if not path.exists():
        raise FileNotFoundError(path)
    try:
        document = fitz.open(path.as_posix())
        count = document.page_count
    except Exception as exc:
        raise PDFProcessingError(f"Unable to open PDF to count pages: {exc}") from exc
    finally:
        if "document" in locals() and document:
            document.close()
    return count
