from __future__ import annotations

from pathlib import Path
from typing import Iterable, Optional

import fitz
from pdf2docx import Converter


class PDFProcessingError(Exception):
    """Base exception for PDF utility failures."""


class PDFTextDetectionError(PDFProcessingError):
    """Raised when PDF text detection fails."""


class PDFConversionError(PDFProcessingError):
    """Raised when converting PDF to DOCX fails."""


_MIN_MEANINGFUL_WORDS = 3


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
    min_chars: int = 10,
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
