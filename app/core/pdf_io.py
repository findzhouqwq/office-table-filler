"""PDF helpers: text extraction and page rendering for OCR.

Text-based PDFs are read directly with PyMuPDF.  Scanned PDFs have no text
layer, so their pages are rendered to temporary images and fed to the normal
OCR pipeline.  PyMuPDF is optional: every public function raises a readable
:class:`DataError` when it is missing.
"""

from __future__ import annotations

import os
import shutil
import tempfile
from contextlib import closing, contextmanager
from dataclasses import dataclass

from .errors import DataError, raise_if_cancelled

try:  # pragma: no cover - import guard
    # PyMuPDF 1.24+ ships both names; ``pymupdf`` is the one that survives the
    # deprecation of ``fitz`` (PyMuPDF 2.x drops it entirely).
    try:
        import pymupdf as fitz  # type: ignore[no-redef]
    except ImportError:  # older PyMuPDF only offers ``fitz``
        import fitz  # type: ignore[no-redef]

    _HAS_FITZ = True
except Exception:  # pragma: no cover
    fitz = None  # type: ignore
    _HAS_FITZ = False


def available() -> bool:
    return _HAS_FITZ


def _require() -> None:
    if not _HAS_FITZ:
        raise DataError("未安装 PyMuPDF，无法处理 PDF。请执行：pip install PyMuPDF")


def is_pdf(path: str) -> bool:
    return os.path.splitext(path or "")[1].lower() == ".pdf"


@dataclass
class PdfInfo:
    path: str
    pages: int
    text_chars: int

    @property
    def has_text(self) -> bool:
        return self.text_chars > 0


@contextmanager
def _open_pdf(path: str):
    _require()
    if not os.path.isfile(path):
        raise DataError(f"文件不存在：{path}")
    try:
        document = fitz.open(path)
    except Exception as exc:
        raise DataError(f"无法打开 PDF {os.path.basename(path)}：{exc}") from exc
    try:
        if document.needs_pass:
            raise DataError(f"PDF 已加密，请先解锁：{os.path.basename(path)}")
        yield document
    finally:
        document.close()


def inspect_pdf(path: str) -> PdfInfo:
    """Return page count and whether the PDF has an extractable text layer."""
    with _open_pdf(path) as document:
        pages = document.page_count
        text = "".join(page.get_text("text") for page in document)
    return PdfInfo(path=path, pages=pages, text_chars=len(text.strip()))


def extract_pdf_text(path: str, max_pages: int = 0, should_stop=None) -> str:
    """Extract the text layer of a PDF, page by page."""
    with _open_pdf(path) as document:
        limit = document.page_count if max_pages <= 0 else min(max_pages, document.page_count)
        parts = []
        for index in range(limit):
            raise_if_cancelled(should_stop)
            parts.append(document[index].get_text("text"))
    return "\n".join(parts)


def _rendered_pages(path: str, directory: str, dpi: int, max_pages: int, should_stop):
    with _open_pdf(path) as document:
        zoom = max(dpi, 72) / 72.0
        matrix = fitz.Matrix(zoom, zoom)
        limit = document.page_count if max_pages <= 0 else min(max_pages, document.page_count)
        for index in range(limit):
            raise_if_cancelled(should_stop)
            out = os.path.join(directory, f"page_{index + 1:03d}.png")
            try:
                document[index].get_pixmap(matrix=matrix, alpha=False).save(out)
            except Exception as exc:
                raise DataError(
                    f"无法渲染 {os.path.basename(path)} 第 {index + 1} 页：{exc}") from exc
            yield out


def iter_image_inputs(paths: list[str], max_pdf_pages: int = 0, should_stop=None):
    """Yield (OCR path, original file, label), retaining one PDF page at a time.

    Use contextlib.closing if the consumer can stop early. Plain image paths
    are borrowed and never deleted.
    """
    for source in paths:
        raise_if_cancelled(should_stop)
        name = os.path.basename(source)
        if not is_pdf(source):
            yield source, source, name
            continue
        with tempfile.TemporaryDirectory(prefix="tablefiller-pdf-") as directory:
            with closing(_rendered_pages(source, directory, 200, max_pdf_pages, should_stop)) as pages:
                for number, page in enumerate(pages, start=1):
                    yield page, source, f"{name} 第 {number} 页"
                    os.remove(page)


def render_pdf_pages(path: str, out_dir: str = "", dpi: int = 200,
                     max_pages: int = 0) -> list[str]:
    """Render PDF pages to persistent PNG files for standalone callers."""
    directory = out_dir or tempfile.mkdtemp(prefix="tablefiller-pdf-")
    try:
        os.makedirs(directory, exist_ok=True)
        return list(_rendered_pages(path, directory, dpi, max_pages, None))
    except BaseException:
        if not out_dir:
            cleanup_temp_dir(directory)
        raise


def expand_image_inputs(paths: list[str], max_pdf_pages: int = 0) -> tuple[list[str], str]:
    """Expand PDFs into images. The caller owns the returned temp directory."""
    temp_dir = ""
    expanded: list[str] = []
    try:
        for path in paths:
            if not is_pdf(path):
                expanded.append(path)
                continue
            if not temp_dir:
                temp_dir = tempfile.mkdtemp(prefix="tablefiller-pdf-")
            sub_dir = tempfile.mkdtemp(dir=temp_dir)
            expanded.extend(render_pdf_pages(path, out_dir=sub_dir, max_pages=max_pdf_pages))
        return expanded, temp_dir
    except BaseException:
        cleanup_temp_dir(temp_dir)
        raise


def cleanup_temp_dir(path: str) -> None:
    if path and os.path.isdir(path):
        shutil.rmtree(path, ignore_errors=True)
