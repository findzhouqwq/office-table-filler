import os
import shutil
import tempfile
import unittest
from contextlib import closing

from app.core import pdf_io, data_io
from app.core.errors import CancelledError


def _make_pdf(path: str) -> None:
    # Reuse the handle pdf_io already resolved ("pymupdf" on 1.24+), so the test
    # does not trip the deprecated ``fitz`` alias.
    fitz = pdf_io.fitz
    document = fitz.open()
    page = document.new_page()
    page.insert_text((72, 72), "Name: Zhang San")
    page.insert_text((72, 100), "ID: E010")
    page2 = document.new_page()
    page2.insert_text((72, 72), "Dept: Finance")
    document.save(path)
    document.close()


@unittest.skipUnless(pdf_io.available(), "PyMuPDF not installed")
class PdfIoTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="tf_pdf_")
        self.pdf = os.path.join(self.tmp, "sample.pdf")
        _make_pdf(self.pdf)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_inspect_and_extract(self):
        info = pdf_io.inspect_pdf(self.pdf)
        self.assertEqual(info.pages, 2)
        self.assertTrue(info.has_text)
        text = pdf_io.extract_pdf_text(self.pdf)
        self.assertIn("Zhang San", text)
        self.assertIn("Finance", text)

    def test_render_pages(self):
        out_dir = os.path.join(self.tmp, "pages")
        pages = pdf_io.render_pdf_pages(self.pdf, out_dir=out_dir, dpi=72)
        self.assertEqual(len(pages), 2)
        for page in pages:
            self.assertTrue(os.path.isfile(page))
            self.assertGreater(os.path.getsize(page), 0)

    def test_streamed_pages_release_previous_images_and_keep_original_names(self):
        with closing(pdf_io.iter_image_inputs([self.pdf])) as pages:
            first, original, label = next(pages)
            self.assertTrue(os.path.isfile(first))
            self.assertEqual(original, self.pdf)
            self.assertEqual(label, "sample.pdf 第 1 页")
            second, _, label = next(pages)
            self.assertFalse(os.path.exists(first))
            self.assertEqual(label, "sample.pdf 第 2 页")
            self.assertTrue(os.path.isfile(second))
        self.assertFalse(os.path.exists(os.path.dirname(second)))
        self.assertTrue(os.path.exists(self.pdf))

    def test_pdf_cancel_removes_page_and_releases_input(self):
        stop = False
        pages = pdf_io.iter_image_inputs([self.pdf], should_stop=lambda: stop)
        page, _, _ = next(pages)
        stop = True
        with self.assertRaises(CancelledError):
            next(pages)
        self.assertFalse(os.path.exists(os.path.dirname(page)))
        os.remove(self.pdf)

    def test_single_pdf_preview_only_recognizes_the_first_page(self):
        from app.core.filler import preview_image
        from app.core.ocr import ManualOcrEngine

        preview = preview_image(self.pdf, ManualOcrEngine([("ID", 15, 25, 30, 20)]))
        self.assertEqual(preview["path"], self.pdf)
        self.assertEqual(preview["label"], "sample.pdf 第 1 页")
        self.assertEqual(preview["words"][0][0], "ID")

    def test_expand_image_inputs(self):
        pages, temp_dir = pdf_io.expand_image_inputs(
            [self.pdf, os.path.join(self.tmp, "not-a-pdf.png")], max_pdf_pages=1)
        try:
            self.assertEqual(len(pages), 2)  # 1 PDF page + the plain path
            self.assertTrue(os.path.isdir(temp_dir))
        finally:
            pdf_io.cleanup_temp_dir(temp_dir)

    def test_load_table_reads_pdf(self):
        table = data_io.load_table(self.pdf)
        self.assertTrue(table.headers)
        joined = " ".join(str(cell) for row in table.rows for cell in row)
        self.assertIn("Zhang San", joined)
        self.assertIn("Finance", joined)


if __name__ == "__main__":
    unittest.main()
