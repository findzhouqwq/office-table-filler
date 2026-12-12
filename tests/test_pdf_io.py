import os
import shutil
import tempfile
import unittest

from app.core import pdf_io, data_io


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


class PdfTempCleanupTests(unittest.TestCase):
    """A failed PDF render must not leave its temp folders behind."""

    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="tf_pdf_fail_")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_render_failure_cleans_up_temp_dirs(self):
        created: list[str] = []
        real_mkdtemp = pdf_io.tempfile.mkdtemp
        original_available = pdf_io._HAS_FITZ
        original_render = pdf_io.render_pdf_pages

        def recording_mkdtemp(*args, **kwargs):
            path = real_mkdtemp(*args, **kwargs)
            created.append(path)
            return path

        def failing_render(*args, **kwargs):
            raise pdf_io.DataError("模拟 PDF 渲染失败")

        pdf_io._HAS_FITZ = True
        pdf_io.tempfile.mkdtemp = recording_mkdtemp
        pdf_io.render_pdf_pages = failing_render
        try:
            with self.assertRaises(pdf_io.DataError):
                pdf_io.expand_image_inputs([os.path.join(self.tmp, "broken.pdf")])
        finally:
            pdf_io._HAS_FITZ = original_available
            pdf_io.tempfile.mkdtemp = real_mkdtemp
            pdf_io.render_pdf_pages = original_render

        self.assertTrue(created, "应至少创建过临时目录")
        for path in created:
            self.assertFalse(os.path.exists(path), f"临时目录未清理：{path}")

    def test_render_disk_error_is_wrapped_as_data_error(self):
        class FakePixmap:
            def save(self, path):
                raise OSError("磁盘空间不足")

        class FakePage:
            def get_pixmap(self, **kwargs):
                return FakePixmap()

        class FakeDocument:
            page_count = 1
            closed = False

            def __getitem__(self, index):
                return FakePage()

            def close(self):
                FakeDocument.closed = True

        class FakeFitz:
            @staticmethod
            def open(path):
                return FakeDocument()

            @staticmethod
            def Matrix(x, y):
                return object()

        original_fitz = pdf_io.fitz
        original_available = pdf_io._HAS_FITZ
        pdf_io.fitz = FakeFitz()
        pdf_io._HAS_FITZ = True
        fake_pdf = os.path.join(self.tmp, "x.pdf")
        open(fake_pdf, "wb").close()
        try:
            with self.assertRaises(pdf_io.DataError):
                pdf_io.render_pdf_pages(
                    fake_pdf,
                    out_dir=os.path.join(self.tmp, "pages"))
        finally:
            pdf_io.fitz = original_fitz
            pdf_io._HAS_FITZ = original_available
        self.assertTrue(FakeDocument.closed, "失败时也必须关闭 PDF")


if __name__ == "__main__":
    unittest.main()
