import os
import tempfile
import unittest

from app.core.spreadsheet import OpenpyxlEngine, open_for_reading


class SpreadsheetTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="tf_")
        self.path = os.path.join(self.tmp, "book.xlsx")

    def test_create_and_write(self):
        from openpyxl import Workbook
        wb = Workbook()
        wb.active.title = "数据"
        wb.active.append(["姓名", "工号"])
        wb.active.append(["张三", "E001"])
        wb.save(self.path)

        eng = OpenpyxlEngine()
        eng.open(self.path)
        self.assertEqual(eng.sheets(), ["数据"])
        self.assertEqual(eng.dims("数据"), (2, 2))
        self.assertEqual(eng.cell_value("数据", "A1"), "姓名")
        self.assertEqual(eng.cell_value("数据", "B2"), "E001")
        self.assertTrue(eng.cell_exists("数据", "A1"))
        self.assertFalse(eng.cell_exists("数据", "Z9"))

        eng.write_value("数据", "C1", "部门")
        eng.write_value("数据", "C2", "市场部")
        self.assertEqual(eng.cell_value("数据", "C1"), "部门")
        self.assertEqual(eng.cell_value("数据", "A2"), "张三")
        self.assertEqual(eng.cell_value("数据", "C2"), "市场部")
        self.assertEqual(eng.header_map("数据", 1), {"姓名": "A", "工号": "B", "部门": "C"})
        eng.save(self.path)
        eng.close()

        # reopen to confirm persistence
        eng = OpenpyxlEngine()
        eng.open(self.path)
        self.assertEqual(eng.cell_value("数据", "C1"), "部门")
        eng.close()

    def test_append_rows(self):
        from openpyxl import Workbook
        wb = Workbook()
        wb.active.append(["a", "b"])
        wb.active.append([1, 2])
        wb.save(self.path)
        eng = OpenpyxlEngine()
        eng.open(self.path)
        written = eng.append_rows("Sheet", [[3, 4], [5, 6]])
        self.assertEqual(written, 2)
        eng.save(self.path)
        self.assertEqual(eng.cell_value("Sheet", "A4"), 5)
        eng.close()

    def test_append_rows_skips_formatted_empty_rows(self):
        from openpyxl import Workbook
        from openpyxl.styles import PatternFill

        wb = Workbook()
        wb.active.append(["a", "b"])
        wb.active.append([1, 2])
        wb.active["A300"].fill = PatternFill("solid", fgColor="FFFF00")
        wb.save(self.path)
        eng = OpenpyxlEngine()
        eng.open(self.path)
        try:
            eng.append_rows("Sheet", [[3, 4]])
            self.assertEqual(eng.cell_value("Sheet", "A3"), 3)
            self.assertIsNone(eng.cell_value("Sheet", "A300"))
        finally:
            eng.close()

    def test_read_block_and_bulk_write(self):
        from openpyxl import Workbook, load_workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "数据"
        ws.append(["姓名", "工号"])
        ws.append(["张三", "E001"])
        ws.append([None, None])
        ws.append(["李四", "E002"])
        wb.save(self.path)

        eng = OpenpyxlEngine()
        eng.open(self.path)
        self.assertEqual(eng.read_block("数据", 1, 1, 4, 2), [
            ["姓名", "工号"], ["张三", "E001"], [None, None], ["李四", "E002"]])
        self.assertEqual(eng.read_block("数据", 3, 1, 4, 2), [
            [None, None], ["李四", "E002"]])
        self.assertEqual(eng.read_block("数据", 5, 1, 4, 2), [])
        self.assertEqual(eng.write_rows("数据", 6, [["王五", "E003"], ["赵六", "E004"]]), 2)
        eng.save(self.path)
        eng.close()
        self.assertEqual(load_workbook(self.path)["数据"]["A7"].value, "赵六")

    def test_worksheet_exposes_public_handle(self):
        from openpyxl import Workbook
        wb = Workbook()
        wb.active.title = "数据"
        wb.save(self.path)

        eng = OpenpyxlEngine()
        eng.open(self.path)
        try:
            ws = eng.worksheet("数据")
            self.assertEqual(ws.title, "数据")
            self.assertEqual(eng.worksheet().title, "数据")
        finally:
            eng.close()

    def test_load_spreadsheet_skips_blank_rows(self):
        from openpyxl import Workbook

        from app.core.data_io import load_spreadsheet

        wb = Workbook()
        ws = wb.active
        ws.title = "数据"
        ws.append(["姓名", "工号"])
        ws.append(["张三", "E001"])
        ws.append([None, None])
        ws.append(["李四", "E002"])
        wb.save(self.path)

        table = load_spreadsheet(self.path, header_row=1)
        self.assertEqual(table.headers, ["姓名", "工号"])
        self.assertEqual(table.rows, [["张三", "E001"], ["李四", "E002"]])

    def test_missing_file(self):
        from app.core.errors import EngineError
        eng = OpenpyxlEngine()
        with self.assertRaises(EngineError):
            eng.open(os.path.join(self.tmp, "nope.xlsx"))

    def test_formula_text_stays_text(self):
        """Values from OCR/imported data must not become live formulas."""
        from openpyxl import Workbook, load_workbook
        wb = Workbook()
        wb.active.append(["值"])
        wb.save(self.path)
        eng = OpenpyxlEngine()
        eng.open(self.path)
        eng.write_value("Sheet", "A2", '=HYPERLINK("http://example.com")')
        eng.save(self.path)
        eng.close()
        cell = load_workbook(self.path)["Sheet"]["A2"]
        self.assertEqual(cell.data_type, "s")
        self.assertTrue(cell.value.startswith("="))

    def test_invalid_coordinate_rejected(self):
        from openpyxl import Workbook
        from app.core.errors import FillError
        wb = Workbook()
        wb.save(self.path)
        eng = OpenpyxlEngine()
        eng.open(self.path)
        with self.assertRaises(FillError):
            eng.write_value("Sheet", "ZZZ1", "x")
        eng.close()

    def test_merged_cell_and_out_of_bounds_coordinates_are_user_errors(self):
        from openpyxl import Workbook
        from app.core.errors import FillError

        wb = Workbook()
        wb.active.merge_cells("A1:B1")
        wb.save(self.path)
        wb.close()
        engine = OpenpyxlEngine()
        engine.open(self.path)
        try:
            for cell in ("A0", "XFE1", "A1048577"):
                self.assertFalse(engine.cell_exists("", cell))
                with self.assertRaises(FillError):
                    engine.write_value("", cell, "值")
            with self.assertRaisesRegex(FillError, "左上角"):
                engine.write_cells("", [(1, 2, "值")])
            engine.write_cells("", [(1, 1, "值")])
            self.assertEqual(engine.cell_value("", "A1"), "值")
        finally:
            engine.close()

    def test_write_cells_batches_by_position(self):
        from openpyxl import Workbook, load_workbook
        wb = Workbook()
        wb.active.append(["值"])
        wb.save(self.path)
        eng = OpenpyxlEngine()
        eng.open(self.path)
        try:
            written = eng.write_cells("Sheet", [(2, 1, "a"), (3, 1, "b"), (2, 3, "c")])
            self.assertEqual(written, 3)
        finally:
            eng.save(self.path)
            eng.close()
        ws = load_workbook(self.path)["Sheet"]
        self.assertEqual([ws["A2"].value, ws["A3"].value, ws["C2"].value], ["a", "b", "c"])

    def test_open_for_reading_reads_without_cell_objects(self):
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "数据"
        ws.append(["姓名", "工号"])
        ws.append(["张三", "E001"])
        wb.save(self.path)

        eng = open_for_reading(self.path)
        try:
            self.assertEqual(eng.dims("数据"), (2, 2))
            self.assertEqual(eng.read_block("数据", 1, 1, 2, 2),
                             [["姓名", "工号"], ["张三", "E001"]])
            self.assertEqual(eng.header_map("数据", 1), {"姓名": "A", "工号": "B"})
        finally:
            eng.close()

    def test_used_range_returns_row_before_column(self):
        """A non-square sheet catches a swapped (min_row, min_col) tuple."""
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "数据"
        for row in range(3):
            ws.append([f"r{row}c0", f"r{row}c1"])
        wb.save(self.path)

        eng = open_for_reading(self.path)
        try:
            self.assertEqual(eng.used_range("数据"), (1, 1, 3, 2))
        finally:
            eng.close()

    def test_load_spreadsheet_releases_the_workbook(self):
        """Loading a source table must not leave the file open or half-read."""
        from openpyxl import Workbook

        from app.core.data_io import load_spreadsheet

        wb = Workbook()
        ws = wb.active
        ws.title = "数据"
        ws.append(["姓名", "工号"])
        ws.append(["张三", "E001"])
        wb.save(self.path)

        table = load_spreadsheet(self.path, header_row=1)
        self.assertEqual(table.headers, ["姓名", "工号"])
        # Windows refuses to delete a file that still has an open handle, so
        # this asserts the read-only engine was closed exactly once.
        os.remove(self.path)
        self.assertFalse(os.path.exists(self.path))

    def test_read_only_engine_refuses_writes(self):
        from openpyxl import Workbook
        from app.core.errors import FillError
        wb = Workbook()
        wb.active.append(["值"])
        wb.save(self.path)

        eng = open_for_reading(self.path)
        try:
            with self.assertRaises(FillError):
                eng.write_value("Sheet", "A2", "x")
            with self.assertRaises(FillError):
                eng.write_cells("Sheet", [(2, 1, "x")])
            with self.assertRaises(FillError):
                eng.write_rows("Sheet", 2, [["x"]])
            with self.assertRaises(FillError):
                eng.save(self.path)
        finally:
            eng.close()


class CellLimitTests(unittest.TestCase):
    """Invalid cell text must fail loudly before a workbook is saved."""

    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="tf_limits_")
        self.path = os.path.join(self.tmp, "book.xlsx")
        from openpyxl import Workbook

        workbook = Workbook()
        workbook.active.title = "数据"
        workbook.active.append(["a", "b"])
        workbook.save(self.path)
        workbook.close()
        self.eng = OpenpyxlEngine()
        self.eng.open(self.path)

    def tearDown(self):
        self.eng.close()

    def test_over_long_text_raises_instead_of_writing_corrupt_data(self):
        from app.core.errors import FillError

        with self.assertRaises(FillError):
            self.eng.write_value("数据", "A2", "x" * 40000)

    def test_control_characters_are_removed(self):
        self.eng.write_value("数据", "A2", "张\x01三")
        self.assertEqual(self.eng.cell_value("数据", "A2"), "张三")

    def test_row_overflow_is_reported(self):
        from app.core.errors import FillError

        with self.assertRaises(FillError):
            self.eng.write_rows("数据", 1048576, [["x"], ["y"]])

    def test_column_overflow_is_reported(self):
        from app.core.errors import FillError

        with self.assertRaises(FillError):
            self.eng.write_cells("数据", [(1, 16385, "x")])


class MacroWorkbookTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="tf_macro_")

    def tearDown(self):
        import shutil
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_xltm_save_keeps_the_vba_payload(self):
        import zipfile

        from openpyxl import Workbook

        base = os.path.join(self.tmp, "base.xlsx")
        workbook = Workbook()
        workbook.active["A1"] = "旧值"
        workbook.save(base)
        workbook.close()
        target = os.path.join(self.tmp, "template.xltm")
        with zipfile.ZipFile(base) as source, \
                zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as output:
            for info in source.infolist():
                data = source.read(info.filename)
                if info.filename == "[Content_Types].xml":
                    data = data.replace(
                        b"</Types>",
                        b'<Override PartName="/xl/vbaProject.bin" '
                        b'ContentType="application/vnd.ms-office.vbaProject"/></Types>',
                    )
                output.writestr(info, data)
            output.writestr("xl/vbaProject.bin", b"synthetic-vba-payload")

        engine = OpenpyxlEngine()
        engine.open(target)
        try:
            engine.write_value("Sheet", "A1", "新值")
            engine.save(target)
        finally:
            engine.close()

        with zipfile.ZipFile(target) as result:
            self.assertIn("xl/vbaProject.bin", result.namelist())
            self.assertEqual(result.read("xl/vbaProject.bin"),
                             b"synthetic-vba-payload")
        check = OpenpyxlEngine()
        check.open(target)
        try:
            self.assertEqual(check.cell_value("Sheet", "A1"), "新值")
        finally:
            check.close()


if __name__ == "__main__":
    unittest.main()
