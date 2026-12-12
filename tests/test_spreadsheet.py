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

    def test_xml_incompatible_code_points_do_not_break_the_save(self):
        self.eng.write_value("数据", "A2", "a\ud800b\ufffec")
        self.eng.save(self.path)
        self.eng.close()
        from openpyxl import load_workbook

        workbook = load_workbook(self.path)
        self.assertEqual(workbook["数据"]["A2"].value, "abc")
        workbook.close()
        self.eng = OpenpyxlEngine()

    def test_row_overflow_is_reported(self):
        from app.core.errors import FillError

        with self.assertRaises(FillError):
            self.eng.write_rows("数据", 1048576, [["x"], ["y"]])

    def test_column_overflow_is_reported(self):
        from app.core.errors import FillError

        with self.assertRaises(FillError):
            self.eng.write_cells("数据", [(1, 16385, "x")])

    def test_save_into_a_path_blocked_by_a_file_is_a_user_error(self):
        from app.core.errors import FillError

        blocker = os.path.join(self.tmp, "blocker")
        with open(blocker, "w", encoding="utf-8") as fh:
            fh.write("not a directory")

        with self.assertRaises(FillError) as caught:
            self.eng.save(os.path.join(blocker, "book.xlsx"))
        self.assertIn("输出目录", str(caught.exception))

    def test_writing_into_a_merged_cell_is_a_user_error(self):
        from app.core.errors import FillError

        worksheet = self.eng.worksheet("数据")
        worksheet.merge_cells("A2:B2")

        with self.assertRaises(FillError) as caught:
            self.eng.write_value("数据", "B2", "x")
        self.assertIn("合并区域", str(caught.exception))


    def test_concurrent_engines_do_not_silently_overwrite(self):
        from app.core.errors import FillError

        first = OpenpyxlEngine()
        first.open(os.path.join(self.tmp, "book.xlsx"))
        second = OpenpyxlEngine()
        second.open(os.path.join(self.tmp, "book.xlsx"))
        try:
            first.write_value("数据", "A2", "第一个结果")
            first.save()
            second.write_value("数据", "A2", "第二个结果")
            with self.assertRaises(FillError) as caught:
                second.save()
            self.assertIn("已被其他程序或任务修改", str(caught.exception))
        finally:
            first.close()
            second.close()

        check = OpenpyxlEngine()
        check.open(os.path.join(self.tmp, "book.xlsx"))
        try:
            self.assertEqual(check.cell_value("数据", "A2"), "第一个结果")
        finally:
            check.close()

    def test_chart_sheet_is_rejected_with_a_user_error(self):
        from openpyxl import Workbook
        from openpyxl.chart import BarChart, Reference

        from app.core.errors import EngineError

        path = os.path.join(self.tmp, "chart.xlsx")
        workbook = Workbook()
        data = workbook.active
        data.append([1, 2])
        chartsheet = workbook.create_chartsheet("图表")
        chart = BarChart()
        chart.add_data(Reference(data, min_col=1, min_row=1))
        chartsheet.add_chart(chart)
        workbook.save(path)
        workbook.close()

        engine = OpenpyxlEngine()
        engine.open(path)
        try:
            with self.assertRaises(EngineError):
                engine.dims("图表")
        finally:
            engine.close()


class MacroPreservationTests(unittest.TestCase):
    """Saving a macro-enabled workbook must not silently drop vbaProject.bin."""

    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="tf_vba_")

    def tearDown(self):
        import shutil

        shutil.rmtree(self.tmp, ignore_errors=True)

    def _macro_workbook(self, extension: str) -> str:
        import zipfile

        from openpyxl import Workbook

        base = os.path.join(self.tmp, "base.xlsx")
        workbook = Workbook()
        workbook.active.append(["a"])
        workbook.save(base)
        workbook.close()

        path = os.path.join(self.tmp, f"macro{extension}")
        with zipfile.ZipFile(base) as source, \
                zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as target:
            for item in source.infolist():
                data = source.read(item.filename)
                if item.filename == "[Content_Types].xml":
                    data = data.replace(
                        b"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                        b"application/vnd.ms-excel.sheet.macroEnabled.main+xml")
                target.writestr(item, data)
            target.writestr("xl/vbaProject.bin", b"FAKEVBA")
        return path

    def _assert_vba_kept(self, extension: str):
        import zipfile

        source = self._macro_workbook(extension)
        output = os.path.join(self.tmp, f"out{extension}")
        engine = OpenpyxlEngine()
        engine.open(source)
        engine.write_value("Sheet", "A2", "b")
        engine.save(output)
        engine.close()

        with zipfile.ZipFile(output) as archive:
            self.assertIn("xl/vbaProject.bin", archive.namelist())

    def test_xlsm_keeps_vba(self):
        self._assert_vba_kept(".xlsm")

    def test_xltm_keeps_vba(self):
        self._assert_vba_kept(".xltm")


if __name__ == "__main__":
    unittest.main()
