"""Data-integrity tests: duplicate headers must never drop a column."""

import os
import shutil
import tempfile
import unittest

from openpyxl import Workbook

from app.core.data_io import TableData
from app.core.filler import merge_sources


class DuplicateHeaderTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="tf_dup_")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_as_records_keeps_every_duplicate_column(self):
        table = TableData(["姓名", "部门", "姓名"],
                          [["张三", "技术部", "李四"]])
        records = table.as_records()

        self.assertEqual(records, [
            {"姓名": "张三", "部门": "技术部", "姓名_2": "李四"}])
        self.assertTrue(any("表头重复" in warning for warning in table.warnings))

    def test_record_keys_are_stable_and_unique(self):
        table = TableData(["a", "a", "a_2"], [])
        self.assertEqual(table.record_keys(), ["a", "a_2", "a_2_2"])

    def test_blank_headers_are_not_reported_as_duplicates(self):
        table = TableData(["", ""], [["x", "y"]])
        self.assertEqual(table.duplicate_headers(), [])
        self.assertEqual(table.as_records(), [{"列1": "x", "列2": "y"}])
        self.assertEqual(table.warnings, [])

    def test_row_wider_than_header_keeps_extra_cells(self):
        table = TableData(["姓名"], [["张三", "备注一", "备注二"]])
        self.assertEqual(table.as_records(), [
            {"姓名": "张三", "列2": "备注一", "列3": "备注二"}])
        self.assertTrue(any("多于表头" in warning for warning in table.warnings))

    def test_merge_sources_preserves_duplicate_columns_from_each_file(self):
        first = os.path.join(self.tmp, "a.csv")
        second = os.path.join(self.tmp, "b.csv")
        with open(first, "w", encoding="utf-8-sig") as fh:
            fh.write("姓名,部门,姓名\n张三,技术部,李四\n")
        with open(second, "w", encoding="utf-8-sig") as fh:
            fh.write("姓名,部门,姓名\n王五,财务部,赵六\n")

        table = merge_sources([first, second], "", 1)

        self.assertEqual(table.headers, ["姓名", "部门", "姓名"])
        self.assertEqual(table.rows, [["张三", "技术部", "李四"],
                                      ["王五", "财务部", "赵六"]])
        self.assertEqual(table.as_records()[1]["姓名_2"], "赵六")

    def test_target_header_map_uses_first_duplicate(self):
        path = os.path.join(self.tmp, "target.xlsx")
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "数据"
        sheet.append(["姓名", "部门", "姓名"])
        workbook.save(path)
        workbook.close()

        from app.core.spreadsheet import open_for_reading

        reading = open_for_reading(path)
        try:
            mapping = reading.header_map("数据", 1)
        finally:
            reading.close()
        self.assertEqual(mapping["姓名"], "A")


class SourceReadingTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="tf_read_")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_csv_cell_with_quoted_newline_is_not_split(self):
        from app.core.data_io import load_delimited

        path = os.path.join(self.tmp, "multi.csv")
        with open(path, "w", encoding="utf-8-sig") as fh:
            fh.write('姓名,备注\n张三,"第一行\n第二行"\n')

        table = load_delimited(path)

        self.assertEqual(table.headers, ["姓名", "备注"])
        self.assertEqual(table.rows, [["张三", "第一行\n第二行"]])

    def test_csv_field_too_large_raises_a_user_facing_error(self):
        from app.core.data_io import load_delimited
        from app.core.errors import DataError

        path = os.path.join(self.tmp, "huge.csv")
        with open(path, "w", encoding="utf-8") as fh:
            fh.write('姓名,备注\n张三,"' + "x" * 200000 + '"\n')

        with self.assertRaises(DataError) as caught:
            load_delimited(path)
        self.assertIn("CSV", str(caught.exception))

    def test_header_row_beyond_the_file_is_a_data_error(self):
        from app.core.data_io import load_delimited
        from app.core.errors import DataError

        path = os.path.join(self.tmp, "short.csv")
        with open(path, "w", encoding="utf-8") as fh:
            fh.write("a,b\n1,2\n")

        with self.assertRaises(DataError) as caught:
            load_delimited(path, header_row=9)
        self.assertIn("表头行", str(caught.exception))

    def test_ragged_csv_row_keeps_columns_beyond_the_header(self):
        from app.core.data_io import load_delimited

        path = os.path.join(self.tmp, "ragged.csv")
        with open(path, "w", encoding="utf-8") as fh:
            fh.write("a,b\n1,2,3,4\n")

        table = load_delimited(path)

        self.assertEqual(table.headers, ["a", "b", "列3", "列4"])
        self.assertEqual(table.as_records(), [
            {"a": "1", "b": "2", "列3": "3", "列4": "4"}])

    def test_json_rows_must_be_an_array(self):
        from app.core.data_io import load_json_table
        from app.core.errors import DataError

        path = os.path.join(self.tmp, "bad.json")
        with open(path, "w", encoding="utf-8") as fh:
            fh.write('{"headers": ["a"], "rows": "not-a-list"}')

        with self.assertRaises(DataError):
            load_json_table(path)

    def test_corrupt_workbook_raises_a_user_facing_error(self):
        from app.core.errors import EngineError
        from app.core.spreadsheet import OpenpyxlEngine

        path = os.path.join(self.tmp, "broken.xlsx")
        with open(path, "wb") as fh:
            fh.write(b"not a zip file")

        engine = OpenpyxlEngine()
        with self.assertRaises(EngineError):
            engine.open(path)


if __name__ == "__main__":
    unittest.main()
