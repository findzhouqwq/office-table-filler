import os
import shutil
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from app.core.errors import CancelledError, DataError, FillError
from app.core.filler import (ImageFillRequest, TextFillRequest,
                             CrossFillRequest, fill_from_images, fill_from_text,
                             fill_cross_files)
from app.core.models import ExtractionRule, FieldMapping, MappingEntry, TargetRef
from app.core.ocr import ManualOcrEngine
from app.core.preview import build_cross_preview, build_image_preview, build_text_preview


class FillerTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        import make_samples
        cls.samples = os.path.dirname(make_samples.__file__)
        # ensure samples exist
        for name in ("target.xlsx", "source.csv", "source.json", "template.docx",
                     "template.pptx", "table.png"):
            path = os.path.join(cls.samples, "samples", name)
            if not os.path.exists(path):
                make_samples.main()
        cls.tmp = tempfile.mkdtemp(prefix="tf_fill_")

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def _out(self, name):
        return os.path.join(self.tmp, name)

    def test_text_fill_appends(self):
        target = os.path.join(self.samples, "samples", "target.xlsx")
        out = self._out("text_out.xlsx")
        shutil.copy2(target, out)
        report = fill_from_text(TextFillRequest(
            text="姓名：李四\n工号：E010\n部门：财务部\n入职日期：2022-07-15",
            target_path=out,
            output_path=out,
            append=True,
            column_plan=[
                FieldMapping(target="姓名", source="姓名"),
                FieldMapping(target="工号", source="工号"),
                FieldMapping(target="部门", source="部门"),
                FieldMapping(target="入职日期", source="入职日期"),
            ],
        ))
        self.assertEqual(report.written, 1)
        from app.core.spreadsheet import OpenpyxlEngine
        eng = OpenpyxlEngine(); eng.open(out)
        self.assertEqual(eng.cell_value("员工表", "A4"), "李四")
        self.assertEqual(eng.cell_value("员工表", "B4"), "E010")
        eng.close()

    def test_text_preview_and_append_use_active_sheet_and_physical_columns(self):
        target = self._out("single_header.xlsx")
        wb = Workbook()
        ws = wb.create_sheet("目标")
        ws.append(["姓名", None, "部门"])
        wb.active = ws
        wb.save(target)
        wb.close()

        request = TextFillRequest(target_path=target, records=[{"部门": "财务"}])
        preview = build_text_preview(request)
        self.assertTrue(preview.ok, preview.issues.to_text())
        self.assertEqual(preview.headers, ["姓名", "列2", "部门"])
        self.assertEqual(preview.rows, [["", "", "财务"]])
        fill_from_text(request)

        with open(target, "rb") as stream:
            result = load_workbook(stream)
            self.assertEqual(result["目标"]["C1"].value, "部门")
            self.assertEqual(result["目标"]["C2"].value, "财务")
            self.assertEqual(result.worksheets[0]["A1"].value, None)
            result.close()

    def test_text_preview_shows_mapping_errors(self):
        target = os.path.join(self.samples, "samples", "target.xlsx")
        preview = build_text_preview(TextFillRequest(
            target_path=target, records=[{"姓名": "李四"}],
            column_plan=[FieldMapping(target="不存在", source="姓名")],
        ))
        self.assertFalse(preview.ok)
        self.assertIn("不存在", preview.issues.to_text())

    def test_image_fields_preview_and_fill_resolve_headers_before_clearing(self):
        target = self._out("clear_fields.xlsx")
        wb = Workbook()
        wb.active.append(["姓名", None, "部门"])
        wb.save(target)
        wb.close()
        engine = ManualOcrEngine([], text="部门：财务")
        request = ImageFillRequest(
            target_path=target, mode="fields", clear_sheet=True,
            images=[os.path.join(self.samples, "samples", "table.png")],
            column_plan=[FieldMapping(target="部门", source="部门")],
        )
        preview = build_image_preview(request, ocr_engine=engine)
        self.assertTrue(preview.ok, preview.issues.to_text())
        self.assertEqual(preview.rows, [["", "", "财务"]])
        fill_from_images(request, ocr_engine=engine)
        with open(target, "rb") as stream:
            result = load_workbook(stream)
            self.assertEqual(result.active["C1"].value, "财务")
            self.assertIsNone(result.active["C2"].value)
            result.close()

    def test_image_fields_mode(self):
        target = os.path.join(self.samples, "samples", "target.xlsx")
        out = self._out("img_fields.xlsx")
        shutil.copy2(target, out)
        words = [("李四", 10, 10, 40, 20), ("E010", 60, 10, 40, 20)]
        engine = ManualOcrEngine(words, text="姓名：李四\n工号：E010")
        report = fill_from_images(ImageFillRequest(
            images=[os.path.join(self.samples, "samples", "table.png")],
            target_path=out, output_path=out, mode="fields", append=True,
            column_plan=[FieldMapping(target="姓名", source="姓名"),
                         FieldMapping(target="工号", source="工号")],
        ), ocr_engine=engine)
        self.assertEqual(report.written, 1)

    def test_image_grid_mode(self):
        target = os.path.join(self.samples, "samples", "target.xlsx")
        out = self._out("img_grid.xlsx")
        shutil.copy2(target, out)
        # words positioned inside the detected 4x3 grid of table.png
        cells = [
            (0, 0, "姓名"), (1, 0, "工号"), (2, 0, "部门"), (3, 0, "入职日期"),
            (0, 1, "李四"), (1, 1, "E010"), (2, 1, "财务部"), (3, 1, "2022-07-15"),
        ]
        words = []
        for col, row, text in cells:
            x = col * 175 + 20
            y = row * 133 + 45
            words.append((text, x, y, 120, 40))
        engine = ManualOcrEngine(words, text="")
        with patch.object(engine, "recognize", wraps=engine.recognize) as recognize, \
             patch.object(engine, "recognize_with_image", wraps=engine.recognize_with_image) as with_image:
            report = fill_from_images(ImageFillRequest(
                images=[os.path.join(self.samples, "samples", "table.png")],
                target_path=out, output_path=out, mode="grid", append=True,
            ), ocr_engine=engine)
            recognize.assert_not_called()
            with_image.assert_called_once()
        self.assertGreater(report.written, 0)
        from app.core.spreadsheet import OpenpyxlEngine
        eng = OpenpyxlEngine(); eng.open(out)
        self.assertEqual(eng.cell_value("员工表", "A4"), "姓名")
        self.assertEqual(eng.cell_value("员工表", "B4"), "工号")
        self.assertEqual(eng.cell_value("员工表", "A5"), "李四")
        eng.close()

    def test_cross_files_xlsx(self):
        target = os.path.join(self.samples, "samples", "target.xlsx")
        out_dir = os.path.join(self.tmp, "cross_xlsx")
        os.makedirs(out_dir, exist_ok=True)
        report = fill_cross_files(CrossFillRequest(
            source_paths=[os.path.join(self.samples, "samples", "source.csv")],
            target_paths=[target],
            output_dir=out_dir,
            mappings=[
                MappingEntry(source="姓名", target=TargetRef(kind="xlsx_cell", cell="K1")),
                MappingEntry(source="工号", target=TargetRef(kind="xlsx_cell", cell="L1")),
            ],
        ))
        self.assertEqual(report.written, 6)  # 2 mappings x 3 source rows
        out_path = os.path.join(out_dir, "target.xlsx")
        self.assertTrue(os.path.exists(out_path))
        from app.core.spreadsheet import OpenpyxlEngine
        eng = OpenpyxlEngine(); eng.open(out_path)
        self.assertEqual(eng.cell_value("员工表", "K1"), "李四")
        self.assertEqual(eng.cell_value("员工表", "K2"), "王五")
        self.assertEqual(eng.cell_value("员工表", "K3"), "赵六")
        eng.close()

    def test_cross_files_docx_placeholder(self):
        target = os.path.join(self.samples, "samples", "template.docx")
        out_dir = os.path.join(self.tmp, "cross_docx")
        os.makedirs(out_dir, exist_ok=True)
        report = fill_cross_files(CrossFillRequest(
            source_paths=[os.path.join(self.samples, "samples", "source.csv")],
            target_paths=[target],
            output_dir=out_dir,
            batch_by_row=True,
            mappings=[
                MappingEntry(source="姓名", target=TargetRef(kind="docx_placeholder", placeholder="姓名")),
                MappingEntry(source="工号", target=TargetRef(kind="docx_placeholder", placeholder="工号")),
            ],
        ))
        self.assertEqual(report.written, 6)  # 2 mappings x 3 source rows
        first = os.path.join(out_dir, "template_001.docx")
        self.assertTrue(os.path.exists(first))
        import docx
        text = "\n".join(p.text for p in docx.Document(first).paragraphs)
        self.assertIn("李四", text)
        self.assertNotIn("{{姓名}}", text)

    def test_cross_files_pptx_table(self):
        target = os.path.join(self.samples, "samples", "template.pptx")
        out_dir = os.path.join(self.tmp, "cross_pptx")
        os.makedirs(out_dir, exist_ok=True)
        report = fill_cross_files(CrossFillRequest(
            source_paths=[os.path.join(self.samples, "samples", "source.csv")],
            target_paths=[target],
            output_dir=out_dir,
            batch_by_row=False,
            mappings=[
                MappingEntry(source="姓名", target=TargetRef(kind="pptx_table_cell", slide=0, table=0, row=1, col=0)),
                MappingEntry(source="工号", target=TargetRef(kind="pptx_table_cell", slide=0, table=0, row=1, col=1)),
            ],
        ))
        self.assertEqual(report.written, 2)
        from pptx import Presentation
        prs = Presentation(os.path.join(out_dir, "template.pptx"))
        table_shape = [s for s in prs.slides[0].shapes
                       if getattr(s, "has_table", False) and s.has_table][0]
        table = table_shape.table
        self.assertEqual(table.cell(1, 0).text, "李四")
        self.assertEqual(table.cell(1, 1).text, "E010")


    def test_cross_files_does_not_overwrite_target(self):
        """An empty output dir must not destroy the source template."""
        target = os.path.join(self.samples, "samples", "target.xlsx")
        work_dir = os.path.join(self.tmp, "in_place")
        os.makedirs(work_dir, exist_ok=True)
        local_target = os.path.join(work_dir, "target.xlsx")
        shutil.copy2(target, local_target)
        before = os.path.getmtime(local_target)
        report = fill_cross_files(CrossFillRequest(
            source_paths=[os.path.join(self.samples, "samples", "source.csv")],
            target_paths=[local_target],
            output_dir=work_dir,
            mappings=[MappingEntry(source="姓名", target=TargetRef(kind="xlsx_cell", cell="K1"))],
        ))
        self.assertGreater(report.written, 0)
        self.assertTrue(os.path.exists(os.path.join(work_dir, "target_filled.xlsx")))
        self.assertEqual(os.path.getmtime(local_target), before)

    def test_text_fill_default_plan_uses_headers(self):
        target = os.path.join(self.samples, "samples", "target.xlsx")
        out = self._out("text_default.xlsx")
        shutil.copy2(target, out)
        report = fill_from_text(TextFillRequest(
            records=[{"姓名": "周九", "工号": "E099"}],
            target_path=out, output_path=out, append=True,
        ))
        self.assertEqual(report.written, 1)
        from app.core.spreadsheet import OpenpyxlEngine
        eng = OpenpyxlEngine(); eng.open(out)
        self.assertEqual(eng.cell_value("员工表", "A4"), "周九")
        self.assertEqual(eng.cell_value("员工表", "B4"), "E099")
        eng.close()

    def test_text_dry_run_does_not_save(self):
        target = os.path.join(self.samples, "samples", "target.xlsx")
        out = self._out("text_dry.xlsx")
        shutil.copy2(target, out)
        before = os.path.getmtime(out)
        report = fill_from_text(TextFillRequest(
            records=[{"姓名": "预览"}],
            target_path=out, output_path=out,
            dry_run=True,
        ))
        self.assertEqual(report.written, 1)
        self.assertEqual(report.output_path, "")
        self.assertEqual(os.path.getmtime(out), before)
        self.assertFalse([n for n in os.listdir(self.tmp)
                          if n.startswith("text_dry.bak-")])

    def test_in_place_save_creates_backup(self):
        target = os.path.join(self.samples, "samples", "target.xlsx")
        out = self._out("text_backup.xlsx")
        shutil.copy2(target, out)
        request = TextFillRequest(
            records=[{"姓名": "备份测试"}],
            target_path=out, output_path=out,
        )
        fill_from_text(request)
        fill_from_text(request)
        backups = [n for n in os.listdir(self.tmp) if n.startswith("text_backup.bak-")]
        self.assertTrue(backups)

    def test_row_writer_from_plan_matches_single_row_helper(self):
        """The reusable writer must produce exactly what the one-shot call does."""
        from app.core.filler import row_values_from_plan, row_writer_from_plan

        header_map = {"姓名": "A", "工号": "B", "部门": "C"}
        plan = [FieldMapping(target="姓名", source="姓名"),
                FieldMapping(target="工号", source="工号"),
                FieldMapping(target="部门", source="部门")]
        build = row_writer_from_plan(plan, header_map, 3)
        for record in (
            {"姓名": "张三", "工号": "E001", "部门": "市场部"},
            # Field names that only match after normalisation exercise the
            # lazy lookup fallback.
            {" 姓名 ": "李四", "工号：": "E002", "部门": "财务部"},
            {"姓名": None, "工号": "E003"},
        ):
            self.assertEqual(build(record),
                             row_values_from_plan(plan, record, header_map, 3))

    def test_rectangular_row_keeps_width_for_missing_fields(self):
        from app.core.filler import row_values_from_plan

        plan = [FieldMapping(target="AZ", source="missing")]
        self.assertEqual(row_values_from_plan(plan, {}, {}, 1), [""] * 52)

    def test_row_writer_without_plan_lays_fields_out_in_order(self):
        from app.core.filler import row_writer_from_plan

        build = row_writer_from_plan([], {}, 1)
        self.assertEqual(build({"a": "1", "b": "2"}), ["1", "2"])

    def test_merge_sources_unions_headers(self):
        from app.core.filler import merge_sources

        first = self._out("merge_a.csv")
        second = self._out("merge_b.csv")
        with open(first, "w", encoding="utf-8-sig") as fh:
            fh.write("姓名,工号\n张三,E001\n")
        with open(second, "w", encoding="utf-8-sig") as fh:
            fh.write("工号,部门\nE002,财务部\n")

        table = merge_sources([first, second], "", 1)
        self.assertEqual(table.headers, ["姓名", "工号", "部门"])
        self.assertEqual(table.rows, [["张三", "E001", ""],
                                      ["", "E002", "财务部"]])

    def test_cross_fill_writes_cells_in_record_order(self):
        """Batched cell writes must still land one row per record, in order."""
        out_dir = os.path.join(self.tmp, "cross_order")
        os.makedirs(out_dir, exist_ok=True)
        source = self._out("order_src.csv")
        with open(source, "w", encoding="utf-8-sig") as fh:
            fh.write("姓名,工号\n张三,E001\n李四,E002\n王五,E003\n")
        target = self._out("order_target.xlsx")
        from openpyxl import Workbook
        wb = Workbook(); wb.active.title = "员工表"; wb.active.append(["姓名", "工号"])
        wb.save(target)

        report = fill_cross_files(CrossFillRequest(
            source_paths=[source], target_paths=[target], output_dir=out_dir,
            mappings=[MappingEntry(source="姓名", target=TargetRef(kind="xlsx_cell", cell="D1")),
                      MappingEntry(source="工号", target=TargetRef(kind="xlsx_cell", cell="E1"))],
        ))
        self.assertEqual(report.written, 6)
        from app.core.spreadsheet import OpenpyxlEngine
        eng = OpenpyxlEngine(); eng.open(os.path.join(out_dir, "order_target.xlsx"))
        try:
            self.assertEqual([eng.cell_value("员工表", f"D{r}") for r in (1, 2, 3)],
                             ["张三", "李四", "王五"])
            self.assertEqual([eng.cell_value("员工表", f"E{r}") for r in (1, 2, 3)],
                             ["E001", "E002", "E003"])
        finally:
            eng.close()


class DataSafetyTests(unittest.TestCase):
    """Regression tests for data-loss bugs found during review."""

    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="tf_safety_")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _csv(self, name="source.csv", text="姓名,工号\n张三,E001\n李四,E002\n"):
        path = os.path.join(self.tmp, name)
        with open(path, "w", encoding="utf-8-sig") as fh:
            fh.write(text)
        return path

    def _xlsx(self, path, sheet="员工表", rows=None):
        wb = Workbook()
        ws = wb.active
        ws.title = sheet
        for row in (rows or [["姓名", "工号"]]):
            ws.append(row)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        wb.save(path)
        wb.close()
        return path

    def test_sparse_mapping_preserves_unmapped_formulas_and_existing_cells(self):
        target = self._xlsx(os.path.join(self.tmp, "target.xlsx"),
                            rows=[["姓名", "计算", "备注"], ["原值", "=1+2", "保留"]])
        request = TextFillRequest(
            target_path=target, append=False,
            records=[{"编号": ""}, {"编号": "=456"}, {"编号": 0}],
            column_plan=[FieldMapping(target="AZ", source="编号")])
        preview = build_text_preview(request)
        self.assertTrue(preview.ok, preview.issues.to_text())
        self.assertEqual(preview.total_rows, 2)
        self.assertEqual([row[51] for row in preview.rows], ["=456", "0"])
        report = fill_from_text(request)
        self.assertEqual(report.written, 2)
        self.assertEqual(report.records[0].target, "员工表!AZ2")
        wb = load_workbook(target)
        try:
            ws = wb.active
            self.assertEqual(ws["A2"].value, "原值")
            self.assertEqual(ws["B2"].value, "=1+2")
            self.assertEqual(ws["C2"].value, "保留")
            self.assertEqual(ws["AZ2"].value, "=456")
            self.assertEqual(ws["AZ2"].data_type, "s")
            self.assertEqual(ws["AZ3"].value, "0")
        finally:
            wb.close()

    def test_auto_plan_leaves_absent_source_fields_untouched(self):
        target = self._xlsx(os.path.join(self.tmp, "auto.xlsx"),
                            rows=[["姓名", "计算"], ["旧值", "=1+2"]])
        request = TextFillRequest(target_path=target, append=False, records=[{"姓名": "新值"}])
        fill_from_text(request)
        wb = load_workbook(target)
        self.assertEqual(wb.active["A2"].value, "新值")
        self.assertEqual(wb.active["B2"].value, "=1+2")
        wb.close()

    def test_clear_sheet_empty_result_does_not_publish_a_blank_workbook(self):
        target = self._xlsx(os.path.join(self.tmp, "clear.xlsx"))
        request = TextFillRequest(records=[{"未映射": "值"}], target_path=target,
                                  clear_sheet=True)
        self.assertFalse(build_text_preview(request).ok)
        with self.assertRaises(DataError):
            fill_from_text(request)
        report = fill_from_images(ImageFillRequest(
            images=["scan.png"], target_path=target, clear_sheet=True, mode="fields",
        ), ocr_engine=ManualOcrEngine([], text=""))
        self.assertEqual(report.written, 0)
        self.assertFalse(report.output_path)
        self.assertEqual(os.listdir(self.tmp), ["clear.xlsx"])
        wb = load_workbook(target)
        self.assertEqual(wb.active["A1"].value, "姓名")
        wb.close()

    def test_clear_sheet_removes_old_merges_and_sparse_formatting(self):
        target = os.path.join(self.tmp, "merged.xlsx")
        wb = Workbook()
        wb.active.merge_cells("A1:C1")
        wb.active["A1"] = "旧标题"
        wb.active["XFD1048576"].number_format = "0.00"
        wb.save(target)
        wb.close()
        fill_from_text(TextFillRequest(
            records=[{"姓名": "张三"}], target_path=target, clear_sheet=True,
            column_plan=[FieldMapping(target="C", source="姓名")]))
        wb = load_workbook(target)
        self.assertEqual(wb.active["C1"].value, "张三")
        self.assertEqual(wb.active.max_row, 1)
        self.assertEqual(wb.active.max_column, 3)
        self.assertFalse(wb.active.merged_cells.ranges)
        wb.close()

    def test_text_preview_validates_values_beyond_the_sample(self):
        target = self._xlsx(os.path.join(self.tmp, "target.xlsx"))
        rows = [{"姓名": str(i)} for i in range(250)]
        request = TextFillRequest(target_path=target, records=rows)
        preview = build_text_preview(request)
        self.assertEqual(len(preview.rows), 200)
        self.assertEqual(preview.total_rows, 250)
        self.assertTrue(preview.truncated)
        rows[-1]["姓名"] = "字" * 32768
        preview = build_text_preview(request)
        self.assertFalse(preview.ok)
        self.assertIn("第250行", preview.issues.to_text())
        self.assertEqual(preview.headers, ["姓名", "工号"])
        self.assertTrue(preview.truncated)
        with self.assertRaises(FillError):
            fill_from_text(request)
        self.assertEqual(os.listdir(self.tmp), ["target.xlsx"])

    def test_conflicting_column_mappings_block_preview_and_execution(self):
        target = self._xlsx(os.path.join(self.tmp, "target.xlsx"))
        request = TextFillRequest(
            target_path=target, records=[{"姓名": "张三", "工号": "001"}],
            column_plan=[FieldMapping(target="姓名", source="姓名"),
                         FieldMapping(target="A", source="工号")])
        self.assertFalse(build_text_preview(request).ok)
        with self.assertRaisesRegex(FillError, "同时使用"):
            fill_from_text(request)

    def test_image_field_mode_preserves_gaps_and_uses_defaults(self):
        target = self._xlsx(os.path.join(self.tmp, "image.xlsx"),
                            rows=[["姓名", "=1+2", "部门"]])
        image = self._csv("scan.png")
        engine = ManualOcrEngine([], text="姓名：张三")
        request = ImageFillRequest(
            images=[image], target_path=target, mode="fields", append=False,
            column_plan=[FieldMapping(target="A", source="姓名"),
                         FieldMapping(target="C", source="部门", default="财务")])
        preview = build_image_preview(request, engine)
        self.assertEqual(preview.rows, [["张三", "", "财务"]])
        fill_from_images(request, engine)
        wb = load_workbook(target)
        self.assertEqual(wb.active["B1"].value, "=1+2")
        self.assertEqual(wb.active["C1"].value, "财务")
        wb.close()

    def test_cancel_after_processing_started_never_saves_text(self):
        target = self._xlsx(os.path.join(self.tmp, "cancel.xlsx"))
        updates = []
        request = TextFillRequest(target_path=target, records=[{"姓名": "张三"}] * 600)
        with self.assertRaises(CancelledError):
            fill_from_text(request, progress=updates.append, should_stop=lambda: bool(updates))
        self.assertTrue(updates)
        self.assertEqual(os.listdir(self.tmp), ["cancel.xlsx"])
        wb = load_workbook(target)
        self.assertEqual(wb.active.max_row, 1)
        wb.close()

    def test_failed_cross_fill_preserves_existing_output_and_creates_no_copy(self):
        target = self._xlsx(os.path.join(self.tmp, "target.xlsx"))
        output = self._xlsx(os.path.join(self.tmp, "out", "target.xlsx"), rows=[["保留"]])
        request = CrossFillRequest(
            source_paths=[self._csv()], target_paths=[target], overwrite=True,
            output_dir=os.path.dirname(output),
            mappings=[MappingEntry("姓名", TargetRef("xlsx_cell", cell="A1048576"))])
        preview = build_cross_preview(request)
        self.assertFalse(preview.ok)
        self.assertIn("行上限", preview.issues.to_text())
        with self.assertRaises(FillError):
            fill_cross_files(request)
        wb = load_workbook(output)
        self.assertEqual(wb.active["A1"].value, "保留")
        wb.close()
        self.assertEqual(os.listdir(request.output_dir), ["target.xlsx"])
        os.remove(output)
        with self.assertRaises(FillError):
            fill_cross_files(request)
        self.assertEqual(os.listdir(request.output_dir), [])

    def test_cross_preview_checks_only_values_destined_for_excel(self):
        source = self._csv(text="员工 ID,备注\n" + "007,正常\n" * 200 + "008," + "字" * 32768)
        target = self._xlsx(os.path.join(self.tmp, "target.xlsx"))
        request = CrossFillRequest(
            source_paths=[source], target_paths=[target],
            mappings=[MappingEntry("员工id", TargetRef("xlsx_cell", cell="B2"))])
        self.assertTrue(build_cross_preview(request).ok)
        for kind in ("xlsx_cell", "xlsx_rows"):
            request.mappings = [MappingEntry("备注", TargetRef(kind, cell="B2"))]
            preview = build_cross_preview(request)
            self.assertFalse(preview.ok)
            self.assertIn("第201行 · 备注", preview.issues.to_text())
            with self.assertRaisesRegex(FillError, "32767"):
                fill_cross_files(request)
        self.assertEqual(sorted(os.listdir(self.tmp)), ["source.csv", "target.xlsx"])

    def test_cross_fill_resolves_absolute_paths_duplicate_names_and_step(self):
        first = self._xlsx(os.path.join(self.tmp, "first", "target.xlsx"))
        second = self._xlsx(os.path.join(self.tmp, "second", "target.xlsx"))
        source = self._csv(text="姓名,姓名,员工 ID\n张三,甲,001\n李四,乙,002\n")
        request = CrossFillRequest(
            source_paths=[source], target_paths=[first, second],
            output_dir=os.path.join(self.tmp, "out"),
            mappings=[MappingEntry("姓名_2", TargetRef("xlsx_cell", file=second, cell="C2")),
                      MappingEntry("员工id", TargetRef("xlsx_cell", file="target.xlsx",
                                                      cell="$D$2", row=2))])
        preview = build_cross_preview(request)
        self.assertTrue(preview.ok, preview.issues.to_text())
        self.assertEqual(preview.headers[:2], ["姓名", "姓名_2"])
        self.assertIn("1 条映射", preview.details[0])
        report = fill_cross_files(request)
        self.assertEqual(report.written, 6)
        for name, expected in (("target.xlsx", None), ("target-2.xlsx", "甲")):
            wb = load_workbook(os.path.join(request.output_dir, name))
            self.assertEqual(wb.active["C2"].value, expected)
            self.assertEqual(wb.active["D4"].value, "002")
            wb.close()

    def test_word_and_slide_tokens_are_replaced_once_across_runs(self):
        import docx
        from pptx import Presentation
        from pptx.util import Inches

        word_path = os.path.join(self.tmp, "letter.docx")
        slide_path = os.path.join(self.tmp, "slide.pptx")
        doc = docx.Document()
        paragraph = doc.add_paragraph()
        paragraph.add_run("称呼：{{ 姓").bold = True
        paragraph.add_run("名 }}，{部门}。")
        doc.save(word_path)
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        frame = slide.shapes.add_textbox(0, 0, Inches(4), Inches(1)).text_frame
        first = frame.paragraphs[0].add_run()
        first.text = "称呼：{{ 姓"
        first.font.bold = True
        frame.paragraphs[0].add_run().text = "名 }}，{部门}。"
        prs.save(slide_path)
        request = CrossFillRequest(
            source_paths=[self._csv(text="姓名,部门\n{{部门}},财务\n")],
            target_paths=[word_path, slide_path], output_dir=os.path.join(self.tmp, "out"),
            mappings=[MappingEntry(name, TargetRef(kind, placeholder=name))
                      for kind in ("docx_placeholder", "pptx_placeholder")
                      for name in ("姓名", "部门", "缺失")])
        report = fill_cross_files(request)
        self.assertEqual(report.failed, 2)
        word = docx.Document(os.path.join(request.output_dir, "letter.docx"))
        slides = Presentation(os.path.join(request.output_dir, "slide.pptx"))
        for paragraph in (word.paragraphs[0], slides.slides[0].shapes[0].text_frame.paragraphs[0]):
            self.assertEqual(paragraph.text, "称呼：{{部门}}，财务。")
            self.assertTrue(paragraph.runs[0].font.bold)

    def test_overwrite_text_fill_keeps_the_header_row(self):
        target = self._xlsx(os.path.join(self.tmp, "target.xlsx"),
                            rows=[["姓名", "工号"], ["旧人", "E000"]])
        fill_from_text(TextFillRequest(
            records=[{"姓名": "新人", "工号": "E999"}],
            target_path=target, output_path=target, append=False,
        ))

        wb = load_workbook(target)
        sheet = wb.active
        self.assertEqual([sheet["A1"].value, sheet["B1"].value], ["姓名", "工号"])
        self.assertEqual([sheet["A2"].value, sheet["B2"].value], ["新人", "E999"])
        wb.close()

    def test_cross_fill_cancel_writes_no_output(self):
        from app.core.errors import CancelledError

        target = self._xlsx(os.path.join(self.tmp, "in", "target.xlsx"))
        out_dir = os.path.join(self.tmp, "out")

        with self.assertRaises(CancelledError):
            fill_cross_files(CrossFillRequest(
                source_paths=[self._csv()],
                target_paths=[target],
                output_dir=out_dir,
                mappings=[MappingEntry(
                    source="姓名", target=TargetRef(kind="xlsx_cell", cell="K1"))],
            ), should_stop=lambda: True)

        self.assertFalse(os.path.exists(os.path.join(out_dir, "target.xlsx")))

    def test_cross_fill_cancel_before_save_keeps_text_target(self):
        from app.core.errors import CancelledError

        target = self._xlsx(os.path.join(self.tmp, "target.xlsx"),
                            rows=[["姓名", "工号"], ["旧人", "E000"]])
        before = os.path.getmtime(target)

        with self.assertRaises(CancelledError):
            fill_from_text(TextFillRequest(
                records=[{"姓名": "新人", "工号": "E999"}],
                target_path=target, output_path=target, append=True,
            ), should_stop=lambda: True)

        self.assertEqual(os.path.getmtime(target), before)
        wb = load_workbook(target)
        self.assertEqual(wb.active["A2"].value, "旧人")
        wb.close()

    def test_same_basename_targets_do_not_overwrite_each_other(self):
        first = self._xlsx(os.path.join(self.tmp, "a", "员工.xlsx"),
                           rows=[["姓名", "标记"], ["", "A"]])
        second = self._xlsx(os.path.join(self.tmp, "b", "员工.xlsx"),
                            rows=[["姓名", "标记"], ["", "B"]])
        out_dir = os.path.join(self.tmp, "out")

        report = fill_cross_files(CrossFillRequest(
            source_paths=[self._csv()],
            target_paths=[first, second],
            output_dir=out_dir,
            mappings=[MappingEntry(
                source="姓名", target=TargetRef(kind="xlsx_cell", cell="K1"))],
        ))

        names = sorted(os.listdir(out_dir))
        self.assertIn("员工.xlsx", names)
        self.assertIn("员工-2.xlsx", names)
        self.assertTrue(any("自动改名" in warning for warning in report.warnings))

        markers = []
        for name in ("员工.xlsx", "员工-2.xlsx"):
            wb = load_workbook(os.path.join(out_dir, name))
            markers.append(wb.active["B2"].value)
            wb.close()
        self.assertEqual(sorted(markers), ["A", "B"])

    def test_overwrite_protects_other_templates_and_sources_in_output_dir(self):
        first = self._xlsx(os.path.join(self.tmp, "a", "员工.xlsx"), rows=[["模板 A"]])
        second = self._xlsx(os.path.join(self.tmp, "b", "员工.xlsx"), rows=[["模板 B"]])
        source = self._xlsx(os.path.join(self.tmp, "b", "员工-2.xlsx"),
                            rows=[["姓名"], ["张三"]])
        output = os.path.dirname(second)
        report = fill_cross_files(CrossFillRequest(
            source_paths=[source], target_paths=[first, second], output_dir=output,
            overwrite=True, mappings=[MappingEntry("姓名", TargetRef("xlsx_cell", cell="B2"))]))
        self.assertEqual(report.written, 2)
        for name, header, value in (("员工.xlsx", "模板 B", "张三"),
                                    ("员工-2.xlsx", "姓名", None),
                                    ("员工-3.xlsx", "模板 A", "张三")):
            wb = load_workbook(os.path.join(output, name))
            try:
                self.assertEqual(wb.active["A1"].value, header)
                self.assertEqual(wb.active["B2"].value, value)
            finally:
                wb.close()
        backups = [name for name in os.listdir(output) if ".bak-" in name]
        self.assertEqual(len(backups), 1)

    def test_text_fill_warns_about_duplicate_target_headers(self):
        target = self._xlsx(os.path.join(self.tmp, "dup.xlsx"),
                            rows=[["姓名", "姓名"], ["旧", "旧"]])
        report = fill_from_text(TextFillRequest(
            records=[{"姓名": "张三"}], target_path=target,
            output_path=target, append=True))

        self.assertTrue(any("表头重复" in warning for warning in report.warnings))

    def test_cross_fill_error_names_the_failing_file(self):
        import docx
        from app.core.errors import FillError

        target = os.path.join(self.tmp, "模板.docx")
        docx.Document().save(target)

        with self.assertRaises(FillError) as caught:
            fill_cross_files(CrossFillRequest(
                source_paths=[self._csv()], target_paths=[target],
                output_dir=os.path.join(self.tmp, "out_bad"),
                batch_by_row=False,
                mappings=[MappingEntry(source="姓名", target=TargetRef(
                    kind="docx_table_cell", table=5, row=0, col=0))],
            ))
        self.assertIn("模板.docx", str(caught.exception))

    def test_source_column_named_rows_is_not_overwritten(self):
        target = self._xlsx(os.path.join(self.tmp, "in", "target.xlsx"))
        source = self._csv("rows.csv", text="_rows,姓名\n原值,张三\n")
        out_dir = os.path.join(self.tmp, "out")

        fill_cross_files(CrossFillRequest(
            source_paths=[source], target_paths=[target], output_dir=out_dir,
            mappings=[MappingEntry(
                source="_rows", target=TargetRef(kind="xlsx_cell", cell="K1")),
                MappingEntry(
                    source="姓名", target=TargetRef(kind="xlsx_rows", cell="D1"))],
        ))

        wb = load_workbook(os.path.join(out_dir, "target.xlsx"))
        self.assertEqual(wb.active["K1"].value, "原值")
        wb.close()

    def test_existing_output_is_protected(self):
        target = self._xlsx(os.path.join(self.tmp, "in", "target.xlsx"))
        out_dir = os.path.join(self.tmp, "out")
        os.makedirs(out_dir)
        existing = os.path.join(out_dir, "target.xlsx")
        with open(existing, "w", encoding="utf-8") as fh:
            fh.write("用户已有文件")

        fill_cross_files(CrossFillRequest(
            source_paths=[self._csv()],
            target_paths=[target],
            output_dir=out_dir,
            mappings=[MappingEntry(
                source="姓名", target=TargetRef(kind="xlsx_cell", cell="K1"))],
        ))

        with open(existing, encoding="utf-8") as fh:
            self.assertEqual(fh.read(), "用户已有文件")
        self.assertTrue(os.path.exists(os.path.join(out_dir, "target-2.xlsx")))


class WordPlaceholderFormatTests(unittest.TestCase):
    """Replacing a placeholder must not flatten the paragraph's formatting."""

    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="tf_docx_")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _template(self):
        import docx
        from docx.shared import Pt, RGBColor

        path = os.path.join(self.tmp, "template.docx")
        document = docx.Document()
        paragraph = document.add_paragraph()
        bold = paragraph.add_run("姓名：")
        bold.bold = True
        value = paragraph.add_run("{{姓名}}")
        value.font.size = Pt(20)
        value.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)
        tail = paragraph.add_run("，部门：技术部")
        tail.italic = True

        split = document.add_paragraph()
        split.add_run("{{")
        split.add_run("工")
        split.add_run("号}}")

        table = document.add_table(rows=1, cols=1)
        table.cell(0, 0).text = "表内：{{姓名}}"
        document.sections[0].header.paragraphs[0].text = "页眉：{{姓名}}"
        document.save(path)
        return path

    def _fill(self, template):
        source = os.path.join(self.tmp, "source.csv")
        with open(source, "w", encoding="utf-8-sig") as fh:
            fh.write("姓名,工号\n张三,E001\n")
        out_dir = os.path.join(self.tmp, "out")
        report = fill_cross_files(CrossFillRequest(
            source_paths=[source], target_paths=[template],
            output_dir=out_dir, batch_by_row=False,
            mappings=[
                MappingEntry(source="姓名", target=TargetRef(
                    kind="docx_placeholder", placeholder="姓名")),
                MappingEntry(source="工号", target=TargetRef(
                    kind="docx_placeholder", placeholder="工号")),
            ],
        ))
        self.assertEqual(report.failed, 0)
        return os.path.join(out_dir, "template.docx")

    def test_formatting_outside_placeholder_is_preserved(self):
        import docx

        output = self._fill(self._template())
        paragraph = docx.Document(output).paragraphs[0]

        self.assertEqual(paragraph.text, "姓名：张三，部门：技术部")
        self.assertTrue(paragraph.runs[0].bold)
        self.assertTrue(paragraph.runs[-1].italic)
        self.assertEqual(paragraph.runs[1].text, "张三")
        self.assertGreater(paragraph.runs[1].font.size.pt, 15)

    def test_tables_headers_and_split_placeholders_are_replaced(self):
        import docx

        document = docx.Document(self._fill(self._template()))
        self.assertEqual(document.paragraphs[1].text, "E001")
        self.assertEqual(document.tables[0].cell(0, 0).text, "表内：张三")
        self.assertEqual(document.sections[0].header.paragraphs[0].text, "页眉：张三")


    def test_table_cell_keeps_its_run_formatting(self):
        import docx

        path = os.path.join(self.tmp, "cell.docx")
        document = docx.Document()
        table = document.add_table(rows=1, cols=1)
        run = table.cell(0, 0).paragraphs[0].add_run("占位")
        run.bold = True
        document.save(path)

        source = os.path.join(self.tmp, "source.csv")
        with open(source, "w", encoding="utf-8-sig") as fh:
            fh.write("姓名\n张三\n")
        out_dir = os.path.join(self.tmp, "out_cell")
        fill_cross_files(CrossFillRequest(
            source_paths=[source], target_paths=[path],
            output_dir=out_dir, batch_by_row=False,
            mappings=[MappingEntry(source="姓名", target=TargetRef(
                kind="docx_table_cell", table=0, row=0, col=0))],
        ))

        output = docx.Document(os.path.join(out_dir, "cell.docx"))
        cell = output.tables[0].cell(0, 0)
        self.assertEqual(cell.text, "张三")
        self.assertTrue(cell.paragraphs[0].runs[0].bold)


class CrossFillCorrectnessTests(unittest.TestCase):
    """Regression coverage for silent data loss / misplacement in cross-file fill."""

    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="tf_cross_values_")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _source_xlsx(self, rows):
        path = os.path.join(self.tmp, "source.xlsx")
        workbook = Workbook()
        for row in rows:
            workbook.active.append(row)
        workbook.save(path)
        workbook.close()
        return path

    def _target_xlsx(self, rows, name="target.xlsx"):
        path = os.path.join(self.tmp, name)
        workbook = Workbook()
        for row in rows:
            workbook.active.append(row)
        workbook.save(path)
        workbook.close()
        return path

    def test_docx_table_rows_converts_numbers_and_none_to_text(self):
        import docx

        source = self._source_xlsx([
            ["姓名", "金额", "备注"],
            ["张三", 123.45, None],
            ["李四", 0, "已核对"],
        ])
        template = os.path.join(self.tmp, "模板.docx")
        document = docx.Document()
        table = document.add_table(rows=1, cols=3)
        for index, head in enumerate(["姓名", "金额", "备注"]):
            table.cell(0, index).text = head
        document.save(template)
        out_dir = os.path.join(self.tmp, "out_docx_rows")

        fill_cross_files(CrossFillRequest(
            source_paths=[source], target_paths=[template],
            output_dir=out_dir, batch_by_row=False,
            mappings=[MappingEntry(source="金额", target=TargetRef(
                kind="docx_table_rows", table=0, row_start=0))],
        ))

        result = docx.Document(os.path.join(out_dir, "模板.docx")).tables[0]
        self.assertEqual([c.text for c in result.rows[1].cells],
                         ["张三", "123.45", ""])
        self.assertEqual([c.text for c in result.rows[2].cells],
                         ["李四", "0", "已核对"])

    def test_xlsx_rows_honours_the_anchor_column(self):
        source = os.path.join(self.tmp, "source.csv")
        with open(source, "w", encoding="utf-8-sig") as fh:
            fh.write("姓名,工号\n张三,E001\n李四,E002\n")
        target = self._target_xlsx([["占位", ""]], "rows_target.xlsx")
        out_dir = os.path.join(self.tmp, "out_rows")

        fill_cross_files(CrossFillRequest(
            source_paths=[source], target_paths=[target],
            output_dir=out_dir,
            mappings=[MappingEntry(source="姓名", target=TargetRef(
                kind="xlsx_rows", cell="C2"))],
        ))

        workbook = load_workbook(os.path.join(out_dir, "rows_target.xlsx"))
        sheet = workbook.active
        self.assertIsNone(sheet["A2"].value)
        self.assertIsNone(sheet["B2"].value)
        self.assertEqual([sheet["C2"].value, sheet["D2"].value],
                         ["张三", "E001"])
        self.assertEqual([sheet["C3"].value, sheet["D3"].value],
                         ["李四", "E002"])
        workbook.close()

    def test_empty_source_cells_use_mapping_defaults_in_xlsx_and_docx(self):
        import docx

        source = self._source_xlsx([
            ["姓名", "金额", "备注"],
            ["张三", 0, None],
            ["李四", "", ""],
        ])
        target = self._target_xlsx([["姓名", "金额", "备注"]], "defaults.xlsx")
        out_xlsx = os.path.join(self.tmp, "out_defaults")
        fill_cross_files(CrossFillRequest(
            source_paths=[source], target_paths=[target],
            output_dir=out_xlsx,
            mappings=[
                MappingEntry(source="姓名", target=TargetRef(
                    kind="xlsx_cell", cell="A2", row=1)),
                MappingEntry(source="金额", target=TargetRef(
                    kind="xlsx_cell", cell="B2", row=1), default="0.00"),
                MappingEntry(source="备注", target=TargetRef(
                    kind="xlsx_cell", cell="C2", row=1), default="待补充"),
            ],
        ))
        workbook = load_workbook(os.path.join(out_xlsx, "defaults.xlsx"))
        sheet = workbook.active
        self.assertEqual([sheet["A2"].value, sheet["B2"].value, sheet["C2"].value],
                         ["张三", "0", "待补充"])
        self.assertEqual([sheet["A3"].value, sheet["B3"].value, sheet["C3"].value],
                         ["李四", "0.00", "待补充"])
        workbook.close()

        template = os.path.join(self.tmp, "defaults.docx")
        document = docx.Document()
        document.add_paragraph("备注：{{备注}}")
        document.save(template)
        out_docx = os.path.join(self.tmp, "out_defaults_docx")
        fill_cross_files(CrossFillRequest(
            source_paths=[source], target_paths=[template],
            output_dir=out_docx,
            mappings=[MappingEntry(source="备注", target=TargetRef(
                kind="docx_placeholder", placeholder="备注"), default="待补充")],
        ))
        filled = docx.Document(os.path.join(out_docx, "defaults_001.docx"))
        self.assertEqual(filled.paragraphs[0].text, "备注：待补充")

    def test_pptx_table_cell_keeps_font_and_paragraph_formatting(self):
        from pptx import Presentation
        from pptx.dml.color import RGBColor
        from pptx.enum.text import PP_ALIGN
        from pptx.util import Inches, Pt

        source = os.path.join(self.tmp, "pptx_source.csv")
        with open(source, "w", encoding="utf-8-sig") as fh:
            fh.write("姓名\n张三\n")
        template = os.path.join(self.tmp, "styled.pptx")
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        shape = slide.shapes.add_table(2, 1, Inches(1), Inches(1),
                                       Inches(3), Inches(1.2))
        table = shape.table
        table.cell(0, 0).text = "姓名"
        run = table.cell(1, 0).text_frame.paragraphs[0].add_run()
        run.text = "占位"
        run.font.bold = True
        run.font.size = Pt(24)
        run.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)
        table.cell(1, 0).text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
        prs.save(template)
        out_dir = os.path.join(self.tmp, "out_pptx_style")

        fill_cross_files(CrossFillRequest(
            source_paths=[source], target_paths=[template],
            output_dir=out_dir, batch_by_row=False,
            mappings=[MappingEntry(source="姓名", target=TargetRef(
                kind="pptx_table_cell", slide=0, table=0, row=1, col=0))],
        ))

        result = Presentation(os.path.join(out_dir, "styled.pptx"))
        cell = [s for s in result.slides[0].shapes
                if getattr(s, "has_table", False) and s.has_table][0].table.cell(1, 0)
        self.assertEqual(cell.text, "张三")
        paragraph = cell.text_frame.paragraphs[0]
        self.assertEqual(paragraph.alignment, PP_ALIGN.RIGHT)
        styled = paragraph.runs[0].font
        self.assertTrue(styled.bold)
        self.assertEqual(styled.size.pt, 24)
        self.assertEqual(str(styled.color.rgb), "C00000")

    def test_append_ignores_formatted_empty_rows(self):
        from openpyxl.styles import Border, Side

        target = self._target_xlsx([
            ["姓名", "工号"], ["旧人", "E000"],
        ], "styled_empty.xlsx")
        workbook = load_workbook(target)
        side = Side(style="thin")
        workbook.active["A600"].border = Border(bottom=side)
        workbook.active["B600"].border = Border(bottom=side)
        workbook.save(target)
        workbook.close()

        report = fill_from_text(TextFillRequest(
            records=[{"姓名": "新人", "工号": "E999"}],
            target_path=target, output_path=target, append=True,
        ))
        self.assertEqual(report.written, 1)
        result = load_workbook(target)
        sheet = result.active
        self.assertEqual([sheet["A3"].value, sheet["B3"].value],
                         ["新人", "E999"])
        self.assertIsNone(sheet["A600"].value)
        result.close()


if __name__ == "__main__":
    unittest.main()
