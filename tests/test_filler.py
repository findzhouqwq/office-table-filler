import os
import shutil
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from app.core.filler import (ImageFillRequest, TextFillRequest,
                             CrossFillRequest, fill_from_images, fill_from_text,
                             fill_cross_files)
from app.core.models import ExtractionRule, FieldMapping, MappingEntry, TargetRef
from app.core.ocr import ManualOcrEngine
from app.core.preview import build_image_preview, build_text_preview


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

    def test_image_fields_skips_rows_that_map_to_nothing(self):
        target = self._out("img_unmapped.xlsx")
        shutil.copy2(os.path.join(self.samples, "samples", "target.xlsx"), target)
        engine = ManualOcrEngine([], text="备注：无关内容")
        report = fill_from_images(ImageFillRequest(
            images=[os.path.join(self.samples, "samples", "table.png")],
            target_path=target, output_path=target, mode="fields",
            append=True,
            column_plan=[FieldMapping(target="姓名", source="姓名")],
        ), ocr_engine=engine)

        self.assertEqual(report.written, 0)
        self.assertTrue(any("未映射" in warning for warning in report.warnings))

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

    def test_corrupt_office_targets_are_reported_without_traceback(self):
        from app.core.errors import AppError

        for extension, kind in ((".docx", "docx_placeholder"),
                                (".pptx", "pptx_placeholder")):
            with self.subTest(extension=extension):
                target = os.path.join(self.tmp, "broken" + extension)
                with open(target, "wb") as fh:
                    fh.write(b"not an office package")

                with self.assertRaises(AppError) as caught:
                    fill_cross_files(CrossFillRequest(
                        source_paths=[self._csv()], target_paths=[target],
                        output_dir=os.path.join(self.tmp, "out_broken"),
                        batch_by_row=False,
                        mappings=[MappingEntry(source="姓名", target=TargetRef(
                            kind=kind, placeholder="姓名"))],
                    ))
                self.assertIn("无法打开", str(caught.exception))

    def test_macro_enabled_office_targets_are_rejected_with_guidance(self):
        from app.core.errors import FillError

        for extension, replacement in ((".docm", ".docx"), (".pptm", ".pptx")):
            with self.subTest(extension=extension):
                target = os.path.join(self.tmp, "macro" + extension)
                with open(target, "wb") as fh:
                    fh.write(b"placeholder")

                with self.assertRaises(FillError) as caught:
                    fill_cross_files(CrossFillRequest(
                        source_paths=[self._csv()], target_paths=[target],
                        output_dir=os.path.join(self.tmp, "out_macro"),
                        mappings=[MappingEntry(source="姓名", target=TargetRef(
                            kind="docx_placeholder" if extension == ".docm"
                            else "pptx_placeholder", placeholder="姓名"))],
                    ))

                message = str(caught.exception)
                self.assertIn(extension, message)
                self.assertIn(replacement, message)

    def test_cross_fill_reports_missing_target_by_name(self):
        from app.core.errors import DataError

        missing = os.path.join(self.tmp, "missing.xlsx")
        with self.assertRaises(DataError) as caught:
            fill_cross_files(CrossFillRequest(
                source_paths=[self._csv()], target_paths=[missing],
                output_dir=os.path.join(self.tmp, "out_missing"),
                mappings=[MappingEntry(source="姓名", target=TargetRef(
                    kind="xlsx_cell", cell="A1"))],
            ))
        self.assertIn("missing.xlsx", str(caught.exception))

    def test_cross_fill_unwritable_output_dir_is_a_user_error(self):
        from app.core.errors import AppError

        target = self._xlsx(os.path.join(self.tmp, "in", "target.xlsx"))
        blocker = os.path.join(self.tmp, "blocker")
        with open(blocker, "w", encoding="utf-8") as fh:
            fh.write("not a directory")
        output_dir = os.path.join(blocker, "sub")

        with self.assertRaises(AppError) as caught:
            fill_cross_files(CrossFillRequest(
                source_paths=[self._csv()], target_paths=[target],
                output_dir=output_dir,
                mappings=[MappingEntry(source="姓名", target=TargetRef(
                    kind="xlsx_cell", cell="K1"))],
            ))
        self.assertIn("输出目录", str(caught.exception))

    def test_text_fill_skips_blank_records_without_leaving_gaps(self):
        target = self._xlsx(os.path.join(self.tmp, "blank.xlsx"))
        report = fill_from_text(TextFillRequest(
            records=[
                {"姓名": "", "工号": ""},
                {"姓名": "张三", "工号": "E001"},
                {"姓名": "李四", "工号": "E002"},
            ],
            target_path=target, output_path=target, append=True,
        ))

        self.assertEqual(report.written, 2)
        self.assertTrue(any("跳过 1 条空记录" in warning for warning in report.warnings))
        workbook = load_workbook(target)
        self.assertEqual(workbook.active["A2"].value, "张三")
        self.assertEqual(workbook.active["A3"].value, "李四")
        workbook.close()

    def test_text_preview_skips_blank_records(self):
        target = self._xlsx(os.path.join(self.tmp, "preview_blank.xlsx"))
        preview = build_text_preview(TextFillRequest(
            target_path=target,
            records=[{"姓名": "", "工号": ""}, {"姓名": "李四", "工号": "E002"}],
        ))
        self.assertTrue(preview.ok, preview.issues.to_text())
        self.assertEqual(preview.total_rows, 1)
        self.assertEqual(preview.rows[0][0], "李四")

    def test_text_fill_still_writes_mapping_defaults_for_blank_values(self):
        target = self._xlsx(os.path.join(self.tmp, "default.xlsx"))
        report = fill_from_text(TextFillRequest(
            records=[{"姓名": ""}], target_path=target, output_path=target,
            append=True,
            column_plan=[FieldMapping(
                target="姓名", source="姓名", default="匿名")],
        ))

        self.assertEqual(report.written, 1)
        workbook = load_workbook(target)
        self.assertEqual(workbook.active["A2"].value, "匿名")
        workbook.close()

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


class PlaceholderSafetyTests(unittest.TestCase):
    """Placeholder substitution must not mutate templates or re-substitute data."""

    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="tf_ph_")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _source(self, text="a,b\n{{b}},X\n"):
        path = os.path.join(self.tmp, "source.csv")
        with open(path, "w", encoding="utf-8-sig") as fh:
            fh.write(text)
        return path

    def _placeholders(self, kind):
        return [
            MappingEntry(source="a", target=TargetRef(kind=kind, placeholder="a")),
            MappingEntry(source="b", target=TargetRef(kind=kind, placeholder="b")),
        ]

    def test_docx_inserted_value_is_not_substituted_again(self):
        import docx

        template = os.path.join(self.tmp, "t.docx")
        document = docx.Document()
        document.add_paragraph("{{a}}")
        document.save(template)
        out_dir = os.path.join(self.tmp, "out")

        fill_cross_files(CrossFillRequest(
            source_paths=[self._source()], target_paths=[template],
            output_dir=out_dir, batch_by_row=False,
            mappings=self._placeholders("docx_placeholder"),
        ))

        text = docx.Document(os.path.join(out_dir, "t.docx")).paragraphs[0].text
        self.assertEqual(text, "{{b}}")

    def test_docx_without_headers_does_not_gain_header_parts(self):
        import docx
        import zipfile

        def parts(path):
            with zipfile.ZipFile(path) as archive:
                return {name for name in archive.namelist()
                        if name.startswith("word/header")
                        or name.startswith("word/footer")}

        template = os.path.join(self.tmp, "plain.docx")
        document = docx.Document()
        document.add_paragraph("{{a}}")
        document.save(template)
        self.assertEqual(parts(template), set())

        out_dir = os.path.join(self.tmp, "out_parts")
        fill_cross_files(CrossFillRequest(
            source_paths=[self._source()], target_paths=[template],
            output_dir=out_dir, batch_by_row=False,
            mappings=self._placeholders("docx_placeholder"),
        ))

        self.assertEqual(parts(os.path.join(out_dir, "plain.docx")), set())

    def test_multiple_and_adjacent_docx_placeholders(self):
        import docx

        template = os.path.join(self.tmp, "multi.docx")
        document = docx.Document()
        document.add_paragraph("{{a}}{{b}}-{{a}}")
        document.save(template)
        out_dir = os.path.join(self.tmp, "out_multi")

        fill_cross_files(CrossFillRequest(
            source_paths=[self._source("a,b\nA,B\n")], target_paths=[template],
            output_dir=out_dir, batch_by_row=False,
            mappings=self._placeholders("docx_placeholder"),
        ))

        text = docx.Document(os.path.join(out_dir, "multi.docx")).paragraphs[0].text
        self.assertEqual(text, "AB-A")

    def test_pptx_inserted_value_is_not_substituted_again(self):
        from pptx import Presentation
        from pptx.util import Inches

        template = os.path.join(self.tmp, "t.pptx")
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1))
        box.text_frame.text = "{{a}}"
        presentation.save(template)
        out_dir = os.path.join(self.tmp, "out_ppt")

        fill_cross_files(CrossFillRequest(
            source_paths=[self._source()], target_paths=[template],
            output_dir=out_dir, batch_by_row=False,
            mappings=self._placeholders("pptx_placeholder"),
        ))

        output = Presentation(os.path.join(out_dir, "t.pptx"))
        text = output.slides[0].shapes[0].text_frame.text
        self.assertEqual(text, "{{b}}")

    def test_pptx_table_cell_keeps_its_run_formatting(self):
        from pptx import Presentation
        from pptx.util import Inches

        template = os.path.join(self.tmp, "cell.pptx")
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        shape = slide.shapes.add_table(
            1, 1, Inches(1), Inches(1), Inches(3), Inches(1))
        run = shape.table.cell(0, 0).text_frame.paragraphs[0].add_run()
        run.text = "占位"
        run.font.bold = True
        presentation.save(template)

        source = os.path.join(self.tmp, "cell.csv")
        with open(source, "w", encoding="utf-8-sig") as fh:
            fh.write("姓名\n张三\n")
        out_dir = os.path.join(self.tmp, "out_cell_ppt")

        fill_cross_files(CrossFillRequest(
            source_paths=[source], target_paths=[template],
            output_dir=out_dir, batch_by_row=False,
            mappings=[MappingEntry(source="姓名", target=TargetRef(
                kind="pptx_table_cell", slide=0, table=0, row=0, col=0))],
        ))

        output = Presentation(os.path.join(out_dir, "cell.pptx"))
        cell = output.slides[0].shapes[0].table.cell(0, 0)
        self.assertEqual(cell.text_frame.text, "张三")
        self.assertTrue(cell.text_frame.paragraphs[0].runs[0].font.bold)


if __name__ == "__main__":
    unittest.main()
