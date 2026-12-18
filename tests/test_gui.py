"""Headless smoke tests for the PySide6 UI.

Run with::

    QT_QPA_PLATFORM=offscreen python -m unittest tests.test_gui -v
"""

import os
import sys
import time
import unittest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication  # noqa: E402


def wait_for_worker(tab, timeout=10.0):
    """Pump Qt events until the tab's background worker has finished."""
    deadline = time.monotonic() + timeout
    while getattr(tab, "worker", None) is not None and time.monotonic() < deadline:
        QApplication.processEvents()
        time.sleep(0.01)
    QApplication.processEvents()
    return getattr(tab, "worker", None) is None


def wait_until(predicate, timeout=10.0):
    """Pump Qt events until *predicate* is true (timers included)."""
    deadline = time.monotonic() + timeout
    while not predicate() and time.monotonic() < deadline:
        QApplication.processEvents()
        time.sleep(0.01)
    QApplication.processEvents()
    return predicate()


class GuiSmokeTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication(sys.argv)

    def test_mapping_widgets_construct(self):
        from app.ui.mapping_widgets import PlanTable, RuleTable, TargetTable
        from app.core.models import ExtractionRule, FieldMapping, MappingEntry, TargetRef

        rules = RuleTable()
        rules.load([ExtractionRule(field="姓名", pattern_type="label", pattern="姓名")])
        self.assertEqual(len(rules.to_rules()), 1)

        plan = PlanTable()
        plan.load([FieldMapping(target="A", source="姓名")])
        self.assertEqual(plan.to_plan()[0].target, "A")

        targets = TargetTable()
        targets.load([MappingEntry(source="姓名",
                                    target=TargetRef(kind="xlsx_cell", file="t.xlsx",
                                                      sheet="S", cell="A1", row=1))])
        self.assertEqual(len(targets.to_entries("t.xlsx")), 1)
        # close the C-level objects we created
        for w in (rules, plan, targets):
            w.close()

    def test_main_window_constructs(self):
        from app.ui.main_window import MainWindow
        win = MainWindow()
        self.assertEqual(win.tabs.count(), 3)
        win.close()

    def test_workspace_navigation_updates_current_page_and_heading(self):
        from app.ui.main_window import MainWindow, WORKSPACES

        win = MainWindow()
        try:
            for index, (page, title, _) in enumerate(WORKSPACES):
                button = win.navigation.button(index)
                button.click()
                self.assertIsInstance(win.tabs.currentWidget(), page)
                self.assertEqual(win.workspace_title.text(), title)
                self.assertEqual(win.navigation.checkedId(), index)
            win.tabs.setCurrentIndex(0)
            self.assertEqual(win.navigation.checkedId(), 0)
        finally:
            win.close()

    def test_tabs_construct(self):
        from app.ui.image_tab import ImageTab
        from app.ui.text_tab import TextTab
        from app.ui.cross_tab import CrossTab
        for tab in (ImageTab(), TextTab(), CrossTab()):
            tab.close()

    def test_text_tab_merges_imports_and_clears_removed_records(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory

        from app.ui.text_tab import TextTab

        tab = TextTab()
        try:
            with TemporaryDirectory() as directory:
                first = Path(directory) / "first.csv"
                second = Path(directory) / "second.csv"
                first.write_text("姓名,工号\n张三,E001\n", encoding="utf-8-sig")
                second.write_text("姓名,部门\n李四,财务\n", encoding="utf-8-sig")
                tab.source_list.addItems([str(first), str(second)])
                tab._load_sources()
                self.assertTrue(wait_for_worker(tab), "读取来源未在超时内完成")
                self.assertEqual(tab.headers, ["姓名", "工号", "部门"])
                self.assertEqual([row["姓名"] for row in tab.records], ["张三", "李四"])
                self.assertEqual(tab.preview_table.rowCount(), 2)
                tab._apply_template_data({})
                self.assertEqual(tab._build_request().records, [])
                self.assertEqual(tab.preview_table.rowCount(), 0)
        finally:
            tab.close()

    def test_side_panel_behaviour(self):
        from app.ui.side_panel import SidePanel

        panel = SidePanel()
        panel.set_fields_from_headers(["姓名", "电话"])
        self.assertEqual([label for label, _ in panel.fields()], ["姓名", "电话"])

        panel._rows[0].value_edit.setText("张三")
        panel._rows[1].value_edit.setText("13800000000")
        panel.copy_row()
        self.assertEqual(QApplication.clipboard().text(), "张三\t13800000000")

        panel.headers_provider = lambda: ["姓名", "部门"]
        panel._read_headers()
        self.assertEqual([label for label, _ in panel.fields()], ["姓名", "部门"])
        self.assertEqual(panel.fields()[0][1], "张三")

        panel.show_panel(animated=False)
        self.assertTrue(panel.isVisible())
        panel.set_collapsed(True, animated=False)
        self.assertTrue(panel.is_collapsed())
        panel.set_collapsed(False, animated=False)
        self.assertFalse(panel.is_collapsed())
        panel.hide_panel()
        self.assertFalse(panel.isVisible())

    def test_side_panel_clipboard_detection(self):
        from app.ui.side_panel import SidePanel

        panel = SidePanel()
        panel.headers_provider = lambda: ["姓名", "联系电话", "电子邮箱", "部门"]
        QApplication.clipboard().setText(
            "姓名：李四\n手机：13900001111\n邮箱：lisi@example.com")
        panel.detect_clipboard()
        self.assertEqual([label for label, _ in panel.fields()],
                         ["姓名", "联系电话", "电子邮箱", "部门"])
        self.assertEqual(panel.fields()[0][1], "李四")
        self.assertEqual(panel.fields()[1][1], "13900001111")
        self.assertEqual(panel.fields()[2][1], "lisi@example.com")
        panel.hide_panel()

    def test_side_panel_copies_empty_columns(self):
        from app.ui.side_panel import SidePanel

        panel = SidePanel()
        panel.set_fields_from_headers(["姓名", "电话", "邮箱", "部门"])
        panel._rows[0].value_edit.setText("张三")
        panel._rows[2].value_edit.setText("a@b.com")
        panel._rows[3].value_edit.setText("市场部")
        panel.copy_row()
        self.assertEqual(QApplication.clipboard().text(),
                         "张三\t\ta@b.com\t市场部")
        panel.hide_panel()

    def test_side_panel_positional_row(self):
        from app.ui.side_panel import SidePanel

        panel = SidePanel()
        panel.headers_provider = lambda: ["姓名", "联系电话", "部门"]
        QApplication.clipboard().setText("张三\t13800138000\t市场部")
        panel.detect_clipboard()
        self.assertEqual(panel.fields(), [
            ("姓名", "张三"),
            ("联系电话", "13800138000"),
            ("部门", "市场部"),
        ])
        panel.hide_panel()

    def test_side_panel_keeps_manual_values_without_headers(self):
        from app.ui.side_panel import SidePanel

        panel = SidePanel()
        panel.headers_provider = lambda: []
        panel._clear_fields()
        panel.add_field("姓名", "手动填写")
        QApplication.clipboard().setText("姓名：李四\n手机：13900001111")
        panel.detect_clipboard()
        values = dict(panel.fields())
        self.assertEqual(values["姓名"], "手动填写")
        self.assertEqual(values["手机"], "13900001111")
        panel.hide_panel()

    def test_side_panel_fills_target_table(self):
        import tempfile

        from openpyxl import Workbook, load_workbook

        import app.ui.side_panel as side_panel_module
        from app.ui.main_window import MainWindow

        tmp = tempfile.mkdtemp(prefix="panel_")
        path = os.path.join(tmp, "target.xlsx")
        workbook = Workbook()
        workbook.active.title = "数据"
        workbook.active.append(["姓名", "联系电话", "电子邮箱", "部门"])
        workbook.save(path)

        win = MainWindow()
        win.tabs.setCurrentIndex(1)  # TextTab owns target_edit / output_edit
        tab = win.tabs.widget(1)
        tab.target_edit.setText(path)
        tab.sheet_combo.addItem("数据")
        tab.header_spin.setValue(1)
        tab.output_edit.setText(path)

        panel = win._ensure_side_panel()
        QApplication.clipboard().setText(
            "姓名：李四\n手机：13900001111\n邮箱：lisi@example.com\n部门：市场部")
        panel.detect_clipboard()

        original = side_panel_module.confirm
        side_panel_module.confirm = lambda *args, **kwargs: True
        try:
            panel.fill_target()
        finally:
            side_panel_module.confirm = original

        sheet = load_workbook(path)["数据"]
        self.assertEqual(
            [sheet.cell(row=2, column=col).value for col in range(1, 5)],
            ["李四", "13900001111", "lisi@example.com", "市场部"])
        panel.hide_panel()
        win.close()

    def test_selection_overlay_collects_blocks(self):
        from PySide6.QtCore import QEvent, QPointF, Qt
        from PySide6.QtGui import QKeyEvent, QMouseEvent

        from app.core.screen_copy import CopyBlock
        from app.ui.screen_select import SelectionOverlay

        overlay = SelectionOverlay()
        overlay.reader = lambda left, top, right, bottom: CopyBlock(
            (("张三", "13900001111"),), "src.xlsx", "数据", "A1:B1")

        def mouse(kind, x, y, button, buttons):
            event = QMouseEvent(kind, QPointF(x, y), QPointF(x, y),
                                button, buttons, Qt.NoModifier)
            QApplication.sendEvent(overlay, event)

        mouse(QEvent.MouseButtonPress, 30, 30, Qt.RightButton, Qt.RightButton)
        overlay._start_drag()
        mouse(QEvent.MouseMove, 160, 120, Qt.NoButton, Qt.RightButton)
        mouse(QEvent.MouseButtonRelease, 160, 120, Qt.RightButton, Qt.NoButton)
        self.assertEqual(len(overlay._regions), 1)

        received = []
        overlay.finished.connect(
            lambda blocks, errors: received.append((blocks, errors)))
        QApplication.sendEvent(overlay, QKeyEvent(
            QEvent.KeyPress, Qt.Key_Return, Qt.NoModifier))
        self.assertEqual(len(received), 1)
        self.assertEqual(received[0][0][0].rows, (("张三", "13900001111"),))
        self.assertEqual(received[0][1], [])

    def test_selection_overlay_escape_cancels(self):
        from PySide6.QtCore import QEvent, Qt
        from PySide6.QtGui import QKeyEvent

        from app.ui.screen_select import SelectionOverlay

        overlay = SelectionOverlay()
        cancelled = []
        overlay.cancelled.connect(lambda: cancelled.append(True))
        QApplication.sendEvent(overlay, QKeyEvent(
            QEvent.KeyPress, Qt.Key_Escape, Qt.NoModifier))
        self.assertEqual(cancelled, [True])

    def test_side_panel_pastes_copied_blocks(self):
        import tempfile

        from openpyxl import Workbook, load_workbook

        import app.ui.side_panel as side_panel_module
        from app.core.screen_copy import CopyBlock
        from app.ui.side_panel import SidePanel

        tmp = tempfile.mkdtemp(prefix="blocks_")
        path = os.path.join(tmp, "target.xlsx")
        workbook = Workbook()
        workbook.active.title = "数据"
        workbook.active.append(["姓名", "联系电话", "部门"])
        workbook.active.append(["旧人", "13800000000", "旧部门"])
        workbook.save(path)

        panel = SidePanel()
        panel.target_provider = lambda: {
            "path": path, "sheet": "数据", "header_row": 1, "output_path": ""}
        panel._copy_blocks = [
            CopyBlock((("张三", "13900001111", "市场部"),)),
            CopyBlock((("李四", "13700002222", "技术部"),)),
        ]
        panel._update_copy_buttons()
        self.assertTrue(panel.paste_blocks_btn.isEnabled())

        original = side_panel_module.confirm
        side_panel_module.confirm = lambda *args, **kwargs: True
        try:
            panel.paste_blocks()
        finally:
            side_panel_module.confirm = original

        sheet = load_workbook(path)["数据"]
        self.assertEqual(
            [sheet.cell(row=3, column=col).value for col in range(1, 4)],
            ["张三", "13900001111", "市场部"])
        self.assertEqual(sheet["A4"].value, "李四")
        self.assertIn("已粘贴 2 块", panel.status_label.text())
        # The buffer survives so the same blocks can go to another file.
        self.assertEqual(len(panel._copy_blocks), 2)
        panel.hide_panel()

    def test_collapsed_rail_has_screen_copy_shortcut(self):
        from PySide6.QtCore import Qt
        from PySide6.QtTest import QTest

        from app.ui.side_panel import SidePanel

        panel = SidePanel()
        panel.show_panel(animated=False)
        panel.set_collapsed(True, animated=False)
        calls = []
        panel.start_screen_copy = lambda: calls.append(True)

        self.assertTrue(panel._rail.isVisible())
        rect = panel._rail.copy_hit_rect()
        QTest.mouseClick(panel._rail, Qt.LeftButton, pos=rect.center())

        self.assertEqual(calls, [True])
        self.assertFalse(panel.is_collapsed())
        panel.hide_panel()

    def test_main_window_toggles_side_panel(self):
        from app.ui.main_window import MainWindow

        win = MainWindow()
        win._toggle_side_panel()
        self.assertIsNotNone(win.side_panel)
        self.assertTrue(win.side_panel.isVisible())
        self.assertTrue(win._side_action.isChecked())
        win._toggle_side_panel()
        self.assertFalse(win.side_panel.isVisible())
        self.assertFalse(win._side_action.isChecked())
        win.close()


class WorkerLifecycleTests(unittest.TestCase):
    """A running QThread must be cancelled and awaited, never destroyed."""

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication(sys.argv)

    def test_cancel_reaches_the_job_and_stop_waits_for_exit(self):
        import threading

        from app.ui.common import Worker, stop_workers

        started = threading.Event()

        def job(should_stop=lambda: False):
            started.set()
            while not should_stop():
                time.sleep(0.01)
            return "done"

        worker = Worker(job)

        class Owner:
            pass

        owner = Owner()
        owner._workers = [worker]
        worker.start()
        self.assertTrue(started.wait(2))
        self.assertTrue(stop_workers(owner, timeout_ms=3000))
        self.assertFalse(worker.isRunning())
        self.assertTrue(worker.cancel_requested)

    def test_stop_workers_reports_a_thread_that_did_not_stop(self):
        import threading

        from app.ui.common import Worker, stop_workers

        started = threading.Event()

        def job():
            started.set()
            time.sleep(0.6)

        worker = Worker(job)

        class Owner:
            pass

        owner = Owner()
        owner._workers = [worker]
        worker.start()
        try:
            self.assertTrue(started.wait(2))
            self.assertFalse(stop_workers(owner, timeout_ms=50))
        finally:
            worker.wait(3000)

    def test_main_window_refuses_to_close_while_a_tab_keeps_a_worker(self):
        from PySide6.QtGui import QCloseEvent

        from app.ui.main_window import MainWindow

        win = MainWindow()
        tab = win.tabs.widget(0)
        original = tab.on_before_close
        tab.on_before_close = lambda: False
        try:
            event = QCloseEvent()
            win.closeEvent(event)
            self.assertFalse(event.isAccepted())
        finally:
            tab.on_before_close = original
            win.close()


class UiInteractionRegressionTests(unittest.TestCase):
    """Regressions for interaction bugs found while auditing the UI layer."""

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication(sys.argv)

    # -- text tab ----------------------------------------------------------
    def test_text_tab_queues_a_second_source_load(self):
        """Adding files while a load runs must still be applied afterwards."""
        from pathlib import Path
        from tempfile import TemporaryDirectory

        import app.ui.text_tab as text_tab_module
        from app.ui.text_tab import TextTab

        real_merge = text_tab_module.merge_sources

        def slow_merge(*args, **kwargs):
            time.sleep(0.3)
            return real_merge(*args, **kwargs)

        text_tab_module.merge_sources = slow_merge
        tab = TextTab()
        try:
            with TemporaryDirectory() as directory:
                first = Path(directory) / "first.csv"
                second = Path(directory) / "second.csv"
                first.write_text("姓名,工号\n张三,E001\n", encoding="utf-8-sig")
                second.write_text("姓名,部门\n李四,财务\n", encoding="utf-8-sig")

                tab.source_list.addItem(str(first))
                tab._load_sources()
                # The first worker is still sleeping, so this call is queued.
                tab.source_list.addItem(str(second))
                tab._load_sources()
                self.assertTrue(tab._pending_reload)

                self.assertTrue(wait_until(
                    lambda: tab.worker is None and not tab._pending_reload
                    and len(tab.records) == 2))
                self.assertEqual(tab.headers, ["姓名", "工号", "部门"])
                self.assertEqual([row["姓名"] for row in tab.records],
                                 ["张三", "李四"])
                self.assertEqual(tab.preview_table.rowCount(), 2)
        finally:
            text_tab_module.merge_sources = real_merge
            tab.close()

    def test_text_tab_refreshes_target_headers_when_row_or_sheet_changes(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory

        from openpyxl import Workbook

        from app.ui.text_tab import TextTab

        with TemporaryDirectory() as directory:
            path = Path(directory) / "target.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "S1"
            sheet.append(["标题行"])
            sheet.append(["姓名", "工号"])
            second = workbook.create_sheet("S2")
            second.append(["部门", "电话"])
            workbook.save(path)

            tab = TextTab()
            try:
                tab.target_edit.setText(str(path))
                tab._load_target(str(path))
                self.assertEqual(tab.target_header_edit.toPlainText(), "标题行")

                tab.header_spin.setValue(2)
                self.assertTrue(wait_until(
                    lambda: "姓名" in tab.target_header_edit.toPlainText()))
                self.assertEqual(tab.target_header_edit.toPlainText(), "姓名、工号")

                tab.header_spin.setValue(1)
                self.assertTrue(wait_until(
                    lambda: tab.target_header_edit.toPlainText() == "标题行"))
                tab.sheet_combo.setCurrentIndex(1)
                self.assertTrue(wait_until(
                    lambda: "部门" in tab.target_header_edit.toPlainText()))
                self.assertEqual(tab.target_header_edit.toPlainText(), "部门、电话")
            finally:
                tab.close()

    def test_append_and_clear_options_are_mutually_exclusive(self):
        from app.ui.image_tab import ImageTab
        from app.ui.text_tab import TextTab

        for factory in (TextTab, ImageTab):
            tab = factory()
            try:
                self.assertTrue(tab.append_box.isChecked())
                tab.clear_box.setChecked(True)
                self.assertFalse(tab.append_box.isChecked())
                tab.append_box.setChecked(True)
                self.assertFalse(tab.clear_box.isChecked())
            finally:
                tab.close()

    # -- image tab ---------------------------------------------------------
    def test_image_tab_clearing_images_drops_the_preview(self):
        from app.ui.image_tab import ImageTab

        tab = ImageTab()
        try:
            tab.image_list.addItem("invoice.png")
            tab._render_preview({"matrix": [["张三", "E001"]]})
            self.assertEqual(tab.preview_table.rowCount(), 1)

            tab._clear_images()
            self.assertEqual(tab.image_list.count(), 0)
            self.assertEqual(tab.preview_table.rowCount(), 0)
            self.assertEqual(tab.preview_table.columnCount(), 0)
        finally:
            tab.close()

    def test_image_tab_removing_an_image_drops_the_preview(self):
        from app.ui.image_tab import ImageTab

        tab = ImageTab()
        try:
            tab.image_list.addItem("invoice.png")
            tab._render_preview({"matrix": [["张三", "E001"]]})
            tab.image_list.item(0).setSelected(True)
            tab._remove_selected()
            self.assertEqual(tab.image_list.count(), 0)
            self.assertEqual(tab.preview_table.rowCount(), 0)
        finally:
            tab.close()

    def test_image_tab_discards_a_preview_for_a_removed_image(self):
        import app.ui.image_tab as image_tab_module
        from app.ui.image_tab import ImageTab

        real_preview = image_tab_module.preview_image

        def slow_preview(path, *args, **kwargs):
            time.sleep(0.3)
            return {"path": path, "engine": "测试", "words": [], "rows": 1,
                    "cols": 1, "matrix": [["张三"]], "elapsed": 0.1}

        image_tab_module.preview_image = slow_preview
        tab = ImageTab()
        try:
            tab.image_list.addItem("invoice.png")
            tab._preview()
            # The user clears the list while OCR is still running.
            tab._clear_images()
            self.assertTrue(wait_until(lambda: tab.worker is None))
            self.assertEqual(tab.preview_table.rowCount(), 0)
            self.assertEqual(tab.preview_table.columnCount(), 0)
        finally:
            image_tab_module.preview_image = real_preview
            tab.close()

    def test_image_tab_mode_change_drops_the_preview(self):
        from app.ui.image_tab import ImageTab

        tab = ImageTab()
        try:
            tab.image_list.addItem("invoice.png")
            tab._render_preview({"matrix": [["张三", "E001"]]})
            self.assertEqual(tab.preview_table.rowCount(), 1)
            tab.mode_combo.setCurrentIndex(1)
            self.assertEqual(tab.preview_table.rowCount(), 0)
            self.assertTrue(tab.detail_tabs.isTabEnabled(1))
            tab.mode_combo.setCurrentIndex(0)
            self.assertFalse(tab.detail_tabs.isTabEnabled(1))
        finally:
            tab.close()

    def test_image_tab_refresh_keeps_the_selected_engine(self):
        import app.ui.image_tab as image_tab_module
        from app.ui.image_tab import ImageTab

        original = image_tab_module.ocr_module.available_engines
        image_tab_module.ocr_module.available_engines = (
            lambda: ["rapidocr", "tesseract"])
        tab = ImageTab()
        try:
            tab.engine_combo.setCurrentText("tesseract")
            tab.refresh_engines()
            self.assertEqual(tab.engine_combo.currentText(), "tesseract")
            self.assertEqual(tab._engine_preference(), "tesseract")

            tab.engine_combo.setCurrentText("自动")
            self.assertEqual(tab._engine_preference(), "auto")
        finally:
            tab.close()
            image_tab_module.ocr_module.available_engines = original

    # -- cross tab ---------------------------------------------------------
    def test_cross_tab_clearing_sources_drops_the_preview(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory

        from app.ui.cross_tab import CrossTab

        cross = CrossTab()
        try:
            with TemporaryDirectory() as directory:
                source = Path(directory) / "source.csv"
                source.write_text("姓名,工号\n张三,E001\n", encoding="utf-8-sig")
                cross.source_list.addItem(str(source))
                cross._load_sources()
                self.assertTrue(wait_until(lambda: bool(cross.records)))
                self.assertEqual(cross.preview_table.rowCount(), 1)

                cross._clear_sources()
                self.assertEqual(cross.source_list.count(), 0)
                self.assertEqual(cross.headers, [])
                self.assertEqual(cross.records, [])
                self.assertEqual(cross.preview_table.rowCount(), 0)
                self.assertEqual(cross.preview_table.columnCount(), 0)
        finally:
            cross.close()

    def test_cross_tab_source_setting_change_invalidates_preview(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory

        from app.ui.cross_tab import CrossTab

        cross = CrossTab()
        try:
            with TemporaryDirectory() as directory:
                source = Path(directory) / "source.csv"
                source.write_text("姓名,工号\n张三,E001\n", encoding="utf-8-sig")
                cross.source_list.addItem(str(source))
                cross._load_sources()
                self.assertTrue(wait_until(lambda: bool(cross.records)))

                cross.src_header_spin.setValue(2)
                self.assertEqual(cross.records, [])
                self.assertEqual(cross.preview_table.rowCount(), 0)
                self.assertIn("载入并预览", cross.status_label.text())
        finally:
            cross.close()

    def test_cross_tab_queues_a_second_source_load(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory

        import app.ui.cross_tab as cross_tab_module
        from app.ui.cross_tab import CrossTab

        real_merge = cross_tab_module.merge_sources

        def slow_merge(*args, **kwargs):
            time.sleep(0.3)
            return real_merge(*args, **kwargs)

        cross_tab_module.merge_sources = slow_merge
        cross = CrossTab()
        try:
            with TemporaryDirectory() as directory:
                first = Path(directory) / "first.csv"
                second = Path(directory) / "second.csv"
                first.write_text("姓名,工号\n张三,E001\n", encoding="utf-8-sig")
                second.write_text("姓名,部门\n李四,财务\n", encoding="utf-8-sig")

                cross.source_list.addItem(str(first))
                cross._load_sources()
                cross.source_list.addItem(str(second))
                cross._load_sources()
                self.assertTrue(cross._pending_reload)

                self.assertTrue(wait_until(
                    lambda: cross.worker is None and not cross._pending_reload
                    and len(cross.records) == 2))
                self.assertEqual(cross.headers, ["姓名", "工号", "部门"])
                self.assertEqual(cross.preview_table.rowCount(), 2)
        finally:
            cross_tab_module.merge_sources = real_merge
            cross.close()

    def test_cross_tab_inspects_targets_in_the_background(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory

        from openpyxl import Workbook

        from app.ui.cross_tab import CrossTab

        cross = CrossTab()
        try:
            with TemporaryDirectory() as directory:
                path = Path(directory) / "target.xlsx"
                workbook = Workbook()
                workbook.active.title = "数据"
                workbook.save(path)

                cross.target_list.addItem(str(path))
                cross._inspect_targets()
                self.assertTrue(wait_until(
                    lambda: cross.worker is None
                    and "工作表" in cross.info_edit.toPlainText()))
                self.assertIn("数据", cross.info_edit.toPlainText())
        finally:
            cross.close()

    # -- mapping widgets / main window ------------------------------------
    def test_target_table_describes_new_rows_and_kind_changes(self):
        from PySide6.QtWidgets import QTableWidgetItem

        from app.ui.mapping_widgets import TargetTable

        table = TargetTable()
        try:
            table.add_row()
            describe = table.item(0, table.DESCRIBE_COLUMN)
            self.assertIsNotNone(describe)
            self.assertIn("位置参数", describe.text())

            table.setItem(0, table.SPEC_COLUMN, QTableWidgetItem("Sheet1!B2"))
            self.assertEqual(
                table.item(0, table.DESCRIBE_COLUMN).text(), "Sheet1!B2")

            combo = table.cellWidget(0, 1)
            combo.setCurrentText("docx_table_cell")
            self.assertIn("无效", table.item(0, table.DESCRIBE_COLUMN).text())
        finally:
            table.close()

    def test_open_target_menu_adds_cross_file_targets(self):
        from app.ui.main_window import MainWindow

        win = MainWindow()
        try:
            win.tabs.setCurrentIndex(2)
            cross = win.tabs.widget(2)
            calls = []
            original = cross._add_targets
            cross._add_targets = lambda: calls.append(True)
            try:
                win._open_target()
            finally:
                cross._add_targets = original
            self.assertEqual(calls, [True])
        finally:
            win.close()


    # -- preview dialog (nested event loop) --------------------------------
    def test_text_tab_preview_accept_starts_run_after_modal_dialog(self):
        """The worker's finished signal arrives inside the modal dialog loop."""
        from pathlib import Path
        from tempfile import TemporaryDirectory

        from openpyxl import load_workbook, Workbook

        import app.ui.text_tab as text_tab_module
        from app.ui.text_tab import TextTab

        def modal_accept(parent, result):
            # QDialog.exec() runs a nested event loop: queued signals such as
            # QThread.finished are delivered before it returns.
            deadline = time.monotonic() + 0.4
            while time.monotonic() < deadline:
                QApplication.processEvents()
                time.sleep(0.005)
            return True

        with TemporaryDirectory() as directory:
            path = Path(directory) / "target.xlsx"
            workbook = Workbook()
            workbook.active.title = "S"
            workbook.active.append(["姓名", "工号"])
            workbook.save(path)

            tab = TextTab()
            original = text_tab_module.show_preview
            text_tab_module.show_preview = modal_accept
            try:
                tab.target_edit.setText(str(path))
                tab.output_edit.setText(str(path))
                tab.sheet_combo.addItems(["S"])
                tab.headers = ["姓名", "工号"]
                tab.records = [{"姓名": "张三", "工号": "E001"}]

                tab._preview_run()
                self.assertTrue(wait_until(
                    lambda: load_workbook(path)["S"].max_row >= 2, timeout=5))
                sheet = load_workbook(path)["S"]
                self.assertEqual(sheet["A2"].value, "张三")
                self.assertEqual(sheet["B2"].value, "E001")
                self.assertFalse(tab._pending_run)
            finally:
                text_tab_module.show_preview = original
                tab.close()

    def test_cross_tab_preview_accept_starts_run_after_modal_dialog(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory

        import app.ui.cross_tab as cross_tab_module
        from app.core.models import FillReport, MappingEntry, TargetRef
        from app.core.preview import PreviewResult
        from app.core.validation import ValidationResult
        from app.ui.cross_tab import CrossTab

        def modal_accept(parent, result):
            deadline = time.monotonic() + 0.4
            while time.monotonic() < deadline:
                QApplication.processEvents()
                time.sleep(0.005)
            return True

        with TemporaryDirectory() as directory:
            source = Path(directory) / "source.csv"
            source.write_text("姓名,工号\n张三,E001\n", encoding="utf-8-sig")
            target = Path(directory) / "target.xlsx"
            target.write_bytes(b"placeholder")

            cross = CrossTab()
            original_preview = cross_tab_module.show_preview
            original_fill = cross_tab_module.fill_cross_files
            original_build = cross_tab_module.build_cross_preview
            calls = []
            cross_tab_module.show_preview = modal_accept
            cross_tab_module.fill_cross_files = (
                lambda request, should_stop=None:
                calls.append(request) or FillReport(title="跨文件填表"))
            cross_tab_module.build_cross_preview = (
                lambda request, should_stop=None: PreviewResult(
                    title="预览", summary="s", total_rows=1,
                    issues=ValidationResult()))
            try:
                cross.source_list.addItem(str(source))
                cross.target_list.addItem(str(target))
                cross.mapping_table.load([MappingEntry(
                    source="姓名",
                    target=TargetRef(kind="xlsx_cell", sheet="S", cell="A2"))])

                cross._preview_run()
                self.assertTrue(wait_until(lambda: bool(calls), timeout=5))
                self.assertEqual(len(calls), 1)
                self.assertFalse(cross._pending_run)
            finally:
                cross_tab_module.show_preview = original_preview
                cross_tab_module.fill_cross_files = original_fill
                cross_tab_module.build_cross_preview = original_build
                cross.close()

    def test_image_tab_preview_accept_starts_run_after_modal_dialog(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory

        import app.core.filler as filler_module
        import app.ui.image_tab as image_tab_module
        from app.core.models import FillReport
        from app.core.preview import PreviewResult
        from app.core.validation import ValidationResult
        from app.ui.image_tab import ImageTab

        def modal_accept(parent, result):
            deadline = time.monotonic() + 0.4
            while time.monotonic() < deadline:
                QApplication.processEvents()
                time.sleep(0.005)
            return True

        original_preview = image_tab_module.build_image_preview
        original_engine = image_tab_module.ocr_module.get_ocr_engine
        original_fill = filler_module.fill_from_images
        original_show = image_tab_module.show_preview
        calls = []
        image_tab_module.build_image_preview = lambda request, ocr_engine=None, should_stop=None: PreviewResult(
            title="预览", summary="s", total_rows=1, issues=ValidationResult())
        image_tab_module.ocr_module.get_ocr_engine = lambda prefer="auto": object()
        filler_module.fill_from_images = (
            lambda request, ocr_engine=None, should_stop=None:
            calls.append(request) or FillReport(title="图片识别批量填表"))
        image_tab_module.show_preview = modal_accept

        tab = ImageTab()
        try:
            with TemporaryDirectory() as directory:
                image = Path(directory) / "invoice.png"
                image.write_bytes(b"not-read-because-stubbed")
                target = Path(directory) / "target.xlsx"
                target.write_bytes(b"not-read-because-stubbed")
                tab.image_list.addItem(str(image))
                tab.target_edit.setText(str(target))

                tab._preview_run()
                self.assertTrue(wait_until(lambda: bool(calls), timeout=5))
                self.assertEqual(len(calls), 1)
                self.assertFalse(tab._pending_run)
        finally:
            image_tab_module.build_image_preview = original_preview
            image_tab_module.ocr_module.get_ocr_engine = original_engine
            filler_module.fill_from_images = original_fill
            image_tab_module.show_preview = original_show
            tab.close()

    # -- templates / pickers ------------------------------------------------
    def test_text_tab_template_without_target_clears_previous_target(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory

        from openpyxl import Workbook

        from app.ui.text_tab import TextTab

        with TemporaryDirectory() as directory:
            path = Path(directory) / "target.xlsx"
            workbook = Workbook()
            workbook.active.title = "S"
            workbook.active.append(["姓名", "工号"])
            workbook.save(path)

            tab = TextTab()
            try:
                tab.target_edit.setText(str(path))
                tab._load_target(str(path))
                self.assertEqual(tab.target_header_edit.toPlainText(), "姓名、工号")

                tab._apply_template_data({})
                self.assertEqual(tab.target_edit.text(), "")
                self.assertEqual(tab.sheet_combo.count(), 0)
                self.assertEqual(tab.target_header_edit.toPlainText(), "")
                self.assertFalse(tab._header_timer.isActive())
                self.assertEqual(tab._build_request().target_path, "")
            finally:
                tab.close()

    def test_image_tab_template_without_target_clears_previous_target(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory

        from openpyxl import Workbook

        from app.ui.image_tab import ImageTab

        with TemporaryDirectory() as directory:
            path = Path(directory) / "target.xlsx"
            workbook = Workbook()
            workbook.active.title = "S"
            workbook.save(path)

            tab = ImageTab()
            try:
                tab.target_edit.setText(str(path))
                tab._load_sheets(str(path))
                self.assertEqual(tab.sheet_combo.count(), 1)

                tab._apply_template_data({"mode": 99})
                self.assertEqual(tab.target_edit.text(), "")
                self.assertEqual(tab.sheet_combo.count(), 0)
                self.assertEqual(tab.mode_combo.currentIndex(), 1)
            finally:
                tab.close()

    def test_text_tab_cancelled_picker_keeps_loaded_sources(self):
        import app.ui.text_tab as text_tab_module
        from app.ui.text_tab import TextTab

        tab = TextTab()
        original = text_tab_module.pick_files
        text_tab_module.pick_files = lambda *args, **kwargs: []
        calls = []
        tab._load_sources = lambda: calls.append(True)
        try:
            tab.source_list.addItem("source.csv")
            tab._add_sources()
            tab._remove_source()          # nothing selected
            self.assertEqual(calls, [])

            tab._clear_sources()          # has an item: must reload/clear
            self.assertEqual(calls, [True])
            self.assertEqual(tab.source_list.count(), 0)
            tab._clear_sources()          # already empty: nothing to do
            self.assertEqual(calls, [True])
        finally:
            text_tab_module.pick_files = original
            tab.close()

    # -- side panel / main window -----------------------------------------
    def test_side_panel_toggle_expands_a_collapsed_panel(self):
        from app.ui.main_window import MainWindow

        win = MainWindow()
        try:
            win._toggle_side_panel()
            panel = win.side_panel
            self.assertTrue(panel.isVisible())
            panel.set_collapsed(True, animated=False)
            self.assertTrue(panel.is_collapsed())

            win._toggle_side_panel()
            self.assertTrue(panel.isVisible())
            self.assertFalse(panel.is_collapsed())
            self.assertTrue(win._side_action.isChecked())

            win._toggle_side_panel()
            self.assertFalse(panel.isVisible())
            self.assertFalse(win._side_action.isChecked())
        finally:
            win.close()

    def test_side_panel_shortcut_works_across_windows(self):
        from PySide6.QtCore import Qt

        from app.ui.main_window import MainWindow

        win = MainWindow()
        try:
            self.assertEqual(win._side_action.shortcutContext(),
                             Qt.ApplicationShortcut)
        finally:
            win.close()

    def test_side_panel_dedupes_duplicate_target_headers(self):
        from app.ui.side_panel import SidePanel

        panel = SidePanel()
        try:
            panel.set_fields_from_headers(["姓名", "姓名", "部门"])
            self.assertEqual([label for label, _ in panel.fields()],
                             ["姓名", "部门"])
        finally:
            panel.hide_panel()

    # -- worker errors / overlay ------------------------------------------
    def test_worker_reports_user_errors_without_traceback(self):
        from app.core.errors import DataError
        from app.ui.common import Worker

        def failing():
            raise DataError("没有可填写的数据。")

        worker = Worker(failing)
        messages = []
        worker.failed.connect(messages.append)
        worker.start()
        try:
            self.assertTrue(wait_until(lambda: bool(messages), timeout=3))
            self.assertEqual(messages, ["没有可填写的数据。"])
        finally:
            worker.wait(3000)

    def test_overlay_finish_clears_pending_hold_state(self):
        from PySide6.QtCore import QEvent, QPointF, Qt
        from PySide6.QtGui import QKeyEvent, QMouseEvent

        from app.ui.screen_select import SelectionOverlay

        overlay = SelectionOverlay()
        press = QMouseEvent(QEvent.MouseButtonPress, QPointF(20, 20),
                            QPointF(20, 20), Qt.RightButton, Qt.RightButton,
                            Qt.NoModifier)
        QApplication.sendEvent(overlay, press)
        self.assertTrue(overlay._hold_timer.isActive())

        QApplication.sendEvent(overlay, QKeyEvent(
            QEvent.KeyPress, Qt.Key_Return, Qt.NoModifier))
        self.assertFalse(overlay._hold_timer.isActive())
        self.assertIsNone(overlay._press_widget)
        self.assertFalse(overlay._dragging)
        self.assertIsNone(overlay._current)
        overlay.close()


if __name__ == "__main__":
    unittest.main()
