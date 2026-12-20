"""Tab: fill a spreadsheet from structured text / CSV / JSON."""

from __future__ import annotations

from PySide6.QtCore import Qt, QTimer
from PySide6.QtWidgets import (QCheckBox, QComboBox, QFrame, QGroupBox,
                               QHBoxLayout, QHeaderView, QLabel, QLineEdit,
                               QListWidget, QListWidgetItem, QPushButton,
                               QScrollArea, QSpinBox, QSplitter, QTabWidget,
                               QTableWidget, QTableWidgetItem, QTextEdit,
                               QVBoxLayout, QWidget)

from ..core import templates
from ..core.errors import AppError
from ..core.filler import TextFillRequest, fill_from_text, merge_sources
from ..core.mapping import auto_map_headers
from ..core.models import FieldMapping
from ..core.preview import build_text_preview
from ..core.utils import clean_text
from .common import (format_report, pick_files, running_workers, save_file,
                     show_error, start_worker, stop_workers, Worker)
from .mapping_widgets import PlanTable
from .preview_dialog import show_preview
from .template_bar import TemplateBar
from .theme import (Card, CollapsibleCard, FileList, ghost_button, hint_label,
                    primary_button, run_bar)

SOURCE_EXTS = ["数据 / PDF 文件 (*.csv *.txt *.tsv *.json *.xlsx *.xlsm *.pdf)",
               "所有文件 (*.*)"]
TABLE_EXTS = ["Excel 表格 (*.xlsx *.xlsm *.xltx *.xltm)", "所有文件 (*.*)"]


class TextTab(QWidget):
    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.records: list[dict] = []
        self.headers: list[str] = []
        self.worker: Worker | None = None
        self._workers: list[Worker] = []
        self._load_seq = 0
        self._preview_rows: list[list[object]] = []
        self._warnings: list[str] = []
        self._pending_run = False
        self._pending_reload = False
        self._pending_request: TextFillRequest | None = None
        self._target_loading = False
        self._build()

    def _build(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(12)
        # Keep the editor usable at the minimum window size: the form scrolls
        # instead of squeezing controls on top of each other.  The run bar and
        # report remain fixed at the bottom.
        self._form = QWidget()
        self._form.setObjectName("TabForm")
        form_root = QVBoxLayout(self._form)
        form_root.setContentsMargins(0, 0, 0, 0)
        form_root.setSpacing(12)

        self.template_bar = TemplateBar("text")
        self.template_bar.save_requested.connect(self._save_template)
        self.template_bar.load_requested.connect(self._load_template)
        form_root.addWidget(self.template_bar)

        # ---- target ----
        target = Card("目标表格", "选择要写入的 Excel 文件")
        tgrid = target.body
        row1 = QHBoxLayout()
        self.target_edit = QLineEdit()
        self.target_edit.setReadOnly(True)
        self.target_edit.setPlaceholderText("尚未选择目标表格")
        row1.addWidget(self.target_edit, 1)
        row1.addWidget(QPushButton("选择表格…", self, clicked=lambda: self._pick_target()))
        tgrid.addLayout(row1)
        row2 = QHBoxLayout()
        row2.addWidget(QLabel("工作表"))
        self.sheet_combo = QComboBox()
        row2.addWidget(self.sheet_combo, 1)
        row2.addWidget(QLabel("表头行"))
        self.header_spin = QSpinBox()
        self.header_spin.setRange(1, 200)
        self.header_spin.setValue(1)
        row2.addWidget(self.header_spin)
        tgrid.addLayout(row2)
        row3 = QHBoxLayout()
        row3.addWidget(QLabel("输出文件"))
        self.output_edit = QLineEdit()
        self.output_edit.setPlaceholderText("默认覆盖目标表格（自动备份）")
        row3.addWidget(self.output_edit, 1)
        row3.addWidget(QPushButton("另存为…", self, clicked=lambda: self._pick_output()))
        tgrid.addLayout(row3)
        row4 = QHBoxLayout()
        self.append_box = QCheckBox("追加到已有内容之后")
        self.append_box.setChecked(True)
        self.clear_box = QCheckBox("写入前清空目标工作表")
        row4.addWidget(self.append_box)
        row4.addWidget(self.clear_box)
        row4.addStretch(1)
        tgrid.addLayout(row4)
        form_root.addWidget(target)

        # Keeping the target headers in sync with the chosen sheet / header row
        # is what makes 「按同名表头自动生成」 and the side panel's 「读取表头」
        # agree with the row the fill will actually use.  Debounced so holding
        # the spin arrow does not re-open the workbook on every step.
        self._header_timer = QTimer(self)
        self._header_timer.setSingleShot(True)
        self._header_timer.setInterval(250)
        self._header_timer.timeout.connect(self._refresh_target_headers)
        self.sheet_combo.currentIndexChanged.connect(self._schedule_header_refresh)
        self.header_spin.valueChanged.connect(self._schedule_header_refresh)
        # 追加 and 清空 contradict each other; the filler silently prefers 清空,
        # so the GUI must not let both be checked at once.
        self.append_box.toggled.connect(self._on_append_toggled)
        self.clear_box.toggled.connect(self._on_clear_toggled)

        splitter = QSplitter(Qt.Horizontal)
        splitter.setChildrenCollapsible(False)

        # ---- left: source (files / preview / pasted text) ----
        left = QWidget()
        lgrid = QVBoxLayout(left)
        lgrid.setContentsMargins(0, 0, 0, 0)
        lgrid.setSpacing(0)

        source_card = Card("来源数据", "CSV / TXT / JSON / XLSX / PDF")
        self.source_tabs = QTabWidget()
        self.source_tabs.setObjectName("DetailTabs")
        self.source_tabs.setDocumentMode(True)

        files_page = QWidget()
        fgrid = QVBoxLayout(files_page)
        fgrid.setContentsMargins(0, 6, 0, 0)
        self.source_list = FileList("添加来源文件，或切换到「粘贴文本」。")
        fgrid.addWidget(self.source_list, 1)
        lbtns = QHBoxLayout()
        lbtns.addWidget(QPushButton("添加文件…", self, clicked=lambda: self._add_sources()))
        lbtns.addWidget(QPushButton("移除", self, clicked=lambda: self._remove_source()))
        lbtns.addWidget(QPushButton("清空", self, clicked=lambda: self._clear_sources()))
        lbtns.addStretch(1)
        fgrid.addLayout(lbtns)
        self.source_tabs.addTab(files_page, "来源文件")

        preview_page = QWidget()
        vgrid = QVBoxLayout(preview_page)
        vgrid.setContentsMargins(0, 6, 0, 0)
        self.preview_table = QTableWidget(0, 0)
        self.preview_table.setAlternatingRowColors(True)
        vgrid.addWidget(self.preview_table, 1)
        self.source_tabs.addTab(preview_page, "数据预览")

        text_page = QWidget()
        xgrid = QVBoxLayout(text_page)
        xgrid.setContentsMargins(0, 6, 0, 0)
        self.text_edit = QTextEdit()
        self.text_edit.setPlaceholderText("姓名：张三\n工号：E001\n\n姓名：李四\n工号：E002")
        xgrid.addWidget(self.text_edit, 1)
        self.source_tabs.addTab(text_page, "粘贴文本")

        source_card.body.addWidget(self.source_tabs, 1)
        lgrid.addWidget(source_card, 1)
        splitter.addWidget(left)

        # ---- right: mapping ----
        right = QWidget()
        rgrid = QVBoxLayout(right)
        rgrid.setContentsMargins(0, 0, 0, 0)
        rgrid.setSpacing(0)

        plan_card = Card("目标列映射", "目标列 ↔ 源字段")
        self.plan_table = PlanTable()
        plan_card.body.addWidget(self.plan_table, 1)
        pbtns = QHBoxLayout()
        pbtns.addWidget(QPushButton("添加映射", self, clicked=lambda: self.plan_table.add_row()))
        pbtns.addWidget(QPushButton("删除映射", self, clicked=lambda: self.plan_table.remove_row(
            self.plan_table.currentRow())))
        pbtns.addStretch(1)
        auto_btn = ghost_button("按同名表头自动生成")
        auto_btn.clicked.connect(self._auto_map)
        pbtns.addWidget(auto_btn)
        plan_card.body.addLayout(pbtns)

        hdr_row = QHBoxLayout()
        hdr_row.addWidget(QLabel("目标表头"))
        self.target_header_edit = QTextEdit()
        self.target_header_edit.setMaximumHeight(56)
        self.target_header_edit.setPlaceholderText("读取目标表格后自动填入，用、分隔")
        hdr_row.addWidget(self.target_header_edit, 1)
        plan_card.body.addLayout(hdr_row)

        rgrid.addWidget(plan_card, 1)
        splitter.addWidget(right)
        splitter.setSizes([560, 460])
        form_root.addWidget(splitter, 1)

        self._scroll = QScrollArea()
        self._scroll.setObjectName("TabScroll")
        self._scroll.setWidgetResizable(True)
        self._scroll.setFrameShape(QFrame.NoFrame)
        self._scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self._scroll.viewport().setAutoFillBackground(False)
        self._scroll.setWidget(self._form)
        root.addWidget(self._scroll, 1)

        self.validate_btn = QPushButton("预览 / 校验")
        self.validate_btn.clicked.connect(self._preview_run)
        self.run_btn = primary_button("开始填表")
        self.run_btn.clicked.connect(self._run)
        self.status_label = QLabel("导入数据或粘贴文本，并选择目标表格。")
        root.addWidget(run_bar(self.status_label, self.validate_btn, self.run_btn))

        self.report_card = CollapsibleCard("执行报告", expanded=False)
        self.report_edit = QTextEdit()
        self.report_edit.setReadOnly(True)
        self.report_edit.setMinimumHeight(90)
        self.report_card.body.addWidget(self.report_edit)
        root.addWidget(self.report_card)

    # -- helpers ------------------------------------------------------------
    def _pick_target(self) -> None:
        files = pick_files(self, "选择目标表格", TABLE_EXTS, multi=False)
        if not files:
            return
        self.target_edit.setText(files[0])
        self.output_edit.setText(files[0])
        self._load_target(files[0])

    def _load_target(self, path: str) -> None:
        from ..core.spreadsheet import open_for_reading
        eng = None
        # Clear first so a failed load cannot leave a sheet name from another
        # workbook selected in the combo.
        self._target_loading = True
        try:
            self.sheet_combo.clear()
            self.target_header_edit.clear()
            eng = open_for_reading(path)
            sheets = eng.sheets()
            self.sheet_combo.addItems(sheets)
            # Read the first selected sheet's header with the same handle.
            # Opening the workbook a second time synchronously made large
            # templates visibly freeze twice while selecting a target.
            if sheets:
                sheet = sheets[0]
                _, max_col = eng.dims(sheet)
                header_row = max(1, self.header_spin.value())
                row = eng.read_block(sheet, header_row, 1,
                                     header_row, max_col)
                headers = [value for value in (
                    clean_text(cell) for cell in (row[0] if row else [])) if value]
                self.target_header_edit.setPlainText("、".join(headers))
        except Exception as exc:
            show_error(self, "无法读取表格", str(exc))
            return
        finally:
            if eng is not None:
                eng.close()
            self._target_loading = False

    def _schedule_header_refresh(self, *_args) -> None:
        if self._target_loading or not self.target_edit.text().strip():
            return
        self._header_timer.start()

    def _refresh_target_headers(self, path: str | None = None) -> None:
        """Re-read the header row shown in 「目标表头」 for the current sheet."""
        from ..core.spreadsheet import open_for_reading

        path = (path if path is not None else self.target_edit.text()).strip()
        sheet = self.sheet_combo.currentText()
        if not path or not sheet:
            return
        eng = None
        try:
            eng = open_for_reading(path)
            _, max_col = eng.dims(sheet)
            header_row = max(1, self.header_spin.value())
            row = eng.read_block(sheet, header_row, 1, header_row, max_col)
            headers = [value for value in (
                clean_text(cell) for cell in (row[0] if row else [])) if value]
            self.target_header_edit.setPlainText("、".join(headers))
        except Exception:  # noqa: BLE001 - headers are only a helper for mapping
            self.target_header_edit.clear()
        finally:
            if eng is not None:
                eng.close()

    def _on_append_toggled(self, checked: bool) -> None:
        if checked:
            self.clear_box.setChecked(False)

    def _on_clear_toggled(self, checked: bool) -> None:
        if checked:
            self.append_box.setChecked(False)

    def _pick_output(self) -> None:
        path = save_file(self, "另存为")
        if path:
            self.output_edit.setText(path)

    def _sources(self) -> list[str]:
        return [self.source_list.item(i).text()
                for i in range(self.source_list.count())]

    def _add_sources(self) -> None:
        files = pick_files(self, "选择来源数据", SOURCE_EXTS, multi=True)
        if not files:
            return
        for path in files:
            self.source_list.addItem(QListWidgetItem(path))
        self._load_sources()

    def _remove_source(self) -> None:
        selected = self.source_list.selectedItems()
        if not selected:
            return
        for item in selected:
            self.source_list.takeItem(self.source_list.row(item))
        self._load_sources()

    def _clear_sources(self) -> None:
        if not self.source_list.count():
            return
        self.source_list.clear()
        self._load_sources()

    def _load_sources(self) -> None:
        # Any source-list change supersedes a run queued by an older preview.
        self._pending_run = False
        self._pending_request = None
        paths = self._sources()
        self._load_seq += 1
        sequence = self._load_seq
        self.headers = []
        self.records = []
        self._preview_rows = []
        self._warnings = []
        if not paths:
            self._render_preview()
            self.status_label.setText("未导入文件，可以粘贴文本填表。")
            return
        # Drop the previous preview right away: a slow load must not keep
        # showing rows from files the user already removed.
        self._render_preview()
        # Reading many / large source files used to block the UI thread for the
        # whole import.  It now runs in the shared Worker and the result is
        # dropped if another import superseded it meanwhile.
        self.status_label.setText(f"正在读取 {len(paths)} 个来源文件…")
        worker = start_worker(
            self,
            lambda progress=None, should_stop=lambda: False: merge_sources(
                paths, "", 1, should_stop=should_stop),
            on_done=lambda table: self._on_sources_loaded(sequence, table, len(paths)),
            on_fail=lambda message: self._on_sources_failed(sequence, message),
            on_cancelled=lambda: None,
            on_finished=self._on_load_finished,
        )
        if worker is None:
            # Another task is running; reload once it finishes so newly added
            # files are never silently left out of the record set.
            self._pending_reload = True
            self.status_label.setText("正在处理上一个任务，完成后自动载入来源…")

    def _on_sources_loaded(self, sequence: int, table, count: int) -> None:
        if sequence != self._load_seq:
            return
        self.headers = table.headers
        self.records = table.as_records()
        self._preview_rows = [list(row) for row in table.rows[:200]]
        self._warnings = list(table.warnings)
        status = (f"已载入 {count} 个文件，共 {len(self.records)} 行 / "
                  f"{len(self.headers)} 列。")
        if self._warnings:
            status += " 注意：" + self._warnings[0]
        self.status_label.setText(status)
        self._render_preview()

    def _on_sources_failed(self, sequence: int, message: str) -> None:
        if sequence != self._load_seq:
            return
        self._render_preview()
        self.status_label.setText("读取来源失败，请检查文件后重新导入。")
        show_error(self, "读取来源失败", message)

    def _render_preview(self) -> None:
        self.preview_table.clear()
        if not self.headers:
            self.preview_table.setRowCount(0)
            self.preview_table.setColumnCount(0)
            return
        rows = self._preview_rows[:200]
        self.preview_table.setRowCount(len(rows))
        self.preview_table.setColumnCount(len(self.headers))
        self.preview_table.horizontalHeader().setVisible(True)
        self.preview_table.setHorizontalHeaderLabels(self.headers)
        self.preview_table.setUpdatesEnabled(False)
        try:
            for r, row in enumerate(rows):
                for c, _head in enumerate(self.headers):
                    value = row[c] if c < len(row) else ""
                    self.preview_table.setItem(
                        r, c, QTableWidgetItem(str(value)))
        finally:
            self.preview_table.setUpdatesEnabled(True)

    def _auto_map(self) -> None:
        target_headers = [h for h in clean_text(self.target_header_edit.toPlainText()).split("、") if h]
        if not target_headers:
            show_error(self, "缺少目标表头", "请先读取目标表格。")
            return
        pairs = auto_map_headers(self.headers, target_headers)
        plan = [FieldMapping(target=target_headers[t], source=self.headers[s])
                for s, t in pairs]
        if not plan:
            plan = [FieldMapping(target=h, source=h) for h in target_headers]
        self.plan_table.load(plan)

    def _build_request(self) -> TextFillRequest:
        text = self.text_edit.toPlainText()
        records = list(self.records)
        uses_pasted_text = self.source_tabs.currentIndex() == 2
        if uses_pasted_text:
            # The editable text tab is the active source.  Passing the old
            # file records too used to let the core silently ignore the text
            # the user had just typed.
            records = []
        elif records:
            text = ""
        else:
            # If the user typed text and switched back to another source tab
            # while no file data is loaded, the pasted text is still the only
            # available source and remains usable.
            pass
        return TextFillRequest(
            text=text,
            records=records,
            target_path=self.target_edit.text().strip(),
            output_path=self.output_edit.text().strip(),
            sheet=self.sheet_combo.currentText(),
            header_row=max(1, self.header_spin.value()),
            append=self.append_box.isChecked(),
            clear_sheet=self.clear_box.isChecked(),
            column_plan=self.plan_table.to_plan(),
        )

    def _set_busy(self, busy: bool) -> None:
        self.run_btn.setEnabled(not busy)
        self.validate_btn.setEnabled(not busy)
        # Freeze every input while preview/execution is in flight.  Otherwise
        # the user can change a mapping/target mid-preview and accepting the
        # dialog would silently execute a configuration that was never shown.
        if hasattr(self, "_form"):
            self._form.setEnabled(not busy)

    def _run(self, request: TextFillRequest | bool | None = None) -> None:
        if running_workers(self):
            self.status_label.setText("上一个任务还在运行，请稍候…")
            return
        if not isinstance(request, TextFillRequest):
            request = self._build_request()
        if not request.target_path:
            show_error(self, "缺少目标", "请选择目标表格。")
            return
        if not request.records and not request.text.strip():
            show_error(self, "缺少数据", "请添加来源文件或粘贴文本。")
            return
        # A manual run satisfies a run queued from the preview dialog.
        self._pending_run = False
        self._pending_request = None
        self._set_busy(True)
        self.status_label.setText("正在填表…")
        worker = start_worker(
            self,
            lambda progress=None, should_stop=lambda: False: fill_from_text(
                request, should_stop=should_stop),
            on_done=self._on_done, on_fail=self._on_fail,
            on_cancelled=self._on_cancelled, on_finished=self._on_worker_finished)
        if worker is None:
            self._set_busy(False)
            self.status_label.setText("上一个任务还在运行，请稍候…")

    def _preview_run(self) -> None:
        if running_workers(self):
            self.status_label.setText("上一个任务还在运行，请稍候…")
            return
        request = self._build_request()
        if not request.target_path:
            show_error(self, "缺少目标", "请选择目标表格。")
            return
        if not request.records and not request.text.strip():
            show_error(self, "缺少数据", "请添加来源文件或粘贴文本。")
            return
        # Building the preview reads the target and every record; it runs in the
        # background so a large source no longer freezes the window.
        self._set_busy(True)
        self.status_label.setText("正在生成预览…")
        worker = start_worker(
            self,
            lambda progress=None, should_stop=lambda: False: build_text_preview(
                request, should_stop=should_stop),
            on_done=lambda result: self._on_preview_result(request, result),
            on_fail=self._on_preview_failed,
            on_cancelled=self._on_cancelled, on_finished=self._on_worker_finished)
        if worker is None:
            self._set_busy(False)
            self.status_label.setText("上一个任务还在运行，请稍候…")

    def _on_preview_result(self, request: TextFillRequest, result) -> None:
        self.status_label.setText(
            f"预览完成：{result.total_rows} 行，"
            f"{len(result.issues.errors)} 个错误 / {len(result.issues.warnings)} 个提示。")
        if show_preview(self, result):
            self._pending_run = True
            self._pending_request = request
            self._drain_pending()

    def _on_preview_failed(self, message: str) -> None:
        self.status_label.setText("预览失败。")
        show_error(self, "预览失败", message)

    def _on_done(self, report) -> None:
        self.status_label.setText(f"完成：写入 {report.written} 处。")
        self.report_edit.setPlainText(format_report(report))
        self.report_card.set_expanded(True)

    def _on_fail(self, message: str) -> None:
        self.status_label.setText("失败。")
        show_error(self, "填表失败", message)

    def _on_cancelled(self) -> None:
        self.status_label.setText("已取消。")

    def _on_worker_finished(self) -> None:
        self._set_busy(False)
        self._drain_pending()

    def _on_load_finished(self) -> None:
        # A source load that was requested while another one was running is
        # queued in ``_pending_reload``; without this hook it was never applied
        # and the table stayed empty.
        self._drain_pending()

    def _drain_pending(self) -> None:
        if not (self._pending_reload or self._pending_run):
            return
        if running_workers(self):
            # A modal preview dialog runs a nested event loop, so the worker's
            # ``finished`` signal can arrive before the user accepts.  Retry
            # until the thread is really reaped instead of dropping the action.
            QTimer.singleShot(20, self._drain_pending)
            return
        if self._pending_reload:
            self._pending_reload = False
            QTimer.singleShot(0, self._load_sources)
            return
        if self._pending_run:
            self._pending_run = False
            request = self._pending_request
            self._pending_request = None
            QTimer.singleShot(0, lambda req=request: self._run(req))

    # -- templates ---------------------------------------------------------
    def _template_data(self) -> dict:
        return {
            "sources": self._sources(),
            "target_path": self.target_edit.text().strip(),
            "output_path": self.output_edit.text().strip(),
            "sheet": self.sheet_combo.currentText(),
            "header_row": self.header_spin.value(),
            "append": self.append_box.isChecked(),
            "clear_sheet": self.clear_box.isChecked(),
            "column_plan": [plan.to_dict() for plan in self.plan_table.to_plan()],
        }

    def _apply_template_data(self, data: dict) -> None:
        self.source_list.clear()
        for path in data.get("sources") or []:
            self.source_list.addItem(QListWidgetItem(path))
        # A template never carries old pasted text; leaving the previous text
        # in the editor would make it become the active dataset for the new
        # target once the empty file list finishes loading.
        self.text_edit.clear()
        self.source_tabs.setCurrentIndex(0)
        target = data.get("target_path") or ""
        if target:
            self.target_edit.setText(target)
            self._load_target(target)
        else:
            # A template saved without a target must not keep the previous
            # workbook selected behind the user's back.
            self._clear_target()
        self.output_edit.setText(data.get("output_path") or "")
        sheet = data.get("sheet") or ""
        if sheet:
            index = self.sheet_combo.findText(sheet)
            if index >= 0:
                self.sheet_combo.setCurrentIndex(index)
        self.header_spin.setValue(int(data.get("header_row", 1) or 1))
        if target:
            # Reflect the template's sheet / header row right away (and cancel
            # the debounced refresh that the setValue / setCurrentIndex queued).
            self._header_timer.stop()
            self._refresh_target_headers()
        self.append_box.setChecked(bool(data.get("append", True)))
        self.clear_box.setChecked(bool(data.get("clear_sheet", False)))
        self.plan_table.load(
            [FieldMapping.from_dict(item) for item in data.get("column_plan", [])])
        self._load_sources()

    def _clear_target(self) -> None:
        self._header_timer.stop()
        self._target_loading = True
        try:
            self.target_edit.clear()
            self.sheet_combo.clear()
            self.target_header_edit.clear()
        finally:
            self._target_loading = False

    def _save_template(self, name: str) -> None:
        try:
            templates.save_template(name, "text", self._template_data())
        except AppError as exc:
            show_error(self, "保存模板失败", str(exc))
            return
        self.template_bar.refresh()
        self.template_bar.select(name)
        self.status_label.setText(f"模板已保存：{name}")

    def _load_template(self, name: str) -> None:
        try:
            template = templates.load_template(name, "text")
        except AppError as exc:
            show_error(self, "读取模板失败", str(exc))
            return
        try:
            self._apply_template_data(template.data)
        except Exception as exc:  # noqa: BLE001 - imported JSON is untrusted
            show_error(self, "应用模板失败", f"模板内容有误：{exc}")
            return
        self.status_label.setText(f"已应用模板：{name}")

    def on_before_close(self) -> bool:
        self._pending_run = False
        self._pending_reload = False
        self._pending_request = None
        self._header_timer.stop()
        return stop_workers(self)
