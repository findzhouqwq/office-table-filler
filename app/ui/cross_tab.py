"""Tab: read several source files and fill several target files."""

from __future__ import annotations

from PySide6.QtCore import Qt, QTimer
from PySide6.QtWidgets import (QCheckBox, QFrame, QGroupBox, QHBoxLayout,
                               QLabel, QLineEdit, QListWidget, QListWidgetItem,
                               QPushButton, QScrollArea, QSpinBox, QSplitter,
                               QTabWidget, QTableWidget, QTableWidgetItem,
                               QTextEdit, QVBoxLayout, QWidget)

from ..core import templates
from ..core.data_io import load_docx, load_pptx
from ..core.errors import AppError
from ..core.filler import CrossFillRequest, fill_cross_files, merge_sources
from ..core.models import MappingEntry
from ..core.preview import build_cross_preview
from ..core.utils import clean_text
from .common import (format_report, pick_dir, pick_files, running_workers,
                     show_error, start_worker, stop_workers, Worker)
from .mapping_widgets import TargetTable
from .preview_dialog import show_preview
from .template_bar import TemplateBar
from .theme import (Card, CollapsibleCard, FileList, ghost_button, hint_label,
                    primary_button, run_bar)

SOURCE_EXTS = ["数据 / PDF 文件 (*.csv *.txt *.tsv *.json *.xlsx *.xlsm *.pdf)",
               "所有文件 (*.*)"]
TARGET_EXTS = ["目标文件 (*.xlsx *.xlsm *.docx *.pptx)", "所有文件 (*.*)"]


def describe_targets(paths: list[str]) -> str:
    """Build the 「查看目标结构」 report (runs off the UI thread)."""
    lines: list[str] = []
    for path in paths:
        lower = path.lower()
        try:
            if lower.endswith((".docx", ".docm")):
                model = load_docx(path)
                lines.append(f"{path}\n  Word 表格数：{model.table_count}")
                for i, table in enumerate(model.tables[:10]):
                    lines.append(f"    表{i}: {len(table)}行 × {len(table[0]) if table else 0}列")
            elif lower.endswith((".pptx", ".pptm")):
                model = load_pptx(path)
                lines.append(f"{path}\n  PPT 页数：{len(model.slides)}")
                for slide in model.slides:
                    info = f"    第{slide.index + 1}页：表格{len(slide.tables)}个"
                    if slide.tables:
                        info += f"（{len(slide.tables[0])}行×{len(slide.tables[0][0])}列）"
                    lines.append(info)
            else:
                from ..core.spreadsheet import open_for_reading
                eng = open_for_reading(path)
                try:
                    names = eng.sheets()
                finally:
                    eng.close()
                lines.append(f"{path}\n  工作表：{', '.join(names)}")
        except Exception as exc:  # noqa: BLE001 - one bad file must not hide the rest
            lines.append(f"{path}\n  读取失败：{exc}")
    return "\n".join(lines)


class CrossTab(QWidget):
    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.source_paths: list[str] = []
        self.target_paths: list[str] = []
        self.headers: list[str] = []
        self.records: list[dict] = []
        self.worker: Worker | None = None
        self._workers: list[Worker] = []
        self._load_seq = 0
        self._preview_rows: list[list[object]] = []
        self._warnings: list[str] = []
        self._pending_run = False
        self._pending_reload = False
        self._pending_request: CrossFillRequest | None = None
        self._build()

    def _build(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(12)
        self._form = QWidget()
        self._form.setObjectName("TabForm")
        form_root = QVBoxLayout(self._form)
        form_root.setContentsMargins(0, 0, 0, 0)
        form_root.setSpacing(12)

        self.template_bar = TemplateBar("cross")
        self.template_bar.save_requested.connect(self._save_template)
        self.template_bar.load_requested.connect(self._load_template)
        form_root.addWidget(self.template_bar)

        splitter = QSplitter(Qt.Horizontal)
        splitter.setChildrenCollapsible(False)

        # ---- left: source files + preview ----
        left = QWidget()
        lgrid = QVBoxLayout(left)
        lgrid.setContentsMargins(0, 0, 0, 0)
        lgrid.setSpacing(0)

        src = Card("源数据", "读取数据，可多选")
        self.source_tabs = QTabWidget()
        self.source_tabs.setObjectName("DetailTabs")
        self.source_tabs.setDocumentMode(True)

        files_page = QWidget()
        fgrid = QVBoxLayout(files_page)
        fgrid.setContentsMargins(0, 6, 0, 0)
        self.source_list = FileList("添加含有待填写数据的源文件。")
        fgrid.addWidget(self.source_list, 1)
        sbtns = QHBoxLayout()
        sbtns.addWidget(QPushButton("添加源文件…", self, clicked=lambda: self._add_sources()))
        sbtns.addWidget(QPushButton("移除", self, clicked=lambda: self._remove_sources()))
        sbtns.addWidget(QPushButton("清空", self, clicked=lambda: self._clear_sources()))
        sbtns.addStretch(1)
        fgrid.addLayout(sbtns)
        sopt = QHBoxLayout()
        sopt.addWidget(QLabel("工作表"))
        self.src_sheet_edit = QLineEdit()
        sopt.addWidget(self.src_sheet_edit, 1)
        sopt.addWidget(QLabel("表头行"))
        self.src_header_spin = QSpinBox()
        self.src_header_spin.setRange(1, 200)
        self.src_header_spin.setValue(1)
        sopt.addWidget(self.src_header_spin)
        fgrid.addLayout(sopt)
        # A loaded preview must never keep describing files / settings that the
        # user has already changed.  ``textEdited`` fires only for real typing,
        # so applying a template (setText) does not wipe its own preview.
        self.src_sheet_edit.textEdited.connect(self._on_source_settings_changed)
        self.src_header_spin.valueChanged.connect(self._on_source_settings_changed)
        load_btn = ghost_button("载入并预览")
        load_btn.clicked.connect(self._load_sources)
        fgrid.addWidget(load_btn)
        self.source_tabs.addTab(files_page, "源文件")

        preview_page = QWidget()
        vgrid = QVBoxLayout(preview_page)
        vgrid.setContentsMargins(0, 6, 0, 0)
        self.preview_table = QTableWidget(0, 0)
        self.preview_table.setAlternatingRowColors(True)
        vgrid.addWidget(self.preview_table, 1)
        self.source_tabs.addTab(preview_page, "数据预览")

        src.body.addWidget(self.source_tabs, 1)
        lgrid.addWidget(src, 1)
        splitter.addWidget(left)

        # ---- right: targets + output ----
        right = QWidget()
        rgrid = QVBoxLayout(right)
        rgrid.setContentsMargins(0, 0, 0, 0)
        rgrid.setSpacing(0)

        tgt = Card("目标与输出", "写入结果，可多选")
        self.target_tabs = QTabWidget()
        self.target_tabs.setObjectName("DetailTabs")
        self.target_tabs.setDocumentMode(True)

        target_page = QWidget()
        tg = QVBoxLayout(target_page)
        tg.setContentsMargins(0, 6, 0, 0)
        self.target_list = FileList("添加用来填写的 Excel、Word 或 PowerPoint 文件。")
        tg.addWidget(self.target_list, 1)
        tbtns = QHBoxLayout()
        tbtns.addWidget(QPushButton("添加目标文件…", self, clicked=lambda: self._add_targets()))
        tbtns.addWidget(QPushButton("移除", self, clicked=lambda: self._remove(self.target_list)))
        tbtns.addWidget(QPushButton("清空", self, clicked=lambda: self.target_list.clear()))
        tbtns.addStretch(1)
        tg.addLayout(tbtns)
        inspect_btn = ghost_button("查看目标结构")
        inspect_btn.clicked.connect(self._inspect_targets)
        tg.addWidget(inspect_btn)
        self.target_tabs.addTab(target_page, "目标文件")

        out_page = QWidget()
        og = QVBoxLayout(out_page)
        og.setContentsMargins(0, 6, 0, 0)
        row = QHBoxLayout()
        row.addWidget(QLabel("输出目录"))
        self.outdir_edit = QLineEdit()
        self.outdir_edit.setPlaceholderText("默认目标文件所在目录")
        row.addWidget(self.outdir_edit, 1)
        row.addWidget(QPushButton("选择…", self, clicked=lambda: self._pick_dir()))
        og.addLayout(row)
        self.batch_box = QCheckBox("按源数据逐行生成（多条记录 → 多份文件）")
        self.batch_box.setChecked(True)
        og.addWidget(self.batch_box)
        og.addStretch(1)
        self.target_tabs.addTab(out_page, "输出设置")

        tgt.body.addWidget(self.target_tabs, 1)
        rgrid.addWidget(tgt, 1)
        splitter.addWidget(right)
        splitter.setSizes([560, 460])
        form_root.addWidget(splitter, 2)

        map_card = Card("字段映射", "源字段 → 目标位置")
        self.mapping_table = TargetTable()
        map_card.body.addWidget(self.mapping_table, 1)
        mbtns = QHBoxLayout()
        mbtns.addWidget(QPushButton("添加映射", self, clicked=lambda: self.mapping_table.add_row()))
        mbtns.addWidget(QPushButton("删除映射", self, clicked=lambda: self.mapping_table.remove_row(
            self.mapping_table.currentRow())))
        mbtns.addStretch(1)
        map_card.body.addLayout(mbtns)
        form_root.addWidget(map_card, 2)

        # At 1100x680 the fixed cards used to be squeezed below their minimum
        # heights and their contents overlapped.  Let the editing area scroll
        # as one page; the action bar and report remain visible below it.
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
        self.run_btn = primary_button("开始跨文件填表")
        self.run_btn.clicked.connect(self._run)
        self.status_label = QLabel("添加源文件和目标文件，然后配置字段映射。")
        root.addWidget(run_bar(self.status_label, self.validate_btn, self.run_btn))

        self.report_card = CollapsibleCard("结构信息 / 执行报告", expanded=False)
        self.info_edit = QTextEdit()
        self.info_edit.setReadOnly(True)
        self.info_edit.setMinimumHeight(90)
        self.report_card.body.addWidget(self.info_edit)
        root.addWidget(self.report_card)

    # -- helpers ------------------------------------------------------------
    def _remove(self, widget: QListWidget) -> None:
        for item in widget.selectedItems():
            widget.takeItem(widget.row(item))

    def _add_sources(self) -> None:
        files = pick_files(self, "选择源文件", SOURCE_EXTS, multi=True)
        if not files:
            return
        for path in files:
            self.source_list.addItem(QListWidgetItem(path))
        self._invalidate_sources("源文件已更新，请点击「载入并预览」。")

    def _remove_sources(self) -> None:
        before = self.source_list.count()
        self._remove(self.source_list)
        if self.source_list.count() != before:
            self._invalidate_sources("源文件已更新，请点击「载入并预览」。")

    def _clear_sources(self) -> None:
        if not self.source_list.count():
            return
        self.source_list.clear()
        self._reset_sources()
        self.status_label.setText("已清空源文件，请重新添加并载入。")

    def _on_source_settings_changed(self) -> None:
        self._invalidate_sources("源工作表或表头行已变更，请点击「载入并预览」。")

    def _reset_sources(self) -> None:
        """Drop the loaded table so the preview matches the current file list."""
        # Bumping the sequence discards any load that is still in flight.
        self._load_seq += 1
        self._pending_run = False
        self._pending_request = None
        self.headers = []
        self.records = []
        self._preview_rows = []
        self._warnings = []
        self.preview_table.clear()
        self.preview_table.setRowCount(0)
        self.preview_table.setColumnCount(0)

    def _invalidate_sources(self, message: str = "") -> None:
        if not self.source_list.count() and not (self.headers or self.records):
            return
        self._reset_sources()
        if message:
            self.status_label.setText(message)

    def _add_targets(self) -> None:
        files = pick_files(self, "选择目标文件", TARGET_EXTS, multi=True)
        for path in files:
            self.target_list.addItem(QListWidgetItem(path))

    def _pick_dir(self) -> None:
        path = pick_dir(self, "选择输出目录")
        if path:
            self.outdir_edit.setText(path)

    def _load_sources(self) -> None:
        paths = [self.source_list.item(i).text() for i in range(self.source_list.count())]
        if not paths:
            show_error(self, "缺少源", "请先添加源文件。")
            return
        # Clear immediately: while a slow file is being read the old preview
        # must not look like it belongs to the new file list.
        self._reset_sources()
        sequence = self._load_seq
        self.status_label.setText(f"正在读取 {len(paths)} 个源文件…")
        sheet = self.src_sheet_edit.text().strip()
        header_row = max(1, self.src_header_spin.value())
        # Every selected source is merged (the old preview only showed the first
        # file, so the number of rows did not match what the run would write).
        worker = start_worker(
            self,
            lambda progress=None, should_stop=lambda: False: merge_sources(
                paths, sheet, header_row, should_stop=should_stop),
            on_done=lambda table: self._on_sources_loaded(sequence, table),
            on_fail=lambda message: self._on_sources_failed(sequence, message),
            on_cancelled=lambda: None,
            on_finished=self._on_load_finished,
        )
        if worker is None:
            self._pending_reload = True
            self.status_label.setText("正在处理上一个任务，完成后自动载入来源…")

    def _on_sources_loaded(self, sequence: int, table) -> None:
        if sequence != self._load_seq:
            return
        self.headers = table.headers
        self.records = table.as_records()
        self._preview_rows = [list(row) for row in table.rows[:200]]
        self._warnings = list(table.warnings)
        self.preview_table.clear()
        self.preview_table.setRowCount(0)
        self.preview_table.setColumnCount(0)
        if self.headers:
            self.preview_table.setRowCount(len(self._preview_rows))
            self.preview_table.setColumnCount(len(self.headers))
            self.preview_table.setHorizontalHeaderLabels(self.headers)
            self.preview_table.setUpdatesEnabled(False)
            try:
                for r, row in enumerate(self._preview_rows):
                    for c, _head in enumerate(self.headers):
                        value = row[c] if c < len(row) else ""
                        self.preview_table.setItem(
                            r, c, QTableWidgetItem(str(value)))
            finally:
                self.preview_table.setUpdatesEnabled(True)
        status = f"源数据：{len(self.records)} 行 / {len(self.headers)} 列。"
        if self._warnings:
            status += " 注意：" + self._warnings[0]
        self.status_label.setText(status)

    def _on_sources_failed(self, sequence: int, message: str) -> None:
        if sequence != self._load_seq:
            return
        self.status_label.setText("读取源失败。")
        show_error(self, "读取源失败", message)

    def _inspect_targets(self) -> None:
        paths = [self.target_list.item(i).text() for i in range(self.target_list.count())]
        if not paths:
            self.info_edit.setPlainText("请先添加目标文件。")
            self.report_card.set_expanded(True)
            return
        if running_workers(self):
            self.status_label.setText("上一个任务还在运行，请稍候…")
            return
        # Reading Word / PowerPoint / Excel structure can take a while on large
        # files, so it runs in the shared worker instead of freezing the window.
        self._set_busy(True)
        self.status_label.setText("正在读取目标结构…")
        worker = start_worker(
            self,
            lambda progress=None, should_stop=lambda: False: describe_targets(paths),
            on_done=self._on_inspect_done, on_fail=self._on_inspect_failed,
            on_cancelled=self._on_cancelled, on_finished=self._on_worker_finished)
        if worker is None:
            self._set_busy(False)
            self.status_label.setText("上一个任务还在运行，请稍候…")

    def _on_inspect_done(self, text: str) -> None:
        self.info_edit.setPlainText(text)
        self.report_card.set_expanded(True)
        self.status_label.setText("已读取目标文件结构。")

    def _on_inspect_failed(self, message: str) -> None:
        self.status_label.setText("读取目标结构失败。")
        show_error(self, "读取目标结构失败", message)

    def _build_request(self) -> CrossFillRequest | None:
        sources = [self.source_list.item(i).text() for i in range(self.source_list.count())]
        targets = [self.target_list.item(i).text() for i in range(self.target_list.count())]
        if not sources:
            show_error(self, "缺少源", "请添加源文件。")
            return None
        if not targets:
            show_error(self, "缺少目标", "请添加目标文件。")
            return None
        try:
            entries = self.mapping_table.to_entries()
        except AppError as exc:
            show_error(self, "映射有误", str(exc))
            return None
        if not entries:
            show_error(self, "缺少映射", "请添加至少一条字段映射。")
            return None
        return CrossFillRequest(
            source_paths=sources,
            source_sheet=self.src_sheet_edit.text().strip(),
            source_header_row=max(1, self.src_header_spin.value()),
            target_paths=targets,
            mappings=entries,
            output_dir=self.outdir_edit.text().strip(),
            batch_by_row=self.batch_box.isChecked(),
        )

    def _set_busy(self, busy: bool) -> None:
        self.run_btn.setEnabled(not busy)
        self.validate_btn.setEnabled(not busy)
        if hasattr(self, "_form"):
            self._form.setEnabled(not busy)

    def _run(self, request: CrossFillRequest | bool | None = None) -> None:
        if running_workers(self):
            self.status_label.setText("上一个任务还在运行，请稍候…")
            return
        if not isinstance(request, CrossFillRequest):
            request = self._build_request()
        if request is None:
            return
        # A manual run satisfies a run queued from the preview dialog.
        self._pending_run = False
        self._pending_request = None
        self._set_busy(True)
        self.status_label.setText("正在跨文件填表…")
        worker = start_worker(
            self,
            lambda progress=None, should_stop=lambda: False: fill_cross_files(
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
        if request is None:
            return
        # The preview loads every source and computes the plan; keep it off the
        # UI thread so a large workbook does not freeze the window.
        self._set_busy(True)
        self.status_label.setText("正在生成预览…")
        worker = start_worker(
            self,
            lambda progress=None, should_stop=lambda: False: build_cross_preview(
                request, should_stop=should_stop),
            on_done=lambda result: self._on_preview_result(request, result),
            on_fail=self._on_preview_failed,
            on_cancelled=self._on_cancelled, on_finished=self._on_worker_finished)
        if worker is None:
            self._set_busy(False)
            self.status_label.setText("上一个任务还在运行，请稍候…")

    def _on_preview_result(self, request: CrossFillRequest, result) -> None:
        self.status_label.setText(
            f"预览完成：{result.total_rows} 行源数据，"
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
        self.info_edit.setPlainText(format_report(report))
        self.report_card.set_expanded(True)

    def _on_fail(self, message: str) -> None:
        self.status_label.setText("失败。")
        show_error(self, "跨文件填表失败", message)

    def _on_cancelled(self) -> None:
        self.status_label.setText("已取消。")

    def _on_worker_finished(self) -> None:
        self._set_busy(False)
        self._drain_pending()

    def _on_load_finished(self) -> None:
        # A 「载入并预览」 clicked while another load was running must still run
        # afterwards, otherwise the newly added files are silently ignored.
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
            if self.source_list.count():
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
            "sources": [self.source_list.item(i).text()
                        for i in range(self.source_list.count())],
            "targets": [self.target_list.item(i).text()
                        for i in range(self.target_list.count())],
            "source_sheet": self.src_sheet_edit.text().strip(),
            "source_header_row": self.src_header_spin.value(),
            "output_dir": self.outdir_edit.text().strip(),
            "batch_by_row": self.batch_box.isChecked(),
            "mappings": [entry.to_dict() for entry in
                         self.mapping_table.to_entries("")],
        }

    def _apply_template_data(self, data: dict) -> None:
        self.source_list.clear()
        for path in data.get("sources") or []:
            self.source_list.addItem(QListWidgetItem(path))
        self.target_list.clear()
        for path in data.get("targets") or []:
            self.target_list.addItem(QListWidgetItem(path))
        self.src_sheet_edit.setText(data.get("source_sheet") or "")
        self.src_header_spin.setValue(int(data.get("source_header_row", 1) or 1))
        self.outdir_edit.setText(data.get("output_dir") or "")
        self.batch_box.setChecked(bool(data.get("batch_by_row", True)))
        self.mapping_table.load(
            [MappingEntry.from_dict(item) for item in data.get("mappings", [])])
        self._reset_sources()
        if self.source_list.count():
            self._load_sources()

    def _save_template(self, name: str) -> None:
        try:
            templates.save_template(name, "cross", self._template_data())
        except AppError as exc:
            show_error(self, "保存模板失败", str(exc))
            return
        self.template_bar.refresh()
        self.template_bar.select(name)
        self.status_label.setText(f"模板已保存：{name}")

    def _load_template(self, name: str) -> None:
        try:
            template = templates.load_template(name, "cross")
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
        return stop_workers(self)
