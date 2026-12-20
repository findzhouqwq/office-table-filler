"""Main window: a modern header, the three feature tabs and a status bar."""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtGui import QAction, QKeySequence
from PySide6.QtWidgets import (QButtonGroup, QFrame, QHBoxLayout, QLabel,
                               QMainWindow, QMessageBox, QPushButton, QTabWidget,
                               QVBoxLayout, QWidget)

from .. import __version__
from .common import app_settings, confirm, running_workers
from .cross_tab import CrossTab
from .image_tab import ImageTab
from .side_panel import SidePanel
from .text_tab import TextTab
from .theme import make_app_icon, ghost_button


WORKSPACES = (
    (ImageTab, "图片识别", "识别图片和扫描件中的表格或字段，写入 Excel。"),
    (TextTab, "文字填表", "粘贴文本或导入数据文件，将字段对应到 Excel 的目标列。"),
    (CrossTab, "跨文件填表", "从多个源文件读取数据，批量填写 Excel、Word 或 PowerPoint。"),
)


class MainWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.side_panel: SidePanel | None = None
        self.setWindowTitle(f"表格批量填写工具 v{__version__}")
        self.setWindowIcon(make_app_icon())
        self.resize(1360, 800)
        self.setMinimumSize(1100, 680)
        self._build()
        self._restore_state()

    def _restore_state(self) -> None:
        geometry = app_settings().value("window/geometry")
        if geometry:
            self.restoreGeometry(geometry)
        state = app_settings().value("window/state")
        if state:
            self.restoreState(state)

    def _build(self) -> None:
        central = QWidget()
        central.setObjectName("AppRoot")
        root = QVBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        workspace = QHBoxLayout()
        workspace.setContentsMargins(0, 0, 0, 0)
        workspace.setSpacing(0)

        self.tabs = QTabWidget()
        self.tabs.setObjectName("Workspaces")
        self.tabs.tabBar().hide()
        for page, title, _ in WORKSPACES:
            self.tabs.addTab(page(), title)

        workspace.addWidget(self._build_sidebar())
        content = QWidget()
        content_layout = QVBoxLayout(content)
        content_layout.setContentsMargins(22, 14, 22, 14)
        content_layout.setSpacing(12)
        content_layout.addWidget(self._build_header())
        content_layout.addWidget(self.tabs, 1)
        workspace.addWidget(content, 1)
        root.addLayout(workspace, 1)

        self.tabs.currentChanged.connect(self._update_workspace)
        self._update_workspace(self.tabs.currentIndex())

        self.setCentralWidget(central)

        status = self.statusBar()
        status.showMessage("就绪。")
        status.setSizeGripEnabled(False)

        self._build_menu()

    def _build_sidebar(self) -> QWidget:
        rail = QFrame()
        rail.setObjectName("WorkspaceRail")
        rail.setFixedWidth(178)
        layout = QVBoxLayout(rail)
        layout.setContentsMargins(14, 18, 14, 14)
        layout.setSpacing(6)

        brand = QHBoxLayout()
        brand.setSpacing(8)
        logo = QLabel()
        logo.setPixmap(make_app_icon(64).pixmap(32, 32))
        brand.addWidget(logo)
        name = QLabel("表格批量填写")
        name.setObjectName("RailBrand")
        brand.addWidget(name, 1)
        layout.addLayout(brand)
        layout.addSpacing(18)

        self.navigation = QButtonGroup(self)
        for index, (_, title, _) in enumerate(WORKSPACES):
            button = QPushButton(title)
            button.setObjectName("WorkspaceButton")
            button.setCheckable(True)
            button.setCursor(Qt.PointingHandCursor)
            self.navigation.addButton(button, index)
            layout.addWidget(button)
        self.navigation.idClicked.connect(self.tabs.setCurrentIndex)
        layout.addStretch(1)
        version = QLabel(f"v{__version__}")
        version.setObjectName("RailVersion")
        layout.addWidget(version)
        return rail

    def _build_header(self) -> QWidget:
        header = QWidget()
        layout = QHBoxLayout(header)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(12)

        titles = QVBoxLayout()
        titles.setSpacing(1)
        self.workspace_title = QLabel()
        self.workspace_title.setObjectName("AppTitle")
        self.workspace_hint = QLabel()
        self.workspace_hint.setObjectName("AppSubtitle")
        titles.addWidget(self.workspace_title)
        titles.addWidget(self.workspace_hint)
        layout.addLayout(titles, 1)

        side_button = ghost_button("填表助手")
        side_button.setToolTip("打开贴在屏幕右侧的填表助手（Ctrl+Shift+A）")
        side_button.clicked.connect(self._toggle_side_panel)
        layout.addWidget(side_button)
        return header

    def _update_workspace(self, index: int) -> None:
        if index < 0:
            return
        _, title, hint = WORKSPACES[index]
        self.navigation.button(index).setChecked(True)
        self.workspace_title.setText(title)
        self.workspace_hint.setText(hint)

    def _build_menu(self) -> None:
        file_menu = self.menuBar().addMenu("文件(&F)")
        open_action = QAction("打开目标表格…", self)
        open_action.triggered.connect(self._open_target)
        file_menu.addAction(open_action)
        quit_action = QAction("退出", self)
        quit_action.triggered.connect(self.close)
        file_menu.addAction(quit_action)

        tools_menu = self.menuBar().addMenu("工具(&T)")
        self._side_action = QAction("侧边填表助手", self)
        self._side_action.setCheckable(True)
        self._side_action.setShortcut(QKeySequence("Ctrl+Shift+A"))
        # Application-wide so the shortcut also works while the side panel (a
        # separate tool window) has focus.
        self._side_action.setShortcutContext(Qt.ApplicationShortcut)
        self._side_action.setToolTip("在屏幕右缘打开 / 关闭填表助手")
        self._side_action.triggered.connect(self._toggle_side_panel)
        tools_menu.addAction(self._side_action)

        help_menu = self.menuBar().addMenu("帮助(&H)")
        about_action = QAction("关于", self)
        about_action.triggered.connect(self._about)
        help_menu.addAction(about_action)

    def _open_target(self) -> None:
        tab = self.tabs.currentWidget()
        if isinstance(tab, ImageTab):
            tab._pick_target()
        elif isinstance(tab, TextTab):
            tab._pick_target()
        elif isinstance(tab, CrossTab):
            # Cross-file filling uses several target files; the menu item used
            # to be a silent no-op on this page.
            tab._add_targets()

    # -- side panel --------------------------------------------------------
    def _ensure_side_panel(self) -> SidePanel:
        if self.side_panel is None:
            self.side_panel = SidePanel(self)
            self.side_panel.headers_provider = self._current_target_headers
            self.side_panel.target_provider = self._current_target_info
            self.side_panel.busy_provider = self._has_running_workers
            self.side_panel.closed.connect(self._on_side_panel_closed)
        return self.side_panel

    def _toggle_side_panel(self, checked: bool = False) -> None:
        panel = self._ensure_side_panel()
        if panel.isVisible() and not panel.is_collapsed():
            panel.hide_panel()
        else:
            # A collapsed rail is still visible; toggling it should expand the
            # panel again instead of making it disappear.
            panel.show_panel()
        self._side_action.setChecked(panel.isVisible())

    def _on_side_panel_closed(self) -> None:
        if hasattr(self, "_side_action"):
            self._side_action.setChecked(False)

    def _current_target_info(self) -> dict | None:
        """Return the target workbook selected in the current tab, if any."""
        tab = self.tabs.currentWidget()
        path_box = getattr(tab, "target_edit", None)
        path = path_box.text().strip() if path_box is not None else ""
        if not path:
            return None
        spin = getattr(tab, "header_spin", None)
        combo = getattr(tab, "sheet_combo", None)
        out_box = getattr(tab, "output_edit", None)
        return {
            "path": path,
            "sheet": combo.currentText() if combo is not None else "",
            "header_row": max(1, spin.value()) if spin is not None else 1,
            "output_path": out_box.text().strip() if out_box is not None else "",
        }

    def _current_target_headers(self) -> list[str]:
        """Return the headers of the target table for the side panel."""
        tab = self.tabs.currentWidget()
        text_widget = getattr(tab, "target_header_edit", None)
        if text_widget is not None:
            raw = text_widget.toPlainText().strip()
            if raw:
                return [part.strip() for part in raw.split("、") if part.strip()]

        info = self._current_target_info()
        if info is None:
            return []
        path = info["path"]
        header_row = info["header_row"]
        try:
            from ..core.spreadsheet import open_for_reading
            from ..core.utils import clean_text

            engine = open_for_reading(path)
            try:
                sheets = engine.sheets()
                if not sheets:
                    return []
                sheet = engine.sheet_name(info["sheet"])
                _, max_col = engine.dims(sheet)
                row = engine.read_block(sheet, header_row, 1, header_row, max_col)
                return [value for value in (
                    clean_text(cell) for cell in (row[0] if row else [])) if value]
            finally:
                engine.close()
        except Exception:  # noqa: BLE001 - fall back to manual field entry
            return []

    def _about(self) -> None:
        QMessageBox.about(
            self, "关于",
            f"<b>表格批量填写工具</b> v{__version__}<br><br>"
            "支持三种填表方式：<br>"
            "① 图片识别批量填表（OCR + 表格线检测）<br>"
            "② 文字 / CSV / JSON 填表<br>"
            "③ 跨文件填表（源文件 → 多个目标文件）<br><br>"
            "适配 Microsoft Office（Excel / Word / PowerPoint）、WPS、OnlyOffice。",
        )

    def _has_running_workers(self) -> bool:
        for index in range(self.tabs.count()):
            if running_workers(self.tabs.widget(index)):
                return True
        return False

    def closeEvent(self, event) -> None:  # noqa: N802 - Qt naming
        if self._has_running_workers() and not confirm(
            self, "确认退出", "有任务正在运行，确定要退出吗？"
        ):
            event.ignore()
            return
        # A running QThread must never be destroyed with its parent widget:
        # Qt aborts the process.  Tabs cancel their jobs and report whether the
        # thread really exited; if it did not, keep the window open.
        still_running = False
        for index in range(self.tabs.count()):
            widget = self.tabs.widget(index)
            closer = getattr(widget, "on_before_close", None)
            if callable(closer) and closer() is False:
                still_running = True
        if still_running:
            event.ignore()
            # No modal dialog here: the user already confirmed the exit, and a
            # blocking box inside closeEvent is both annoying and untestable.
            self.statusBar().showMessage(
                "已请求取消正在执行的任务，但它还没有结束；请稍等片刻后再关闭窗口。", 8000)
            return
        if self.side_panel is not None:
            self.side_panel.hide_panel()
        app_settings().setValue("window/geometry", self.saveGeometry())
        app_settings().setValue("window/state", self.saveState())
        event.accept()
