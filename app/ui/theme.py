"""Modern visual theme for the application.

Centralises the colour palette, the Qt stylesheet and a few small reusable
widgets so every page looks consistent.  Call :func:`apply_theme` once right
after creating the ``QApplication``.
"""

from __future__ import annotations

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import (QColor, QFont, QIcon, QLinearGradient, QPainter,
                           QPainterPath, QPixmap)
from PySide6.QtWidgets import (QApplication, QFrame, QHBoxLayout, QLabel, QListWidget,
                               QPushButton, QSizePolicy, QToolButton,
                               QVBoxLayout, QWidget)

# ---------------------------------------------------------------------------
# Palette
# ---------------------------------------------------------------------------

ACCENT = "#146351"
ACCENT_HOVER = "#104F41"
ACCENT_PRESSED = "#0B4034"
ACCENT_SOFT = "#E5F2EC"

BG = "#F2F5F3"
SURFACE = "#FFFFFF"
SURFACE_ALT = "#F8FAF9"
BORDER = "#DCE5E0"
BORDER_STRONG = "#C6D4CC"
TEXT = "#23352E"
TEXT_STRONG = "#172923"
MUTED = "#546860"
SUCCESS = "#10B981"
WARNING = "#F59E0B"
DANGER = "#EF4444"

RADIUS = 10


def build_stylesheet() -> str:
    """Return the application-wide Qt stylesheet."""
    return f"""
    * {{
        font-family: "Microsoft YaHei UI", "Segoe UI", "PingFang SC", "Noto Sans CJK SC", sans-serif;
        font-size: 13px;
        color: {TEXT};
    }}

    QMainWindow, #AppRoot, QDialog {{
        background: {BG};
    }}

    /* ---------- workspace shell ---------- */
    QFrame#WorkspaceRail {{
        background: #19382F;
        border: none;
    }}
    QLabel#RailBrand {{
        color: #F4FAF6;
        font-size: 14px;
        font-weight: 700;
    }}
    QLabel#RailVersion {{
        color: #B1CBC0;
        padding-left: 8px;
        font-size: 12px;
    }}
    QPushButton#WorkspaceButton {{
        background: transparent;
        color: #D4E7DE;
        border: 1px solid transparent;
        border-radius: 7px;
        padding: 9px 12px;
        min-height: 20px;
        text-align: left;
    }}
    QPushButton#WorkspaceButton:hover {{
        background: #23483C;
    }}
    QPushButton#WorkspaceButton:checked {{
        background: #2D5547;
        border-left: 3px solid #91D6B8;
        padding-left: 10px;
        color: #FFFFFF;
        font-weight: 700;
    }}
    QPushButton#WorkspaceButton:focus {{
        border-color: #91D6B8;
    }}
    QTabWidget#Workspaces::pane {{
        border: 0;
        top: 0;
    }}
    QLabel#AppTitle {{
        font-size: 24px;
        font-weight: 700;
        color: {TEXT_STRONG};
    }}
    QLabel#AppSubtitle {{
        font-size: 12px;
        color: {MUTED};
    }}
    QFrame#RunBar {{
        background: {SURFACE};
        border: 1px solid {BORDER};
        border-radius: 8px;
    }}
    QPushButton:focus, QToolButton:focus {{
        border-color: {ACCENT};
    }}
    QPushButton[role="primary"]:focus {{
        border-color: {TEXT_STRONG};
    }}

    /* ---------- tabs ---------- */
    QTabWidget::pane {{
        border: none;
        background: transparent;
        top: 8px;
    }}
    QTabWidget::tab-bar {{
        alignment: left;
    }}
    QTabBar {{
        background: transparent;
    }}
    QTabBar::tab {{
        background: transparent;
        color: {MUTED};
        border: 1px solid transparent;
        border-radius: 9px;
        padding: 9px 18px;
        margin-right: 6px;
        margin-bottom: 2px;
        font-weight: 600;
    }}
    QTabBar::tab:hover {{
        background: #EAF0EC;
        color: {TEXT};
    }}
    QTabBar::tab:selected {{
        background: {SURFACE};
        color: {ACCENT};
        border: 1px solid {BORDER};
    }}

    /* ---------- cards ---------- */
    QFrame#Card {{
        background: {SURFACE};
        border: 1px solid {BORDER};
        border-radius: 12px;
    }}
    QWidget#TemplateBar {{
        background: {SURFACE_ALT};
        border: 1px solid {BORDER};
        border-radius: 8px;
    }}
    QLabel#CardTitle {{
        font-size: 13px;
        font-weight: 700;
        color: {TEXT_STRONG};
    }}
    QLabel#SectionHint {{
        font-size: 12px;
        color: {MUTED};
    }}
    QLabel#StatusText {{
        color: {MUTED};
        font-size: 12px;
    }}
    QToolButton#CardToggle {{
        border: none;
        background: transparent;
        color: {TEXT_STRONG};
        font-weight: 700;
        font-size: 13px;
        padding: 2px 2px;
        text-align: left;
    }}
    QToolButton#CardToggle:hover {{
        color: {ACCENT};
    }}

    /* nested detail tabs inside a card */
    QTabWidget#DetailTabs::pane {{
        border: none;
        background: transparent;
        top: 6px;
    }}
    QTabWidget#DetailTabs QTabBar::tab {{
        background: transparent;
        color: {MUTED};
        border: 1px solid transparent;
        border-radius: 7px;
        padding: 6px 14px;
        margin-right: 4px;
        font-weight: 600;
    }}
    QTabWidget#DetailTabs QTabBar::tab:hover {{
        background: #F1F5F2;
        color: {TEXT};
    }}
    QTabWidget#DetailTabs QTabBar::tab:selected {{
        background: {ACCENT_SOFT};
        color: {ACCENT};
        border: 1px solid #D3E9DF;
    }}
    QTabWidget#DetailTabs QTabBar::tab:disabled {{
        color: #C3C8D2;
        background: transparent;
    }}

    /* ---------- buttons ---------- */
    QPushButton {{
        background: {SURFACE};
        color: {TEXT};
        border: 1px solid {BORDER_STRONG};
        border-radius: 8px;
        padding: 7px 14px;
        min-height: 16px;
    }}
    QPushButton:hover {{
        background: #F2F8F5;
        border-color: #81AB9B;
    }}
    QPushButton:pressed {{
        background: {ACCENT_SOFT};
    }}
    QPushButton:disabled {{
        color: #A0A7B4;
        background: #F1F4F2;
        border-color: #DEE6E0;
    }}
    QPushButton[role="primary"] {{
        background: {ACCENT};
        color: #FFFFFF;
        border: 1px solid {ACCENT};
        font-weight: 700;
        padding: 9px 22px;
    }}
    QPushButton[role="primary"]:hover {{
        background: {ACCENT_HOVER};
        border-color: {ACCENT_HOVER};
    }}
    QPushButton[role="primary"]:pressed {{
        background: {ACCENT_PRESSED};
    }}
    QPushButton[role="primary"]:disabled {{
        background: #D3E9DF;
        border-color: #D3E9DF;
        color: #FFFFFF;
    }}
    QPushButton[role="ghost"] {{
        background: transparent;
        border: 1px solid transparent;
        color: {ACCENT};
        font-weight: 600;
        padding: 6px 10px;
    }}
    QPushButton[role="ghost"]:hover {{
        background: {ACCENT_SOFT};
    }}
    QPushButton[role="outline"] {{
        background: {SURFACE};
        border: 1px solid #D3E9DF;
        color: {ACCENT};
        font-weight: 700;
        padding: 8px 16px;
    }}
    QPushButton[role="outline"]:hover {{
        background: {ACCENT_SOFT};
        border-color: {ACCENT};
    }}
    QPushButton[role="outline"]:pressed {{
        background: #D3E9DF;
    }}
    QPushButton[role="danger"] {{
        background: transparent;
        border: 1px solid transparent;
        color: {DANGER};
        padding: 6px 10px;
    }}
    QPushButton[role="danger"]:hover {{
        background: #FEF2F2;
        border-color: #FECACA;
    }}

    /* ---------- inputs ---------- */
    QLineEdit, QComboBox, QSpinBox, QDoubleSpinBox {{
        background: {SURFACE};
        border: 1px solid {BORDER_STRONG};
        border-radius: 8px;
        padding: 6px 10px;
        min-height: 18px;
        selection-background-color: #D3E9DF;
        selection-color: {TEXT_STRONG};
    }}
    QLineEdit:hover, QComboBox:hover, QSpinBox:hover, QDoubleSpinBox:hover {{
        border-color: #81AB9B;
    }}
    QLineEdit:focus, QComboBox:focus, QSpinBox:focus, QDoubleSpinBox:focus {{
        border: 1px solid {ACCENT};
    }}
    QLineEdit:read-only {{
        background: {SURFACE_ALT};
        color: {MUTED};
    }}
    QComboBox::drop-down {{
        border: none;
        width: 24px;
        subcontrol-origin: padding;
        subcontrol-position: center right;
    }}
    QComboBox QAbstractItemView {{
        background: {SURFACE};
        border: 1px solid {BORDER};
        border-radius: 8px;
        padding: 4px;
        selection-background-color: {ACCENT_SOFT};
        selection-color: {ACCENT};
        outline: none;
    }}
    QSpinBox::up-button, QSpinBox::down-button,
    QDoubleSpinBox::up-button, QDoubleSpinBox::down-button {{
        width: 16px;
        border: none;
        background: transparent;
    }}

    QTextEdit, QPlainTextEdit {{
        background: {SURFACE};
        border: 1px solid {BORDER_STRONG};
        border-radius: 10px;
        padding: 8px;
        selection-background-color: #D3E9DF;
    }}
    QTextEdit:focus, QPlainTextEdit:focus {{
        border: 1px solid {ACCENT};
    }}

    /* ---------- lists & tables ---------- */
    QListWidget, QTableWidget, QTreeWidget {{
        background: {SURFACE};
        border: 1px solid {BORDER};
        border-radius: 10px;
        gridline-color: #E7EEE9;
        alternate-background-color: {SURFACE_ALT};
        selection-background-color: {ACCENT_SOFT};
        selection-color: {TEXT_STRONG};
    }}
    QListWidget::item {{
        padding: 7px 8px;
        border-radius: 6px;
    }}
    QListWidget::item:hover {{
        background: {SURFACE_ALT};
    }}
    QListWidget::item:selected {{
        background: {ACCENT_SOFT};
        color: {ACCENT};
    }}
    QTableWidget::item {{
        padding: 5px 8px;
    }}
    QHeaderView::section {{
        background: #EEF4F0;
        color: #3D5B4F;
        border: none;
        border-bottom: 1px solid {BORDER};
        border-right: 1px solid #E7EEE9;
        padding: 8px 8px;
        font-weight: 700;
    }}
    QTableCornerButton::section {{
        background: #EEF4F0;
        border: none;
    }}

    /* ---------- misc ---------- */
    QCheckBox, QRadioButton {{
        spacing: 8px;
        color: {TEXT};
    }}
    QCheckBox::indicator, QRadioButton::indicator {{
        width: 16px;
        height: 16px;
    }}
    QGroupBox {{
        border: 1px solid {BORDER};
        border-radius: 12px;
        margin-top: 16px;
        padding: 14px 12px 12px 12px;
        background: {SURFACE};
        font-weight: 700;
    }}
    QGroupBox::title {{
        subcontrol-origin: margin;
        left: 14px;
        padding: 0 6px;
        color: {TEXT_STRONG};
    }}
    QSplitter::handle {{
        background: transparent;
    }}
    QSplitter::handle:horizontal {{
        width: 10px;
    }}
    QSplitter::handle:vertical {{
        height: 10px;
    }}
    QSplitter::handle:hover {{
        background: #DCE5E0;
        border-radius: 3px;
    }}

    QScrollBar:vertical {{
        background: transparent;
        width: 10px;
        margin: 2px;
    }}
    QScrollBar::handle:vertical {{
        background: #C6D4CC;
        border-radius: 4px;
        min-height: 28px;
    }}
    QScrollBar::handle:vertical:hover {{
        background: #81AB9B;
    }}
    QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{
        height: 0;
    }}
    QScrollBar:horizontal {{
        background: transparent;
        height: 10px;
        margin: 2px;
    }}
    QScrollBar::handle:horizontal {{
        background: #C6D4CC;
        border-radius: 4px;
        min-width: 28px;
    }}
    QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{
        width: 0;
    }}

    /* ---------- side panel ---------- */
    QFrame#SidePanelCard {{
        background: {SURFACE};
        border: 1px solid {BORDER};
        border-radius: 16px;
    }}
    QFrame#PanelHeader {{
        background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
            stop:0 {ACCENT}, stop:0.55 #1D7963, stop:1 #104F41);
        border: none;
        border-top-left-radius: 16px;
        border-top-right-radius: 16px;
    }}
    QLabel#PanelLogo {{
        background: rgba(255, 255, 255, 0.18);
        border-radius: 9px;
        color: #FFFFFF;
        font-size: 16px;
        font-weight: 700;
    }}
    QLabel#PanelTitle {{
        color: #FFFFFF;
        font-size: 15px;
        font-weight: 700;
    }}
    QLabel#PanelSubtitle {{
        color: rgba(255, 255, 255, 0.75);
        font-size: 11px;
    }}
    QToolButton#PanelHeaderButton {{
        color: rgba(255, 255, 255, 0.92);
        background: rgba(255, 255, 255, 0.16);
        border: 1px solid rgba(255, 255, 255, 0.10);
        border-radius: 7px;
        padding: 3px 8px;
        font-size: 11px;
        font-weight: 600;
    }}
    QToolButton#PanelHeaderButton:hover {{
        background: rgba(255, 255, 255, 0.30);
    }}
    QToolButton#PanelHeaderButton:checked {{
        background: #FFFFFF;
        color: {ACCENT};
        border-color: #FFFFFF;
    }}
    QFrame#PanelCard {{
        background: {SURFACE_ALT};
        border: 1px solid #E3EBE5;
        border-radius: 12px;
    }}
    QLabel#PanelCardTitle {{
        font-size: 12px;
        font-weight: 700;
        color: {TEXT_STRONG};
    }}
    QLabel#PanelHint {{
        font-size: 11px;
        color: {MUTED};
    }}
    QLabel#PanelStatus {{
        font-size: 11px;
        color: {MUTED};
    }}
    QToolButton#PanelDetectButton {{
        background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
            stop:0 #1D7963, stop:1 #146351);
        color: #FFFFFF;
        border: none;
        border-radius: 9px;
        padding: 9px 10px;
        font-size: 12px;
        font-weight: 700;
    }}
    QToolButton#PanelDetectButton:hover {{
        background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
            stop:0 {ACCENT}, stop:1 #104F41);
    }}
    QToolButton#PanelDetectButton:pressed {{
        background: {ACCENT_PRESSED};
    }}
    QLabel#PanelGreenBadge {{
        background: #DCFCE7;
        color: #15803D;
        border-radius: 8px;
        padding: 2px 8px;
        font-size: 10px;
        font-weight: 700;
    }}
    QToolButton#PanelGreenButton {{
        background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
            stop:0 #16A34A, stop:1 #22C55E);
        color: #FFFFFF;
        border: none;
        border-radius: 9px;
        padding: 9px 10px;
        font-size: 12px;
        font-weight: 700;
    }}
    QToolButton#PanelGreenButton:hover {{
        background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
            stop:0 #15803D, stop:1 #16A34A);
    }}
    QToolButton#PanelGreenButton:pressed {{
        background: #15803D;
    }}
    QToolButton#PanelGreenOutline {{
        background: #F0FDF4;
        color: #15803D;
        border: 1px solid #BBF7D0;
        border-radius: 9px;
        padding: 8px 10px;
        font-size: 12px;
        font-weight: 700;
    }}
    QToolButton#PanelGreenOutline:hover {{
        background: #DCFCE7;
        border-color: #86EFAC;
    }}
    QToolButton#PanelGreenOutline:disabled {{
        background: #F7FCF9;
        border-color: #E7F5EC;
        color: #A7D8BC;
    }}
    QLineEdit#FieldName {{
        background: {ACCENT_SOFT};
        border: 1px solid transparent;
        border-radius: 7px;
        padding: 5px 8px;
        color: {ACCENT_HOVER};
        font-weight: 600;
    }}
    QLineEdit#FieldName:focus {{
        background: {SURFACE};
        border: 1px solid #81AB9B;
    }}
    QLineEdit#FieldValue {{
        background: {SURFACE};
        border: 1px solid {BORDER};
        border-radius: 7px;
        padding: 5px 8px;
    }}
    QLineEdit#FieldValue:focus {{
        border: 1px solid {ACCENT};
    }}
    QToolButton#RowCopyButton {{
        background: {ACCENT_SOFT};
        color: {ACCENT};
        border: 1px solid #D3E9DF;
        border-radius: 7px;
        padding: 4px 8px;
        font-size: 11px;
        font-weight: 700;
    }}
    QToolButton#RowCopyButton:hover {{
        background: #D3E9DF;
    }}
    QToolButton#RowDeleteButton {{
        background: transparent;
        border: none;
        color: #94A3B8;
        border-radius: 7px;
        font-size: 11px;
        padding: 2px 5px;
    }}
    QToolButton#RowDeleteButton:hover {{
        color: {DANGER};
        background: #FEF2F2;
    }}
    QToolButton#PanelGhostButton {{
        background: transparent;
        border: 1px solid transparent;
        border-radius: 7px;
        color: {ACCENT};
        font-size: 11px;
        font-weight: 600;
        padding: 4px 6px;
    }}
    QToolButton#PanelGhostButton:hover {{
        background: {ACCENT_SOFT};
    }}
    QToolButton#PanelGhostDanger {{
        background: transparent;
        border: 1px solid transparent;
        border-radius: 7px;
        color: {DANGER};
        font-size: 11px;
        padding: 4px 6px;
    }}
    QToolButton#PanelGhostDanger:hover {{
        background: #FEF2F2;
    }}
    QScrollArea#PanelScroll {{
        background: transparent;
        border: none;
    }}
    QScrollArea#TabScroll {{
        background: transparent;
        border: none;
    }}
    QScrollArea#TabScroll > QWidget > QWidget,
    QWidget#TabForm {{
        background: transparent;
    }}
    QWidget#PanelBody {{
        background: transparent;
    }}
    QFrame#PanelFooter {{
        background: {SURFACE};
        border: none;
        border-top: 1px solid {BORDER};
        border-bottom-left-radius: 16px;
        border-bottom-right-radius: 16px;
    }}

    QStatusBar {{
        background: {SURFACE};
        border-top: 1px solid {BORDER};
        color: {MUTED};
        font-size: 12px;
    }}
    QStatusBar::item {{
        border: none;
    }}
    QMenuBar {{
        background: {SURFACE};
        border-bottom: 1px solid {BORDER};
    }}
    QMenuBar::item {{
        padding: 6px 10px;
        border-radius: 6px;
        background: transparent;
    }}
    QMenuBar::item:selected {{
        background: {ACCENT_SOFT};
        color: {ACCENT};
    }}
    QMenu {{
        background: {SURFACE};
        border: 1px solid {BORDER};
        border-radius: 10px;
        padding: 6px;
    }}
    QMenu::item {{
        padding: 7px 22px 7px 14px;
        border-radius: 6px;
    }}
    QMenu::item:selected {{
        background: {ACCENT_SOFT};
        color: {ACCENT};
    }}
    /* Keyboard focus must stay visible even on ghost / icon buttons whose
       normal rule resets the border to transparent.  Keep these rules last so
       they win over the per-widget styling above. */
    QPushButton:focus {{
        border: 2px solid {ACCENT};
    }}
    QPushButton[role="ghost"]:focus,
    QPushButton[role="outline"]:focus,
    QPushButton[role="danger"]:focus,
    QToolButton#CardToggle:focus {{
        border: 2px solid {ACCENT};
    }}
    QToolButton#PanelHeaderButton:focus,
    QToolButton#PanelDetectButton:focus,
    QToolButton#PanelGreenButton:focus,
    QToolButton#PanelGreenOutline:focus,
    QToolButton#RowCopyButton:focus,
    QToolButton#RowDeleteButton:focus,
    QToolButton#PanelGhostButton:focus,
    QToolButton#PanelGhostDanger:focus {{
        border: 2px solid #F59E0B;
    }}
    QToolTip {{
        background: {TEXT_STRONG};
        color: #FFFFFF;
        border: none;
        border-radius: 6px;
        padding: 6px 9px;
    }}
    """


def apply_theme(app: QApplication) -> None:
    """Apply the Fusion style, palette and stylesheet to *app*."""
    app.setStyle("Fusion")
    app.setStyleSheet(build_stylesheet())
    try:
        app.setWindowIcon(make_app_icon())
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Reusable widgets
# ---------------------------------------------------------------------------

class Card(QFrame):
    """A rounded white panel with an optional title row.

    ``card.body`` is the vertical layout to add content to.
    """

    def __init__(self, title: str = "", hint: str = "",
                 parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("Card")
        self._layout = QVBoxLayout(self)
        self._layout.setContentsMargins(14, 12, 14, 12)
        self._layout.setSpacing(10)

        if title:
            head = QHBoxLayout()
            head.setContentsMargins(0, 0, 0, 0)
            head.setSpacing(8)
            label = QLabel(title)
            label.setObjectName("CardTitle")
            head.addWidget(label)
            if hint:
                hint_label = QLabel(hint)
                hint_label.setObjectName("SectionHint")
                head.addSpacing(6)
                head.addWidget(hint_label)
            head.addStretch(1)
            self._layout.addLayout(head)

        self.body = self._layout


class FileList(QListWidget):
    """Show the next step in an empty file list without adding a fake item."""

    def __init__(self, placeholder: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.placeholder = placeholder
        self.setAccessibleDescription(placeholder)
        self.setAlternatingRowColors(True)

    def paintEvent(self, event) -> None:
        super().paintEvent(event)
        if self.count():
            return
        painter = QPainter(self.viewport())
        painter.setPen(QColor(MUTED))
        painter.drawText(self.viewport().rect().adjusted(12, 6, -12, -6),
                         Qt.AlignCenter | Qt.TextWordWrap, self.placeholder)
        painter.end()


def run_bar(status: QLabel, preview: QPushButton, run: QPushButton,
            cancel: QPushButton | None = None) -> QFrame:
    bar = QFrame()
    bar.setObjectName("RunBar")
    layout = QHBoxLayout(bar)
    layout.setContentsMargins(12, 6, 8, 6)
    layout.setSpacing(8)
    status.setObjectName("StatusText")
    status.setWordWrap(True)
    layout.addWidget(status, 1)
    if cancel is not None:
        layout.addWidget(cancel)
    layout.addWidget(preview)
    layout.addWidget(run)
    return bar


def section_title(text: str) -> QLabel:
    label = QLabel(text)
    label.setObjectName("CardTitle")
    return label


def hint_label(text: str) -> QLabel:
    label = QLabel(text)
    label.setObjectName("SectionHint")
    return label


def set_role(button: QPushButton, role: str) -> QPushButton:
    """Set a dynamic style role: primary / ghost / danger / (empty)."""
    button.setProperty("role", role)
    button.style().unpolish(button)
    button.style().polish(button)
    return button


def primary_button(text: str, parent: QWidget | None = None) -> QPushButton:
    button = QPushButton(text, parent)
    button.setCursor(Qt.PointingHandCursor)
    return set_role(button, "primary")


def ghost_button(text: str, parent: QWidget | None = None) -> QPushButton:
    button = QPushButton(text, parent)
    button.setCursor(Qt.PointingHandCursor)
    return set_role(button, "ghost")


def danger_button(text: str, parent: QWidget | None = None) -> QPushButton:
    button = QPushButton(text, parent)
    button.setCursor(Qt.PointingHandCursor)
    return set_role(button, "danger")


def divider() -> QFrame:
    line = QFrame()
    line.setFrameShape(QFrame.HLine)
    line.setStyleSheet(f"background: {BORDER}; border: none; max-height: 1px;")
    return line


class CollapsibleCard(QFrame):
    """A card whose body can be collapsed to a single header row.

    Collapsed by default, which keeps secondary panels such as the run report
    from stealing vertical space.
    """

    def __init__(self, title: str, expanded: bool = False,
                 parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("Card")
        outer = QVBoxLayout(self)
        outer.setContentsMargins(14, 8, 14, 10)
        outer.setSpacing(6)

        self._button = QToolButton()
        self._button.setObjectName("CardToggle")
        self._button.setText(title)
        self._button.setCheckable(True)
        self._button.setChecked(expanded)
        self._button.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self._button.setArrowType(Qt.DownArrow if expanded else Qt.RightArrow)
        self._button.setCursor(Qt.PointingHandCursor)
        self._button.clicked.connect(self._on_clicked)
        outer.addWidget(self._button)

        self._content = QWidget()
        self.body = QVBoxLayout(self._content)
        self.body.setContentsMargins(0, 0, 0, 0)
        self.body.setSpacing(8)
        outer.addWidget(self._content)

        self._expanded = expanded
        self._content.setVisible(expanded)

    def _on_clicked(self) -> None:
        self.set_expanded(self._button.isChecked())

    def set_expanded(self, expanded: bool) -> None:
        self._expanded = expanded
        self._button.setChecked(expanded)
        self._button.setArrowType(Qt.DownArrow if expanded else Qt.RightArrow)
        self._content.setVisible(expanded)

    def is_expanded(self) -> bool:
        return self._expanded


# ---------------------------------------------------------------------------
# Application icon (drawn at runtime, no asset files needed)
# ---------------------------------------------------------------------------

def make_app_icon(size: int = 64) -> QIcon:
    """Draw a simple rounded-square icon with a grid glyph."""
    pixmap = QPixmap(size, size)
    pixmap.fill(Qt.transparent)
    painter = QPainter(pixmap)
    painter.setRenderHint(QPainter.Antialiasing, True)

    gradient = QLinearGradient(QPointF(0, 0), QPointF(size, size))
    gradient.setColorAt(0.0, QColor("#1D7963"))
    gradient.setColorAt(1.0, QColor("#104F41"))
    path = QPainterPath()
    path.addRoundedRect(QRectF(2, 2, size - 4, size - 4), size * 0.24, size * 0.24)
    painter.fillPath(path, gradient)

    # grid glyph
    painter.setPen(Qt.NoPen)
    painter.setBrush(QColor(255, 255, 255, 235))
    margin = size * 0.24
    gap = size * 0.06
    cell = (size - 2 * margin - gap) / 2.0
    for row in range(2):
        for col in range(2):
            x = margin + col * (cell + gap)
            y = margin + row * (cell + gap)
            painter.drawRoundedRect(QRectF(x, y, cell, cell), cell * 0.22, cell * 0.22)
    painter.end()
    return QIcon(pixmap)
