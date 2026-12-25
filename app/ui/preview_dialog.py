"""Dialog that shows a fill preview and blocks execution on validation errors."""

from __future__ import annotations

import html

from PySide6.QtWidgets import (QAbstractItemView, QDialog, QDialogButtonBox,
                               QLabel, QTableWidget, QTableWidgetItem,
                               QTextEdit, QVBoxLayout, QWidget)

from ..core.preview import PreviewResult, preview_row_limit
from .theme import Card, set_role


def populate_preview(table: QTableWidget, rows: list, headers: list[str] | None = None,
                     total_rows: int | None = None) -> None:
    """Fill a read-only sample without creating items for empty cells."""
    width = len(headers) if headers is not None else max(map(len, rows), default=0)
    count = min(len(rows), preview_row_limit(width))
    total = len(rows) if total_rows is None else total_rows
    updates = table.updatesEnabled()
    table.setUpdatesEnabled(False)
    try:
        table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        table.clear()
        table.setRowCount(0)
        table.setColumnCount(width)
        if headers:
            table.setHorizontalHeaderLabels(headers)
        table.setRowCount(count)
        for r, row in enumerate(rows[:count]):
            for c, value in enumerate(row):
                if value is not None and value != "":
                    table.setItem(r, c, QTableWidgetItem(str(value)))
        table.setToolTip(f"共 {total} 行，仅显示前 {count} 行" if total > count else "")
    finally:
        table.setUpdatesEnabled(updates)


class PreviewDialog(QDialog):
    def __init__(self, result: PreviewResult, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.result = result
        self.setWindowTitle(result.title or "预览 / 校验")
        self.resize(920, 640)
        self._build()

    def _build(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 16)
        layout.setSpacing(12)

        head = Card("执行预览")
        summary = QLabel(self.result.summary or "执行预览")
        summary.setWordWrap(True)
        head.body.addWidget(summary)
        if self.result.details:
            details = QLabel("\n".join(self.result.details))
            details.setWordWrap(True)
            details.setObjectName("StatusText")
            head.body.addWidget(details)
        layout.addWidget(head)

        issues = QTextEdit()
        issues.setReadOnly(True)
        issues.setMaximumHeight(140)
        issues.setHtml(self._issues_html())
        layout.addWidget(issues)

        table = QTableWidget(0, 0)
        table.setSelectionBehavior(QAbstractItemView.SelectRows)
        table.setAlternatingRowColors(True)
        table.setShowGrid(False)
        table.verticalHeader().setVisible(False)
        populate_preview(table, self.result.rows, self.result.headers, self.result.total_rows)
        layout.addWidget(table, 1)

        buttons = QDialogButtonBox()
        self.run_button = buttons.addButton("开始执行", QDialogButtonBox.AcceptRole)
        set_role(self.run_button, "primary")
        cancel = buttons.addButton("取消", QDialogButtonBox.RejectRole)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

        if not self.result.ok:
            self.run_button.setEnabled(False)
            self.run_button.setToolTip("存在校验错误，请先修正后再执行。")

    def _issues_html(self) -> str:
        issues = self.result.issues.issues
        if not issues:
            return '<div style="color:#2e7d32">校验通过，没有发现问题。</div>'
        parts: list[str] = []
        for issue in issues:
            color = "#b00020" if issue.level == "error" else "#8a6d00"
            parts.append(f'<div style="color:{color}">{html.escape(str(issue))}</div>')
        return "".join(parts)


def show_preview(parent: QWidget, result: PreviewResult) -> bool:
    """Show *result* and return True when the user chose to continue."""
    dialog = PreviewDialog(result, parent)
    return dialog.exec() == QDialog.Accepted
