"""UI helpers shared by the tabs."""

from __future__ import annotations

import os
import threading
import time
import traceback

from PySide6.QtCore import QSettings, QThread, QTimer, Signal
from PySide6.QtWidgets import (QFileDialog, QMessageBox, QWidget,
                               QApplication)

from ..core.errors import AppError, CancelledError


def app_settings() -> QSettings:
    """Application-wide settings (last folders, window geometry)."""
    return QSettings("TableFiller", "TableFiller")


def _last_dir(key: str) -> str:
    value = app_settings().value(f"paths/{key}", "")
    return value if isinstance(value, str) and os.path.isdir(value) else ""


def _remember_dir(path: str, key: str) -> None:
    if path and os.path.isdir(path):
        app_settings().setValue(f"paths/{key}", path)


def pick_files(parent: QWidget, title: str, extensions: list[str],
               multi: bool = True, key: str = "files") -> list[str]:
    filters = ";;".join(extensions)
    start = _last_dir(key)
    if multi:
        files, _ = QFileDialog.getOpenFileNames(parent, title, start, filters)
        result = list(files)
    else:
        path, _ = QFileDialog.getOpenFileName(parent, title, start, filters)
        result = [path] if path else []
    if result:
        _remember_dir(os.path.dirname(result[0]), key)
    return result


def pick_file(parent: QWidget, title: str, extensions: list[str],
              key: str = "files") -> str:
    files = pick_files(parent, title, extensions, multi=False, key=key)
    return files[0] if files else ""


def pick_dir(parent: QWidget, title: str = "选择目录", key: str = "dir") -> str:
    path = QFileDialog.getExistingDirectory(parent, title, _last_dir(key))
    if path:
        _remember_dir(path, key)
    return path


def save_file(parent: QWidget, title: str, default_name: str = "output.xlsx",
              extensions: list[str] | None = None, key: str = "save") -> str:
    extensions = extensions or ["Excel 表格 (*.xlsx *.xlsm)", "所有文件 (*.*)"]
    start = os.path.join(_last_dir(key), default_name) if _last_dir(key) else default_name
    path, _ = QFileDialog.getSaveFileName(parent, title, start, ";;".join(extensions))
    if path:
        _remember_dir(os.path.dirname(path), key)
    return path


def show_error(parent: QWidget, title: str, message: str) -> None:
    QMessageBox.critical(parent, title, message)


def show_info(parent: QWidget, title: str, message: str) -> None:
    QMessageBox.information(parent, title, message)


def show_warning(parent: QWidget, title: str, message: str) -> None:
    QMessageBox.warning(parent, title, message)


def confirm(parent: QWidget, title: str, message: str) -> bool:
    return QMessageBox.question(parent, title, message,
                                QMessageBox.Yes | QMessageBox.No,
                                QMessageBox.No) == QMessageBox.Yes


class Worker(QThread):
    """Run a callable off the UI thread and stream its results back.

    Long jobs accept an optional ``should_stop`` callable.  When the user closes
    the window the tab calls :meth:`request_cancel`; the filler checks the flag
    between items and unwinds *before* saving, so a cancelled job never writes a
    half-finished workbook.  ``QThread.terminate()`` is never used: killing a
    thread while openpyxl/COM holds a file would corrupt it.
    """

    finished_ok = Signal(object)
    failed = Signal(str)
    progress = Signal(str)
    cancelled = Signal()

    def __init__(self, func, *args, parent: QWidget | None = None):
        super().__init__(parent)
        self._func = func
        self._args = args
        self._cancel = threading.Event()
        self._progress = False
        self._accepts_stop = False
        try:
            import inspect

            params = inspect.signature(func).parameters
            accepts_kwargs = any(
                p.kind == inspect.Parameter.VAR_KEYWORD for p in params.values())
            self._progress = "progress" in params or accepts_kwargs
            self._accepts_stop = "should_stop" in params or accepts_kwargs
        except (TypeError, ValueError):
            pass

    def request_cancel(self) -> None:
        self._cancel.set()

    @property
    def cancel_requested(self) -> bool:
        return self._cancel.is_set()

    def run(self) -> None:  # noqa: D401
        kwargs = {}
        if self._progress:
            kwargs["progress"] = self.progress.emit
        if self._accepts_stop:
            kwargs["should_stop"] = self._cancel.is_set
        try:
            result = self._func(*self._args, **kwargs)
        except CancelledError:
            self.cancelled.emit()
            return
        except AppError as exc:
            # Expected, user-facing failure: show the readable message only.
            self.failed.emit(str(exc))
            return
        except Exception as exc:  # noqa: BLE001 - surface to the UI
            self.failed.emit(f"{exc}\n\n{traceback.format_exc()}")
            return
        self.finished_ok.emit(result)


def _workers_of(owner) -> list[Worker]:
    workers = getattr(owner, "_workers", None)
    if workers is None:
        workers = []
        owner._workers = workers
    return workers


def _is_running(worker: Worker) -> bool:
    try:
        return worker.isRunning()
    except RuntimeError:  # the C++ object was already destroyed
        return False


def running_workers(owner) -> list[Worker]:
    """Return the owner's live workers (including a legacy ``worker`` attr)."""
    workers = list(_workers_of(owner))
    current = getattr(owner, "worker", None)
    if current is not None and current not in workers:
        workers.append(current)
    return [worker for worker in workers if _is_running(worker)]


def task_bar(owner: QWidget):
    """Show a non-blocking cancel action only while a tab has a job."""
    from .theme import ghost_button, run_bar

    def cancel() -> None:
        for worker in running_workers(owner):
            worker.request_cancel()
            owner.cancel_btn.setEnabled(False)
            owner.status_label.setText("正在取消，请等待当前步骤结束…")

    owner.cancel_btn = ghost_button("取消任务")
    owner.cancel_btn.hide()
    owner.cancel_btn.clicked.connect(cancel)
    return run_bar(owner.status_label, owner.validate_btn, owner.run_btn, owner.cancel_btn)


def start_worker(owner, func, on_done=None, on_fail=None, on_cancelled=None,
                 on_finished=None) -> Worker | None:
    """Start *func* in a tracked worker, or return ``None`` when one is busy.

    Serialising tasks per tab is what stops a double click from launching two
    OCR runs that both write to the same workbook.
    """
    if running_workers(owner):
        return None
    worker = Worker(func)
    workers = _workers_of(owner)
    workers.append(worker)
    cancel_btn = getattr(owner, "cancel_btn", None)
    if cancel_btn is not None:
        cancel_btn.setEnabled(True)
        cancel_btn.show()
        worker.progress.connect(owner.status_label.setText)

    def _finished() -> None:
        if cancel_btn is not None and getattr(owner, "worker", None) is worker:
            cancel_btn.hide()
        _cleanup()

    def _cleanup() -> None:
        # ``finished`` is emitted just before the OS thread fully exits, so
        # dropping the last reference here could destroy a still-running
        # QThread (which aborts the process).  Re-check on the next event-loop
        # turn, when the thread is really gone.
        if _is_running(worker):
            QTimer.singleShot(0, _cleanup)
            return
        if worker in workers:
            workers.remove(worker)
        if getattr(owner, "worker", None) is worker:
            owner.worker = None
        # The closure below captures ``worker`` itself.  Keeping the
        # worker.finished -> _cleanup connection therefore creates a reference
        # cycle that can outlive QApplication and crash during interpreter
        # shutdown on some PySide6 builds.  The thread is finished and all
        # result signals have already been delivered, so break that cycle now.
        try:
            worker.finished.disconnect(_finished)
        except (RuntimeError, TypeError):
            pass
        # Let Qt delete the thread object through its event loop instead of
        # dropping the last Python reference (which warns about a shared
        # QObject being deleted directly).
        worker.deleteLater()

    worker.finished.connect(_finished)
    if on_done is not None:
        worker.finished_ok.connect(on_done)
    if on_fail is not None:
        worker.failed.connect(on_fail)
    if on_cancelled is not None:
        worker.cancelled.connect(on_cancelled)
    if on_finished is not None:
        worker.finished.connect(on_finished)
    owner.worker = worker
    worker.start()
    return worker


def stop_workers(owner, timeout_ms: int = 5000) -> bool:
    """Cancel and wait for the owner's workers.

    Returns ``False`` when a worker is still running after the timeout; the
    caller must then keep the window open.  Destroying a running ``QThread``
    aborts the process, so refusing to close is the only safe option.
    """
    workers = running_workers(owner)
    if not workers:
        return True
    for worker in workers:
        worker.request_cancel()
    deadline = time.monotonic() + max(timeout_ms, 0) / 1000.0
    for worker in workers:
        remaining = max(0, int((deadline - time.monotonic()) * 1000))
        try:
            if not worker.wait(remaining):
                return False
        except RuntimeError:
            continue
    return not running_workers(owner)


def format_report(report) -> str:
    lines = [f"【{report.title}】完成：写入 {report.written} 处"
             f"{'，失败 ' + str(report.failed) if report.failed else ''}"]
    if report.output_path:
        lines.append(f"输出：{report.output_path}")
    for warning in report.warnings:
        lines.append(f"  · {warning}")
    return "\n".join(lines)
