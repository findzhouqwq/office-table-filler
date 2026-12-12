"""Spreadsheet engines.

Two engines share the same interface:

* :class:`OpenpyxlEngine` — edits ``.xlsx`` files directly with openpyxl.  This
  works for **Microsoft Office, WPS Office and OnlyOffice** files because all
  three read/write the same OOXML format.  Nothing has to be installed or
  running, and it is the default.
* :class:`ExcelComEngine` — drives a live Excel / WPS ET instance through
  Windows COM.  Preserves charts and everything else, but needs Office or WPS
  installed.  Selected automatically when available and preferred.
"""

from __future__ import annotations

import os
import re
import threading
from typing import Iterable, Sequence

from .errors import EngineError, FillError
from .safeio import backup_file, save_with_backup
from .utils import clean_text, norm_header

try:  # pragma: no cover - import guard
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter, column_index_from_string
    from openpyxl.utils.cell import range_boundaries
    from openpyxl.cell.cell import MergedCell
    from openpyxl.worksheet.worksheet import Worksheet

    _HAS_OPENPYXL = True
except Exception:  # pragma: no cover
    _HAS_OPENPYXL = False


# Excel / WPS ET ProgIDs, best first.
_EXCEL_PROGIDS = ("Excel.Application", "ET.Application", "ket.Application", "wps.Application")

# ``MsoAutomationSecurity`` values.  ``ForceDisable`` (3) stops macros from
# running when a workbook is opened, which is the only safe option for files
# that come from the user's inbox / a shared folder.  ``DisplayAlerts = False``
# does *not* disable macros; it only hides the prompt.
_MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3

# FileFormat values used when SaveAs must not inherit the source format.
_FILE_FORMATS = {
    ".xlsx": 51,   # xlOpenXMLWorkbook
    ".xlsm": 52,   # xlOpenXMLWorkbookMacroEnabled
    ".xlsb": 50,   # xlExcel12
    ".xls": 56,    # xlExcel8
    ".xltx": 54,   # xlOpenXMLTemplate
    ".xltm": 53,   # xlOpenXMLTemplateMacroEnabled
}


def excel_progid() -> str | None:
    """Return the first registered Excel/WPS spreadsheet ProgID, or ``None``.

    The Windows registry is probed instead of dispatching COM: creating an
    application instance only to test whether it exists would leak an orphan
    Excel process on every call (this function is called at startup and for
    every engine lookup).
    """
    try:
        import winreg
    except ImportError:  # not running on Windows
        return None
    for progid in _EXCEL_PROGIDS:
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, rf"{progid}\CLSID"):
                return progid
        except OSError:
            continue
    return None


def available_engines() -> dict[str, bool]:
    return {
        "openpyxl": _HAS_OPENPYXL,
        "com": excel_progid() is not None,
    }


# ---------------------------------------------------------------------------
# Interface
# ---------------------------------------------------------------------------

class SpreadsheetEngine:
    """Common spreadsheet operations used by the fillers."""

    name = "base"

    # -- lifecycle ---------------------------------------------------------
    def open(self, path: str, keep_vba: bool = False) -> None:
        raise NotImplementedError

    def close(self) -> None:
        raise NotImplementedError

    def save(self, path: str | None = None, backup: bool = True,
             warnings: list[str] | None = None) -> str:
        raise NotImplementedError

    # -- inspection --------------------------------------------------------
    def sheets(self) -> list[str]:
        raise NotImplementedError

    def active(self) -> str:
        raise NotImplementedError

    def set_active(self, name: str) -> None:
        raise NotImplementedError

    def worksheet(self, sheet: str = ""):
        """Return the engine-specific worksheet object.

        Core helpers that need merged-cell or direct cell access go through
        this public method instead of reaching into the private ``_ws``.
        """
        raise NotImplementedError

    def dims(self, sheet: str = "") -> tuple[int, int]:
        raise NotImplementedError

    def used_range(self, sheet: str = "") -> tuple[int, int, int, int]:
        """Return ``(min_row, min_col, max_row, max_col)`` of non-empty cells."""
        raise NotImplementedError

    def cell_value(self, sheet: str, coord: str) -> object:
        raise NotImplementedError

    def cell_exists(self, sheet: str, coord: str) -> bool:
        raise NotImplementedError

    def header_map(self, sheet: str, row: int = 1) -> dict[str, str]:
        raise NotImplementedError

    def read_block(self, sheet: str, min_row: int, min_col: int,
                   max_row: int, max_col: int) -> list[list[object]]:
        """Read a rectangle in one go, row by row.

        The default implementation goes through :meth:`cell_value`; engines
        override it with a bulk read so loading a large source sheet does not
        pay coordinate parsing for every single cell.
        """
        rows: list[list[object]] = []
        for row in range(int(min_row), int(max_row) + 1):
            values: list[object] = []
            for col in range(int(min_col), int(max_col) + 1):
                values.append(self.cell_value(
                    sheet, f"{get_column_letter(col)}{row}"))
            rows.append(values)
        return rows

    # -- writing -----------------------------------------------------------
    def write_value(self, sheet: str, coord: str, value: object) -> None:
        raise NotImplementedError

    def write_row(self, sheet: str, row: int, values: Sequence[object]) -> None:
        raise NotImplementedError

    def write_rows(self, sheet: str, start_row: int, rows: Iterable[Sequence[object]]) -> int:
        raise NotImplementedError

    def append_rows(self, sheet: str, rows: Iterable[Sequence[object]]) -> int:
        raise NotImplementedError

    def write_cells(self, sheet: str, cells: Iterable[tuple[int, int, object]]) -> int:
        """Write ``(row, column, value)`` triples, resolving the sheet once.

        Column-wise fills (the cross-file feature writes one column per
        mapping) used to call :meth:`write_value` for every cell, which
        re-resolved the worksheet and re-parsed an ``A1`` string each time.
        Engines override this with a bulk write; the default keeps the public
        contract for engines that can only address cells by name.
        """
        written = 0
        from openpyxl.utils import get_column_letter  # noqa: WPS433 - lazy on purpose

        for row, column, value in cells:
            self.write_value(sheet, f"{get_column_letter(int(column))}{int(row)}", value)
            written += 1
        return written

    # -- helpers -----------------------------------------------------------
    def sheet_name(self, sheet: str) -> str:
        if not sheet:
            return self.active()
        names = self.sheets()
        if sheet in names:
            return sheet
        lowered = {n.lower(): n for n in names}
        if sheet.lower() in lowered:
            return lowered[sheet.lower()]
        raise FillError(f"找不到工作表：{sheet}（可用：{', '.join(names)}）")

    def resolve_coord(self, ref: str) -> tuple[str, str]:
        """Split ``Sheet1!A1`` into ``(sheet, coord)``."""
        ref = (ref or "").strip()
        if "!" in ref:
            sheet, coord = ref.split("!", 1)
            return sheet.strip().strip("'"), coord.strip()
        return "", ref


# ---------------------------------------------------------------------------
# openpyxl implementation
# ---------------------------------------------------------------------------

_COORD_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d{1,7})$")
_MAX_COLUMN = 16384
_MAX_ROW = 1048576
# Excel rejects longer cell text and (older versions) control characters; write
# them as-is and the workbook can be marked as corrupted.
_MAX_CELL_TEXT = 32767
# Control characters, lone surrogates and the two non-characters are rejected
# by openpyxl/lxml at save time; stripping them here keeps the failure local to
# the cell instead of aborting the save with an encoding traceback.
_ILLEGAL_XML_RE = re.compile(
    "[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


def _dimension_bounds(ws) -> tuple[int, int, int, int] | None:
    """Return openpyxl's ``(min_col, min_row, max_col, max_row)`` when known.

    ``read_only`` worksheets only know their extent when the file carries a
    ``<dimension>`` element, so fall back to openpyxl's own calculation.
    """
    try:
        dimension = ws.calculate_dimension()
    except Exception:  # noqa: BLE001 - a malformed sheet must not break reading
        return None
    if not dimension or ":" not in dimension:
        return None
    try:
        return range_boundaries(dimension)
    except Exception:  # noqa: BLE001
        return None


def _validate_coord(coord: str) -> None:
    """Reject coordinates outside the range Excel can represent."""
    match = _COORD_RE.match(coord or "")
    if not match:
        raise FillError(f"非法单元格地址：{coord}")
    if column_index_from_string(match.group(1).upper()) > _MAX_COLUMN:
        raise FillError(f"单元格地址超出 Excel 列范围：{coord}")
    if int(match.group(2)) > _MAX_ROW:
        raise FillError(f"单元格地址超出 Excel 行范围：{coord}")


def _clean_cell_text(value: object) -> object:
    """Strip XML control characters and reject over-long cell text."""
    if not isinstance(value, str):
        return value
    text = _ILLEGAL_XML_RE.sub("", value)
    if len(text) > _MAX_CELL_TEXT:
        raise FillError(
            f"单元格内容超过 Excel 上限（{_MAX_CELL_TEXT} 字符），"
            "请缩短数据或拆分后再填写。")
    return text


def _set_cell_value(cell, value: object) -> None:
    """Assign *value* without letting untrusted text become a live formula.

    OCR output and imported data may start with ``=`` (e.g.
    ``=HYPERLINK(...)``).  openpyxl treats such strings as formulas, which is a
    spreadsheet-injection risk, so force them to be plain text.
    """
    if isinstance(cell, MergedCell):
        # openpyxl returns a read-only MergedCell for every covered coordinate;
        # assigning to it used to raise a bare AttributeError mid-run.
        raise FillError(
            f"单元格 {cell.coordinate} 位于合并区域内，不能直接写入；"
            "请先取消合并或改用该区域左上角的单元格。")
    value = _clean_cell_text(value)
    cell.value = value
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "s"


def _set_com_value(cell, value: object) -> None:
    """COM counterpart of :func:`_set_cell_value`."""
    value = _clean_cell_text(value)
    if isinstance(value, str) and value.startswith("="):
        cell.NumberFormat = "@"
    cell.Value = value


class OpenpyxlEngine(SpreadsheetEngine):
    name = "openpyxl"

    def __init__(self) -> None:
        if not _HAS_OPENPYXL:
            raise EngineError("未安装 openpyxl，无法使用直接读写引擎。")
        self.path = ""
        self._wb = None
        self._active = ""
        self._read_only = False
        self._opened_signature: tuple[int, int] | None = None

    @staticmethod
    def _file_signature(path: str) -> tuple[int, int] | None:
        try:
            info = os.stat(path)
        except OSError:
            return None
        return (info.st_mtime_ns, info.st_size)

    # -- lifecycle ---------------------------------------------------------
    def open(self, path: str, keep_vba: bool = False, read_only: bool = False,
             data_only: bool = False) -> None:
        """Load *path*.

        ``read_only=True`` streams the worksheet instead of materialising a
        ``Cell`` object per coordinate.  Source tables only have to be read, so
        :func:`app.core.data_io.load_spreadsheet` uses it to cut the load time
        of a large sheet substantially.  A read-only workbook must not be
        written back; the write helpers raise :class:`FillError` instead.
        """
        if not os.path.exists(path):
            raise EngineError(f"文件不存在：{path}")
        self.path = os.path.abspath(path)
        self._read_only = bool(read_only)
        # ``keep_vba`` is only meaningful when the workbook is saved again, and
        # openpyxl does not accept it for a read-only (streaming) workbook.
        # ``.xltm`` is a macro-enabled *template*; treating it like a plain
        # template would silently drop its vbaProject on save.
        macro_enabled = self.path.lower().endswith((".xlsm", ".xltm"))
        keep = (keep_vba or macro_enabled) and not self._read_only
        try:
            self._wb = load_workbook(
                self.path,
                data_only=bool(data_only),
                read_only=self._read_only,
                keep_vba=keep,
            )
        except Exception as exc:  # noqa: BLE001 - corrupt / unsupported workbook
            raise EngineError(f"无法打开表格文件：{exc}") from exc
        self._opened_signature = self._file_signature(self.path)
        self._active = self._wb.active.title if self._wb.active else ""

    def close(self) -> None:
        if self._wb is not None:
            # openpyxl keeps a separate ZipFile for vbaProject.bin; closing the
            # workbook leaves it pointing at an already-closed stream, which
            # makes ``ZipFile.__del__`` raise an ignored ValueError at exit.
            vba_archive = getattr(self._wb, "vba_archive", None)
            try:
                self._wb.close()
            except Exception:  # noqa: BLE001 - cleanup must not mask the real error
                pass
            if vba_archive is not None:
                try:
                    vba_archive.close()
                except Exception:  # noqa: BLE001 - upstream cleanup detail
                    pass
            self._wb = None

    def _require_writable(self) -> None:
        if self._read_only:
            raise FillError("以只读方式打开的工作簿不能写入。")

    def save(self, path: str | None = None, backup: bool = True,
             warnings: list[str] | None = None) -> str:
        if self._wb is None:
            raise FillError("工作簿尚未打开。")
        self._require_writable()
        target = os.path.abspath(path or self.path)
        with target_save_lock(target):
            if target == self.path and self._opened_signature is not None:
                current = self._file_signature(target)
                if current is not None and current != self._opened_signature:
                    # Another task / Excel / WPS wrote the file while we were
                    # filling it.  Saving now would silently discard that change.
                    raise FillError(
                        f"目标文件在填写期间已被其他程序或任务修改，为避免覆盖已停止保存：{target}\n"
                        "请关闭占用该文件的程序后重新执行。")
            ensure_parent(target)
            save_with_backup(target, lambda tmp: self._wb.save(tmp),
                             backup=backup, warnings=warnings)
            self.path = target
            self._opened_signature = self._file_signature(target)
        return target

    # -- inspection --------------------------------------------------------
    def sheets(self) -> list[str]:
        return list(self._wb.sheetnames)

    def active(self) -> str:
        return self._active

    def set_active(self, name: str) -> None:
        real = self.sheet_name(name)
        self._wb.active = self._wb.index(self._wb[real])
        self._active = real

    def _ws(self, sheet: str) -> Worksheet:
        ws = self._wb[self.sheet_name(sheet)]
        if not hasattr(ws, "iter_rows"):
            # Chart sheets (and other non-cell sheets) have no max_row /
            # iter_rows; accessing them used to raise a bare AttributeError.
            raise EngineError(
                f"工作表「{self.sheet_name(sheet)}」不是可读写的数据表（可能是图表页）。")
        return ws

    def worksheet(self, sheet: str = "") -> Worksheet:
        return self._ws(sheet)

    def dims(self, sheet: str = "") -> tuple[int, int]:
        ws = self._ws(sheet)
        rows, cols = ws.max_row, ws.max_column
        if not rows or not cols:
            # A read-only sheet whose <dimension> is missing reports None; ask
            # openpyxl to compute it instead of returning a bogus 0.
            bounds = _dimension_bounds(ws)
            rows, cols = (bounds[3], bounds[2]) if bounds else (1, 1)
        return int(rows), int(cols)

    def used_range(self, sheet: str = "") -> tuple[int, int, int, int]:
        ws = self._ws(sheet)
        if not ws.max_row or not ws.max_column:
            bounds = _dimension_bounds(ws)
            if bounds:
                min_col, min_row, max_col, max_row = bounds
                return min_row, min_col, max_row, max_col
            return 1, 1, 1, 1
        return ws.min_row, ws.min_column, ws.max_row, ws.max_column

    def cell_value(self, sheet: str, coord: str) -> object:
        ws = self._ws(sheet)
        _validate_coord(coord)
        return ws[coord].value

    def cell_exists(self, sheet: str, coord: str) -> bool:
        ws = self._ws(sheet)
        if not _COORD_RE.match(coord or ""):
            return False
        value = ws[coord].value
        return value is not None and str(value).strip() != ""

    def read_block(self, sheet: str, min_row: int, min_col: int,
                   max_row: int, max_col: int) -> list[list[object]]:
        ws = self._ws(sheet)
        if int(min_row) > int(max_row) or int(min_col) > int(max_col):
            return []
        return [list(row) for row in ws.iter_rows(
            min_row=max(1, int(min_row)), max_row=int(max_row),
            min_col=max(1, int(min_col)), max_col=int(max_col),
            values_only=True)]

    def header_map(self, sheet: str, row: int = 1) -> dict[str, str]:
        # Read the header row in one bulk call: ``ws.cell(...)`` per column
        # re-parses the coordinate each time and is unavailable on a
        # read-only worksheet.
        _, max_column = self.dims(sheet)
        header_row = self.read_block(sheet, row, 1, row, max_column)
        mapping: dict[str, str] = {}
        for col, value in enumerate(header_row[0] if header_row else [], start=1):
            if value is None or str(value).strip() == "":
                continue
            # First occurrence wins, matching ``_normalised_fields`` and the COM
            # engine: a duplicate header is ambiguous, and silently jumping to
            # the last column makes the written data impossible to predict.
            mapping.setdefault(norm_header(value), get_column_letter(col))
        return mapping

    # -- writing -----------------------------------------------------------
    def write_value(self, sheet: str, coord: str, value: object) -> None:
        self._require_writable()
        ws = self._ws(sheet)
        _validate_coord(coord)
        _set_cell_value(ws[coord], value)

    def write_block(self, sheet: str, start_row: int, start_col: int,
                    rows: Iterable[Sequence[object]]) -> int:
        """Write a rectangular block from *start_row*/*start_col*.

        Resolves the worksheet once and uses ``ws.cell(row=, column=)`` so the
        hot path avoids re-parsing a coordinate string for every cell – several
        times faster than repeated :meth:`write_value` calls on large blocks.
        Returns the number of rows written.
        """
        self._require_writable()
        ws = self._ws(sheet)
        written = 0
        for row_offset, values in enumerate(rows):
            values = list(values)
            target_row = int(start_row) + row_offset
            if not 1 <= target_row <= _MAX_ROW:
                raise FillError(f"写入行超出 Excel 范围：第 {target_row} 行")
            if int(start_col) < 1 or int(start_col) + len(values) - 1 > _MAX_COLUMN:
                raise FillError(f"写入列超出 Excel 范围：起始列 {start_col}")
            for col_offset, value in enumerate(values):
                _set_cell_value(
                    ws.cell(row=target_row,
                            column=int(start_col) + col_offset), value)
            written += 1
        return written

    def write_cells(self, sheet: str, cells: Iterable[tuple[int, int, object]]) -> int:
        """Write ``(row, column, value)`` triples resolving the worksheet once."""
        self._require_writable()
        ws = self._ws(sheet)
        written = 0
        for row, column, value in cells:
            row, column = int(row), int(column)
            if not (1 <= row <= _MAX_ROW and 1 <= column <= _MAX_COLUMN):
                raise FillError(f"单元格超出 Excel 范围：第 {row} 行第 {column} 列")
            _set_cell_value(ws.cell(row=row, column=column), value)
            written += 1
        return written

    def write_row(self, sheet: str, row: int, values: Sequence[object]) -> None:
        self._require_writable()
        ws = self._ws(sheet)
        if not 1 <= int(row) <= _MAX_ROW:
            raise FillError(f"写入行超出 Excel 范围：第 {row} 行")
        if len(values) > _MAX_COLUMN:
            raise FillError(f"一行数据超过 Excel 列上限（{_MAX_COLUMN} 列）")
        for offset, value in enumerate(values, start=1):
            _set_cell_value(ws.cell(row=int(row), column=offset), value)

    def write_rows(self, sheet: str, start_row: int, rows: Iterable[Sequence[object]]) -> int:
        # Resolve the worksheet once: ``write_row`` would look it up again for
        # every row, which is pure overhead on large tables.
        self._require_writable()
        ws = self._ws(sheet)
        written = 0
        for row_offset, row_values in enumerate(rows):
            target_row = int(start_row) + row_offset
            if not 1 <= target_row <= _MAX_ROW:
                raise FillError(f"写入行超出 Excel 范围：第 {target_row} 行")
            if len(row_values) > _MAX_COLUMN:
                raise FillError(f"一行数据超过 Excel 列上限（{_MAX_COLUMN} 列）")
            for col_offset, value in enumerate(row_values, start=1):
                _set_cell_value(
                    ws.cell(row=target_row, column=col_offset), value)
            written += 1
        return written

    def append_rows(self, sheet: str, rows: Iterable[Sequence[object]]) -> int:
        max_row, max_column = self.dims(sheet)
        ws = self._ws(sheet)
        start = max_row + 1
        # max_row is unreliable for empty sheets; normalise to 1 when blank.
        if max_row <= 1 and all(
            ws.cell(row=1, column=c).value in (None, "") for c in range(1, max_column + 1)
        ):
            start = 1
        return self.write_rows(sheet, start, rows)


# ---------------------------------------------------------------------------
# COM implementation (live Excel / WPS)
# ---------------------------------------------------------------------------

class ExcelComEngine(SpreadsheetEngine):
    name = "com"

    def __init__(self, progid: str | None = None) -> None:
        self.progid = progid or excel_progid()
        if not self.progid:
            raise EngineError("未检测到已安装的 Excel / WPS 表格程序，无法使用 COM 引擎。")
        self.path = ""
        self._app = None
        self._wb = None
        self._visible = False
        self._com_initialized = False

    def open(self, path: str, keep_vba: bool = False) -> None:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore

        if not os.path.exists(path):
            raise EngineError(f"文件不存在：{path}")
        pythoncom.CoInitialize()
        self._com_initialized = True
        try:
            # DispatchEx creates a private instance, so Quit() will never close
            # a workbook the user has open in their own Excel/WPS window.
            self._app = win32com.client.DispatchEx(self.progid)
            try:
                self._app.Visible = False
                self._app.DisplayAlerts = False
            except Exception:
                pass
            # Must be set *before* Workbooks.Open: a macro-enabled file can run
            # Auto_Open / Workbook_Open handlers while it is being opened, so
            # disabling them afterwards is too late.
            try:
                self._app.AutomationSecurity = _MSO_AUTOMATION_SECURITY_FORCE_DISABLE
            except Exception:
                # WPS / older Excel builds may not expose AutomationSecurity.
                pass
            self.path = os.path.abspath(path)
            try:
                self._wb = self._app.Workbooks.Open(
                    Filename=self.path, UpdateLinks=0, AddToMru=False)
            except TypeError:
                # Some WPS versions reject named arguments.
                self._wb = self._app.Workbooks.Open(self.path)
            self._visible = False
        except Exception:
            self.close()
            raise

    def close(self) -> None:
        try:
            if self._wb is not None:
                try:
                    self._wb.Close(SaveChanges=False)
                except Exception:
                    pass
                self._wb = None
            if self._app is not None:
                try:
                    self._app.Quit()
                except Exception:
                    pass
                self._app = None
        finally:
            if self._com_initialized:
                try:
                    import pythoncom  # type: ignore

                    pythoncom.CoUninitialize()
                except Exception:
                    pass
                self._com_initialized = False

    def save(self, path: str | None = None, backup: bool = True,
             warnings: list[str] | None = None) -> str:
        if self._wb is None:
            raise FillError("工作簿尚未打开。")
        target = os.path.abspath(path or self.path)
        ensure_parent(target)
        if backup and os.path.isfile(target):
            try:
                backup_file(target)
            except OSError as exc:
                # Same contract as the direct engine: a failed backup is a
                # warning, not a reason to lose the user's edit.
                message = f"无法创建备份文件（{exc}），已跳过备份继续保存。"
                if warnings is not None:
                    warnings.append(message)
        file_format = _FILE_FORMATS.get(os.path.splitext(target)[1].lower())
        try:
            if file_format:
                try:
                    self._wb.SaveAs(Filename=target, FileFormat=file_format)
                except TypeError:
                    # Older WPS builds reject named arguments.
                    self._wb.SaveAs(target, file_format)
            else:
                self._wb.SaveAs(target)
        except Exception as exc:
            raise FillError(f"保存文件失败：{exc}") from exc
        self.path = target
        return target

    def sheets(self) -> list[str]:
        return [s.Name for s in self._wb.Worksheets]

    def active(self) -> str:
        return self._wb.ActiveSheet.Name

    def set_active(self, name: str) -> None:
        self._wb.Worksheets(self.sheet_name(name)).Activate()

    def _ws(self, sheet: str):
        return self._wb.Worksheets(self.sheet_name(sheet))

    def worksheet(self, sheet: str = ""):
        return self._ws(sheet)

    def dims(self, sheet: str = "") -> tuple[int, int]:
        ws = self._ws(sheet)
        rng = ws.UsedRange
        return int(rng.Rows.Count), int(rng.Columns.Count)

    def used_range(self, sheet: str = "") -> tuple[int, int, int, int]:
        ws = self._ws(sheet)
        rng = ws.UsedRange
        return int(rng.Row), int(rng.Column), int(rng.Row + rng.Rows.Count - 1), int(rng.Column + rng.Columns.Count - 1)

    def cell_value(self, sheet: str, coord: str) -> object:
        return self._ws(sheet).Range(coord).Value

    def cell_exists(self, sheet: str, coord: str) -> bool:
        value = self._ws(sheet).Range(coord).Value
        return value is not None and str(value).strip() != ""

    def header_map(self, sheet: str, row: int = 1) -> dict[str, str]:
        ws = self._ws(sheet)
        mapping: dict[str, str] = {}
        for col in range(1, self.dims(sheet)[1] + 1):
            value = ws.Cells(row, col).Value
            if value is None or str(value).strip() == "":
                continue
            mapping.setdefault(norm_header(value), col)
        from openpyxl.utils import get_column_letter  # noqa: WPS433

        return {k: get_column_letter(v) for k, v in mapping.items()}

    def write_value(self, sheet: str, coord: str, value: object) -> None:
        _validate_coord(coord)
        _set_com_value(self._ws(sheet).Range(coord), value)

    def write_row(self, sheet: str, row: int, values: Sequence[object]) -> None:
        ws = self._ws(sheet)
        for offset, value in enumerate(values, start=1):
            _set_com_value(ws.Cells(row, offset), value)

    def write_rows(self, sheet: str, start_row: int, rows: Iterable[Sequence[object]]) -> int:
        # A COM worksheet lookup costs a round trip; resolve it once instead of
        # once per row (``write_row`` did that).
        ws = self._ws(sheet)
        written = 0
        for row_offset, row_values in enumerate(rows):
            for col_offset, value in enumerate(row_values, start=1):
                _set_com_value(
                    ws.Cells(start_row + row_offset, col_offset), value)
            written += 1
        return written

    def append_rows(self, sheet: str, rows: Iterable[Sequence[object]]) -> int:
        ws = self._ws(sheet)
        start = ws.Cells(ws.UsedRange.Row + ws.UsedRange.Rows.Count, 1).Row
        return self.write_rows(sheet, start, rows)


# ---------------------------------------------------------------------------
# Factory
# ---------------------------------------------------------------------------

def get_spreadsheet_engine(prefer: str = "auto") -> SpreadsheetEngine:
    """Create an engine.

    ``prefer`` is ``auto`` (COM when available, else openpyxl), ``direct`` or
    ``com``.
    """
    if prefer in ("auto", "com"):
        progid = excel_progid()
        if progid:
            try:
                return ExcelComEngine(progid)
            except Exception as exc:
                if prefer == "com":
                    raise EngineError(f"COM 引擎启动失败：{exc}") from exc
    try:
        return OpenpyxlEngine()
    except Exception as exc:
        if prefer == "direct":
            raise
        raise EngineError(f"直接读写引擎不可用：{exc}") from exc


def open_for_reading(path: str) -> SpreadsheetEngine:
    """Open *path* for inspection only, using the fastest available path.

    Source tables are never written back, so this uses openpyxl's streaming
    read-only mode: it does not materialise a ``Cell`` object per coordinate,
    which is what dominates the load time of a large sheet.  The caller must
    still call :meth:`SpreadsheetEngine.close` — read-only workbooks keep the
    file handle open until then.
    """
    engine = OpenpyxlEngine()
    engine.open(path, read_only=True)
    return engine


def ensure_parent(path: str) -> None:
    parent = os.path.dirname(os.path.abspath(path))
    if parent and not os.path.isdir(parent):
        try:
            os.makedirs(parent, exist_ok=True)
        except OSError as exc:
            # A raw OSError here would surface as a traceback in the GUI when
            # the output path points inside a file / an unwritable folder.
            raise FillError(f"无法创建输出目录：{parent}（{exc}）") from exc


# One lock per target so two fill threads cannot pass the "file unchanged"
# check together and then overwrite each other's result.
_SAVE_LOCKS: dict[str, threading.Lock] = {}
_SAVE_LOCKS_GUARD = threading.Lock()


def target_save_lock(path: str) -> threading.Lock:
    key = os.path.normcase(os.path.abspath(path))
    with _SAVE_LOCKS_GUARD:
        return _SAVE_LOCKS.setdefault(key, threading.Lock())
