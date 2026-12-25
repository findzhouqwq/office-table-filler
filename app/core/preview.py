"""Build a preview of what a fill run would write, without touching disk.

The GUI calls one of the ``build_*_preview`` functions, shows the rows and
validation issues, and only then lets the user start the real run.
"""

from __future__ import annotations

import os
from contextlib import closing
from dataclasses import dataclass, field

from . import pdf_io
from .data_io import TableData
from .errors import AppError, CancelledError, raise_if_cancelled
from .filler import (cell_writer_from_plan, default_plan, display_row, mapping_value,
                     merge_sources, preview_image, resolve_mapping_sources,
                     split_anchor, text_rows, text_to_records)
from .models import MappingEntry
from .spreadsheet import clean_cell_text, column_map
from .targets import entries_for_target
from .mapping import duplicate_headers, extract_ocr_fields
from .ocr import OcrEngine, get_ocr_engine
from .utils import clean_text
from .validation import (ValidationResult, validate_cross_request,
                         validate_field_plan, validate_image_request,
                         validate_text_request)

MAX_PREVIEW_ROWS = 200
MAX_PREVIEW_CELLS = 40000
MAX_PREVIEW_IMAGES = 5
MAX_PREVIEW_PDF_PAGES = 3


@dataclass
class PreviewResult:
    title: str = ""
    headers: list[str] = field(default_factory=list)
    rows: list[list[str]] = field(default_factory=list)
    issues: ValidationResult = field(default_factory=ValidationResult)
    summary: str = ""
    details: list[str] = field(default_factory=list)
    output_path: str = ""
    total_rows: int = 0
    truncated: bool = False

    @property
    def ok(self) -> bool:
        return self.issues.ok

    def to_text(self) -> str:
        lines = [self.summary] if self.summary else []
        lines.append(f"待写入行数：{self.total_rows}")
        if self.details:
            lines.extend(self.details)
        lines.append("")
        lines.append(self.issues.to_text())
        return "\n".join(lines)


def _target_info(path: str, sheet: str, header_row: int) -> tuple[list[str], dict[str, str]]:
    """Return display headers and a normalised header -> column-letter map."""
    from .spreadsheet import open_for_reading

    engine = open_for_reading(path)
    try:
        target = engine.sheet_name(sheet)
        row = engine.read_header(target, header_row)
        display = [clean_text(raw) or f"列{col}" for col, raw in enumerate(row, start=1)]
        return display, column_map(row)
    finally:
        engine.close()


def _make_headers(display: list[str], width: int) -> list[str]:
    headers = list(display[:width])
    for index in range(len(headers) + 1, width + 1):
        headers.append(f"列{index}")
    return headers


def _warn_duplicate_target(result: PreviewResult, display: list[str]) -> None:
    duplicated = duplicate_headers(display)
    if duplicated:
        result.issues.warning(
            f"目标表头重复：{'、'.join(duplicated)}。"
            "按表头名映射时只会写入第一列，请改用列字母或先修改表头。")


def _string_rows(rows: list[list[object]]) -> list[list[str]]:
    return [[clean_text(value) for value in row] for row in rows]


def preview_row_limit(width: int) -> int:
    """Bound work in QTableWidget, including very wide sheets."""
    return max(1, min(MAX_PREVIEW_ROWS, MAX_PREVIEW_CELLS // max(1, width)))


def prepare_source_preview(table: TableData, *, all_records: bool,
                           should_stop=None) -> tuple[TableData, list[dict], int]:
    """Prepare the small UI sample in the loader thread.

    Text fill needs the source records for execution. Cross-file fill reloads
    its sources at execution time and only needs to keep the visible sample.
    """
    total = len(table)
    sample = TableData(table.headers, table.rows[:preview_row_limit(len(table.headers))],
                       table.source, table.warnings)
    records = (table if all_records else sample).as_records(should_stop=should_stop)
    sample.headers = table.record_keys()
    return sample, records, total


def _add_cells(result: PreviewResult, cells: list[tuple[int, str]]) -> None:
    # Validate all values, including those beyond the visible sample.
    cells = [(col, clean_cell_text(value)) for col, value in cells]
    result.total_rows += 1
    width = max((col for col, _ in cells), default=1)
    if len(result.headers) < width:
        result.headers = _make_headers(result.headers, width)
    if len(result.rows) < preview_row_limit(len(result.headers)):
        result.rows.append(display_row(cells, len(result.headers)))


def _finish_rows(result: PreviewResult) -> PreviewResult:
    _trim(result)
    for row in result.rows:
        row.extend([""] * (len(result.headers) - len(row)))
    return result


def _trim(result: PreviewResult) -> PreviewResult:
    if not result.total_rows:
        result.total_rows = len(result.rows)
    limit = preview_row_limit(len(result.headers))
    del result.rows[limit:]
    if result.total_rows > len(result.rows):
        result.truncated = True
        result.details.append(
            f"预览共 {result.total_rows} 行，表格仅显示前 {len(result.rows)} 行。")
    return result


# ---------------------------------------------------------------------------
# Feature 1: image / PDF OCR
# ---------------------------------------------------------------------------

def build_image_preview(request, ocr_engine: OcrEngine | None = None,
                        should_stop=None) -> PreviewResult:
    result = PreviewResult(title="图片识别填表 · 预览")
    result.issues.extend(validate_image_request(request))
    if not result.issues.ok:
        return result

    try:
        display, header_map = _target_info(request.target_path, request.sheet,
                                           max(1, request.header_row))
    except AppError as exc:
        result.issues.error(str(exc))
        return result
    _warn_duplicate_target(result, display)
    result.headers = display

    if request.mode == "fields" and request.column_plan:
        result.issues.extend(validate_field_plan(request.column_plan, header_map))
        if not result.ok:
            return result

    engine_pref = request.ocr_engine or "auto"
    try:
        engine = ocr_engine or get_ocr_engine(engine_pref)
    except AppError as exc:
        result.issues.error(str(exc))
        return result

    selected = list(request.images[:MAX_PREVIEW_IMAGES])
    try:
        anchor_row, anchor_col = split_anchor((request.anchor or "A1").strip())
        if request.mode == "fields":
            build_cells = cell_writer_from_plan(request.column_plan, header_map)
        inputs = pdf_io.iter_image_inputs(selected, MAX_PREVIEW_PDF_PAGES, should_stop)
        with closing(inputs) as pages:
            for path, _, name in pages:
                raise_if_cancelled(should_stop)
                if request.mode == "fields":
                    ocr_result = engine.recognize(path)
                    raise_if_cancelled(should_stop)
                    fields = extract_ocr_fields(ocr_result.text, request.extraction_rules)
                    cells = build_cells(fields)
                    if not any(value.strip() for _, value in cells):
                        result.issues.warning(f"{name}：未识别到可填写的字段内容，已跳过。")
                        continue
                    _add_cells(result, cells)
                    result.details.append(f"第{result.total_rows}条 ← {name}")
                else:
                    data = preview_image(path, ocr_engine=engine, should_stop=should_stop)
                    before = result.total_rows
                    for row in data["matrix"]:
                        trimmed = [clean_text(clean_cell_text(v)) for v in row]
                        if not any(trimmed):
                            continue
                        width = anchor_col - 1 + len(trimmed)
                        if width > 16384:
                            result.issues.error(f"{name}：写入内容超出 Excel 列上限。")
                            return _finish_rows(result)
                        result.total_rows += 1
                        if len(result.headers) < width:
                            result.headers = _make_headers(result.headers, width)
                        if len(result.rows) < preview_row_limit(len(result.headers)):
                            result.rows.append([""] * (anchor_col - 1) + trimmed)
                    if result.total_rows == before:
                        result.issues.warning(f"{name}：未识别到表格内容。")
                    else:
                        result.details.append(f"{name}：识别 {result.total_rows - before} 行")
        if anchor_row + result.total_rows - 1 > 1048576:
            result.issues.error("写入内容超出 Excel 行上限。")
    except CancelledError:
        raise
    except AppError as exc:
        result.issues.error(str(exc))

    result.summary = (
        f"共 {len(request.images)} 个输入，预览前 {len(selected)} 个"
        f"（每份 PDF 最多 {MAX_PREVIEW_PDF_PAGES} 页），样本可写入 {result.total_rows} 行。")
    if len(request.images) > MAX_PREVIEW_IMAGES or any(pdf_io.is_pdf(p) for p in selected):
        result.details.append("执行时会处理所有输入和全部 PDF 页面。")
    result.output_path = request.output_path or request.target_path
    return _finish_rows(result)


# ---------------------------------------------------------------------------
# Feature 2: text
# ---------------------------------------------------------------------------

def build_text_preview(request, should_stop=None) -> PreviewResult:
    result = PreviewResult(title="文字填表 · 预览")
    try:
        records = text_to_records(request, should_stop)
    except CancelledError:
        raise
    except AppError as exc:
        result.issues.error(str(exc))
        return result

    try:
        display, header_map = _target_info(request.target_path, request.sheet,
                                           max(1, request.header_row))
    except AppError as exc:
        result.issues.error(str(exc))
        return result
    _warn_duplicate_target(result, display)
    result.headers = display

    result.issues.extend(validate_text_request(request, records, header_map, should_stop))
    if not result.ok:
        return result
    plan = request.column_plan or default_plan(records, header_map)
    try:
        for index, cells in text_rows(records, plan, header_map, should_stop):
            try:
                _add_cells(result, cells)
            except AppError as exc:
                result.issues.error(str(exc), f"第{index}行")
                return _finish_rows(result)
    except CancelledError:
        raise
    except AppError as exc:
        result.issues.error(str(exc))
        return _finish_rows(result)
    skipped = len(records) - result.total_rows
    first_row = 1 if request.clear_sheet else request.header_row + 1
    if not request.append and first_row + result.total_rows - 1 > 1048576:
        result.issues.error("写入内容超出 Excel 行上限。")
    if skipped:
        result.issues.warning(f"有 {skipped} 行映射后内容为空，执行时会跳过。")
    result.summary = (f"源数据 {len(records)} 行，将写入 {result.total_rows} 行到 "
                      f"{os.path.basename(request.target_path)}。")
    result.output_path = request.output_path or request.target_path
    return _finish_rows(result)


# ---------------------------------------------------------------------------
# Feature 3: cross-file
# ---------------------------------------------------------------------------

def _check_excel_values(entries: list[MappingEntry], records: list[dict],
                        issues: ValidationResult, should_stop) -> None:
    """Check the values Excel will receive, including rows outside the preview."""
    if not entries or not records:
        return
    whole_table = any(entry.target.kind == "xlsx_rows" for entry in entries)
    cells = [entry for entry in entries if entry.target.kind == "xlsx_cell"]
    cells = resolve_mapping_sources(cells, records[0])
    for index, record in enumerate(records, start=1):
        if (index - 1) % 200 == 0:
            raise_if_cancelled(should_stop)
        try:
            if whole_table:
                for name, value in record.items():
                    clean_cell_text(value)
            for entry in cells:
                name = entry.source
                clean_cell_text(mapping_value(entry, record))
        except AppError as exc:
            issues.error(str(exc), f"第{index}行 · {name}")
            return


def build_cross_preview(request, should_stop=None) -> PreviewResult:
    result = PreviewResult(title="跨文件填表 · 预览")
    try:
        sources = merge_sources(request.source_paths, request.source_sheet,
                                 max(1, request.source_header_row),
                                 should_stop=should_stop)
    except CancelledError:
        raise
    except AppError as exc:
        result.issues.error(str(exc))
        return result

    records = sources.as_records(should_stop=should_stop)
    for message in sources.warnings:
        result.issues.warning(message)
    result.headers = sources.record_keys()
    result.issues.extend(validate_cross_request(request, result.headers, records, should_stop))
    limit = preview_row_limit(len(result.headers))
    result.rows = _string_rows(sources.rows[:limit])
    result.total_rows = len(records)

    details: list[str] = []
    excel_entries = {}
    for target in request.target_paths:
        raise_if_cancelled(should_stop)
        entries = entries_for_target(request.mappings, target)
        if not entries:
            continue
        lower = target.lower()
        if lower.endswith((".docx", ".docm", ".pptx", ".pptm")):
            copies = len(records) if request.batch_by_row else 1
            details.append(
                f"{os.path.basename(target)}：{len(entries)} 条映射，生成 {copies} 份。")
        else:
            # A shared mapping needs checking only once across all templates.
            for entry in entries:
                key = (entry.target.kind, entry.source, entry.transform, entry.default)
                excel_entries[key] = entry
            details.append(
                f"{os.path.basename(target)}：{len(entries)} 条映射 × {len(records)} 行。")
    if result.ok:
        _check_excel_values(list(excel_entries.values()), records, result.issues, should_stop)
    result.details = details
    result.summary = (f"源 {len(records)} 行 / {len(sources.headers)} 列，"
                      f"目标 {len(request.target_paths)} 个文件。")
    result.output_path = request.output_dir
    if not result.output_path and request.target_paths:
        result.output_path = os.path.dirname(os.path.abspath(request.target_paths[0]))
    return _trim(result)
