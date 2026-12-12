"""Build a preview of what a fill run would write, without touching disk.

The GUI calls one of the ``build_*_preview`` functions, shows the rows and
validation issues, and only then lets the user start the real run.
"""

from __future__ import annotations

import os
from dataclasses import dataclass, field

from . import pdf_io
from .errors import AppError, CancelledError
from .filler import (default_plan, entries_for_target, merge_sources,
                     preview_image, raise_if_cancelled, row_writer_from_plan,
                     split_anchor, text_to_records)
from .mapping import duplicate_headers, extract_ocr_fields
from .ocr import OcrEngine, get_ocr_engine
from .utils import clean_text, norm_header
from .validation import (ValidationResult, validate_cross_request,
                         validate_field_plan, validate_image_request,
                         validate_text_request)

MAX_PREVIEW_ROWS = 200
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
    from openpyxl.utils import get_column_letter

    from .spreadsheet import open_for_reading

    engine = open_for_reading(path)
    try:
        target = engine.sheet_name(sheet)
        _, max_col = engine.dims(target)
        row = engine.read_block(target, header_row, 1, header_row, max_col)
        display: list[str] = []
        header_map: dict[str, str] = {}
        for col, raw in enumerate(row[0] if row else [], start=1):
            value = clean_text(raw)
            display.append(value or f"列{col}")
            if raw is not None and str(raw).strip():
                # First occurrence wins, exactly like the write engine.
                header_map.setdefault(norm_header(raw), get_column_letter(col))
        return display, header_map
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


def _trim(result: PreviewResult) -> PreviewResult:
    if not result.total_rows:
        result.total_rows = len(result.rows)
    if len(result.rows) > MAX_PREVIEW_ROWS:
        result.rows = result.rows[:MAX_PREVIEW_ROWS]
    if result.total_rows > len(result.rows):
        result.truncated = True
        result.details.append(
            f"仅显示前 {len(result.rows)} 行，执行时会处理全部 {result.total_rows} 行。")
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
    temp_dir = ""
    try:
        paths, temp_dir = pdf_io.expand_image_inputs(
            selected, max_pdf_pages=MAX_PREVIEW_PDF_PAGES)
        if not paths:
            result.issues.warning("没有可预览的图片或 PDF 页面。")
            return result
        cursor = 1
        if request.mode == "fields":
            build_row = row_writer_from_plan(request.column_plan, header_map, len(header_map))
        else:
            _, anchor_col = split_anchor((request.anchor or "A1").strip())
            offset = anchor_col - 1
        for path in paths:
            raise_if_cancelled(should_stop)
            name = os.path.basename(path)
            if request.mode == "fields":
                ocr_result = engine.recognize(path)
                fields = extract_ocr_fields(ocr_result.text, request.extraction_rules)
                if not any(clean_text(value) for value in fields.values()):
                    result.issues.warning(
                        f"{name}：未识别到可填写的字段内容，已跳过。")
                    continue
                row = build_row(fields)
                if not any(clean_text(value) for value in row):
                    result.issues.warning(f"{name}：字段未映射到目标列，已跳过。")
                    continue
                result.rows.append([clean_text(v) for v in row])
                result.details.append(f"第{cursor}行 ← {name}")
            else:
                data = preview_image(path, ocr_engine=engine, engine_pref=engine_pref)
                matrix = data.get("matrix") or []
                if not matrix:
                    result.issues.warning(f"{name}：未识别到表格内容。")
                    continue
                for row in matrix:
                    trimmed = [clean_text(v) for v in row]
                    if not any(trimmed):
                        continue
                    values = [""] * offset + trimmed if offset else trimmed
                    result.rows.append([clean_text(v) for v in values])
                result.details.append(f"{name}：识别 {len(matrix)} 行")
            cursor += 1
    except CancelledError:
        raise
    except AppError as exc:
        result.issues.error(str(exc))
    finally:
        pdf_io.cleanup_temp_dir(temp_dir)

    width = max((len(row) for row in result.rows), default=0)
    width = max(width, len(display), 1)
    result.headers = _make_headers(display, width)
    result.rows = [row + [""] * (width - len(row)) for row in result.rows]
    result.summary = (
        f"共 {len(request.images)} 个输入；预览前 {len(selected)} 个"
        f"（PDF 最多 {MAX_PREVIEW_PDF_PAGES} 页），预计写入 {len(result.rows)} 行。")
    if len(request.images) > MAX_PREVIEW_IMAGES:
        result.details.append(
            f"为加快预览，只识别了前 {MAX_PREVIEW_IMAGES} 个输入；执行时会处理全部。")
    result.output_path = request.output_path or request.target_path
    return _trim(result)


# ---------------------------------------------------------------------------
# Feature 2: text
# ---------------------------------------------------------------------------

def build_text_preview(request, should_stop=None) -> PreviewResult:
    result = PreviewResult(title="文字填表 · 预览")
    try:
        records = text_to_records(request)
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

    result.issues.extend(validate_text_request(request, records, header_map))
    if not result.ok:
        return result
    plan = request.column_plan or default_plan(records, header_map)
    width = max(len(header_map), len(plan), 1)
    total = 0
    # Resolve the plan once instead of once per row.
    build_row = row_writer_from_plan(plan, header_map, width)
    for index, record in enumerate(records):
        if index % 200 == 0:
            raise_if_cancelled(should_stop)
        try:
            row = build_row(record)
        except AppError as exc:
            result.issues.error(str(exc))
            break
        if not any(clean_text(value) for value in row):
            # Execution skips blank rows; the preview must not count them as
            # rows that will be written.  Mapping defaults still count.
            continue
        total += 1
        # Keep validating every row, but only retain what the preview shows:
        # a 50k-row CSV must not build 50k preview rows in memory.
        if len(result.rows) < MAX_PREVIEW_ROWS:
            result.rows.append([clean_text(v) for v in row])
    result.total_rows = total
    width = max(len(display), max((len(row) for row in result.rows), default=width))
    result.headers = _make_headers(display, width)
    result.rows = [row + [""] * (width - len(row)) for row in result.rows]
    result.summary = f"源数据 {len(records)} 行，目标 {len(plan)} 列，将追加/写入到 "
    result.summary += os.path.basename(request.target_path or "（未选择）")
    result.output_path = request.output_path or request.target_path
    return _trim(result)


# ---------------------------------------------------------------------------
# Feature 3: cross-file
# ---------------------------------------------------------------------------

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

    records = sources.as_records()
    for message in sources.warnings:
        result.issues.warning(message)
    result.issues.extend(validate_cross_request(request, sources.headers, records))
    result.headers = list(sources.headers)
    # Only materialise the rows the dialog can show.
    result.rows = _string_rows(
        [list(row) for row in sources.rows[:MAX_PREVIEW_ROWS]])
    result.total_rows = len(records)

    details: list[str] = []
    for target in request.target_paths:
        entries = entries_for_target(request.mappings, target)
        if not entries:
            continue
        lower = target.lower()
        if lower.endswith((".docx", ".docm", ".pptx", ".pptm")):
            copies = len(records) if request.batch_by_row else 1
            details.append(
                f"{os.path.basename(target)}：{len(entries)} 条映射，生成 {copies} 份。")
        else:
            details.append(
                f"{os.path.basename(target)}：{len(entries)} 条映射 × {len(records)} 行。")
    result.details = details
    result.summary = (f"源 {len(records)} 行 / {len(sources.headers)} 列，"
                      f"目标 {len(request.target_paths)} 个文件。")
    result.output_path = request.output_dir
    return _trim(result)
