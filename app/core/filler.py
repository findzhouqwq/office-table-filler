"""High-level fill operations for the three features.

* :func:`fill_from_images`  — image OCR batch fill into a spreadsheet
* :func:`fill_from_text`    — text / records fill into a spreadsheet or table
* :func:`fill_cross_files`  — read one or more sources and write one or more targets
"""

from __future__ import annotations

import os
import re
from contextlib import closing
from dataclasses import dataclass, field, replace

from .errors import (AppError, CancelledError, DataError, FillError,
                     MappingError, raise_if_cancelled)
from .models import (ExtractionRule, FillReport,
                     FillRecord, FieldMapping, MappingEntry)
from .ocr import OcrEngine, get_ocr_engine
from .spreadsheet import OpenpyxlEngine, column_map, get_spreadsheet_engine
from .table_detect import build_grid_from_ocr, cluster_words_to_grid
from .utils import apply_transform, clean_text, norm_header
from .mapping import (duplicate_headers, extract_fields, extract_ocr_fields,
                      parse_labeled_lines, resolve_column)
from .field_detect import avoid_merged_rows, last_data_row
from .data_io import TableData, load_table
from . import pdf_io
from .safeio import save_with_backup
from .targets import entries_for_target


# ---------------------------------------------------------------------------
# Requests
# ---------------------------------------------------------------------------

@dataclass
class ImageFillRequest:
    images: list[str] = field(default_factory=list)
    target_path: str = ""
    output_path: str = ""
    sheet: str = ""
    mode: str = "grid"                 # grid | fields
    anchor: str = "A1"
    append: bool = True
    clear_sheet: bool = False
    header_row: int = 1
    ocr_engine: str = "auto"
    extraction_rules: list[ExtractionRule] = field(default_factory=list)
    column_plan: list[FieldMapping] = field(default_factory=list)
    max_cols: int = 30
    dry_run: bool = False
    backup: bool = True


@dataclass
class TextFillRequest:
    text: str = ""
    records: list[dict] = field(default_factory=list)
    target_path: str = ""
    output_path: str = ""
    sheet: str = ""
    header_row: int = 1
    append: bool = True
    clear_sheet: bool = False
    column_plan: list[FieldMapping] = field(default_factory=list)
    extraction_rules: list[ExtractionRule] = field(default_factory=list)
    delimiter: str = ""
    dry_run: bool = False
    backup: bool = True


@dataclass
class CrossFillRequest:
    source_paths: list[str] = field(default_factory=list)
    source_sheet: str = ""
    source_header_row: int = 1
    target_paths: list[str] = field(default_factory=list)
    mappings: list[MappingEntry] = field(default_factory=list)
    output_dir: str = ""
    batch_by_row: bool = True
    overwrite: bool = False
    sheet_for_target: str = ""
    dry_run: bool = False


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

_MAX_COL = 16384
_MAX_ROW = 1048576


def _col_letter(index: int) -> str:
    index = int(index)
    result = ""
    while index > 0:
        index, rem = divmod(index - 1, 26)
        result = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"[rem] + result
    return result


def split_anchor(anchor: str) -> tuple[int, int]:
    match = re.match(r"^\$?([A-Za-z]{1,3})\$?(\d{1,7})$", anchor or "A1")
    if not match:
        raise FillError(f"非法起始单元格：{anchor}")
    col = 0
    for ch in match.group(1).upper():
        col = col * 26 + (ord(ch) - 64)
    row = int(match.group(2))
    if not 1 <= col <= _MAX_COL or not 1 <= row <= _MAX_ROW:
        raise FillError(f"起始单元格超出 Excel 范围：{anchor}")
    return row, col


def _append_start_row(engine: OpenpyxlEngine, sheet: str) -> int:
    """First row after the last *non-empty* cell in the used columns.

    ``Worksheet.max_row`` (and therefore :meth:`dims`) also counts blank rows
    that only carry formatting such as borders or fills.  Appending after
    ``max_row`` used to leave hundreds of blank styled rows, or fail entirely
    when the style ran to Excel's row limit.  ``last_data_row`` scans only
    populated cells, so the new record stays directly below the visible table.
    """
    _, max_col = engine.dims(sheet)
    ws = engine.worksheet(sheet)
    last = last_data_row(ws, 0, 1, max(1, max_col))
    start = last + 1
    start = avoid_merged_rows(ws, start, 1, max(1, max_col))
    if start > _MAX_ROW:
        raise FillError("目标工作表已写满，无法再追加新行。")
    return start


def _batch_output(output_dir: str, base: str, index: int, total: int) -> str:
    stem, ext = os.path.splitext(base)
    if total > 1:
        return os.path.join(output_dir, f"{stem}_{index + 1:03d}{ext}")
    return os.path.join(output_dir, base)


def _letter_to_index(letter: str) -> int:
    index = 0
    for ch in letter.upper():
        index = index * 26 + (ord(ch) - 64)
    return index


_MISSING = object()


def _target_header_map(engine, sheet: str, header_row: int,
                       report: FillReport) -> dict[str, str]:
    """Resolve physical columns and warn about duplicates in a single read."""
    row = engine.read_header(sheet, header_row)
    names = [clean_text(value) for value in row]
    duplicated = duplicate_headers([name for name in names if name])
    if duplicated:
        report.warn(
            f"目标表头重复：{'、'.join(duplicated)}。按表头名映射只会写入第一列，"
            "建议改用列字母或先修改目标表头。")
    return column_map(row)


def _normalised_fields(fields: dict) -> dict[str, object]:
    """First-wins ``normalised header -> value`` view of *fields*.

    Built at most once per record and only when an exact-name lookup missed:
    normalising is a unicode NFKC pass plus a regex, so paying it for a row
    whose field names all match exactly would be wasted work.
    """
    table: dict[str, object] = {}
    for key, value in fields.items():
        table.setdefault(norm_header(key), value)
    return table


def _plan_slots(plan: list[FieldMapping],
                header_map: dict[str, str]) -> list[tuple[int, FieldMapping, str]]:
    """Resolve every ``plan`` entry to ``(column index, mapping, normalised key)``.

    Column resolution is a regex plus a header lookup, so it is done once per
    plan instead of once per row.
    """
    slots: list[tuple[int, FieldMapping, str]] = []
    used = set()
    for mapping in plan:
        try:
            col_letter = resolve_column(mapping.target, header_map)
        except MappingError as exc:
            raise FillError(f"无法解析目标列 “{mapping.target}”：{exc}") from exc
        index = _letter_to_index(col_letter)
        if not 1 <= index <= _MAX_COL:
            raise FillError(f"目标列超出 Excel 范围：{mapping.target}")
        if index in used:
            raise FillError(f"目标列 {col_letter} 被多条映射同时使用。")
        used.add(index)
        slots.append((index, mapping, norm_header(mapping.source)))
    return slots


def cell_writer_from_plan(plan: list[FieldMapping], header_map: dict[str, str],
                          *, include_missing: bool = False):
    """Resolve columns once and emit only cells addressed by a mapping.

    Padding a row up to a distant destination would both clear intermediate
    template cells and allocate an openpyxl cell for every empty position.
    """
    slots = _plan_slots(plan, header_map)

    def build(fields: dict) -> list[tuple[int, str]]:
        if not slots:
            if len(fields) > _MAX_COL:
                raise FillError(f"一行数据超过 Excel 列上限（{_MAX_COL} 列）")
            return [(index, apply_transform(value)) for index, value
                    in enumerate(fields.values(), start=1)]
        cells = []
        normalised = None
        for index, mapping, key in slots:
            value = fields.get(mapping.source, _MISSING)
            if value is _MISSING:
                if normalised is None:
                    normalised = _normalised_fields(fields)
                value = normalised.get(key, _MISSING)
                if value is _MISSING and not mapping.default and not include_missing:
                    continue
            if value is _MISSING or value is None or value == "":
                value = mapping.default
            cells.append((index, apply_transform(str(value), mapping.transform)))
        return cells

    return build


def display_row(cells: list[tuple[int, str]], width: int) -> list[str]:
    """Expand sparse cells only when a caller needs a rectangular row."""
    width = max(width, max((column for column, _ in cells), default=0), 1)
    row = [""] * min(width, _MAX_COL)
    for column, value in cells:
        row[column - 1] = value
    return row


def row_values_from_plan(plan: list[FieldMapping], fields: dict,
                         header_map: dict[str, str], width: int) -> list[object]:
    """Build a single rectangular row from a field mapping."""
    return row_writer_from_plan(plan, header_map, width)(fields)


def row_writer_from_plan(plan: list[FieldMapping], header_map: dict[str, str],
                         width: int):
    """Return a reusable fields-to-row callable for rectangular output."""
    build_cells = cell_writer_from_plan(plan, header_map, include_missing=True)

    def build(fields: dict) -> list[str]:
        return display_row(build_cells(fields), width)

    return build


def text_rows(records: list[dict], plan: list[FieldMapping],
              header_map: dict[str, str], should_stop=None):
    """Use the same filtering and row order for preview and execution."""
    build_cells = cell_writer_from_plan(plan, header_map)
    found = False
    for index, record in enumerate(records, start=1):
        if (index - 1) % 200 == 0:
            raise_if_cancelled(should_stop)
        cells = build_cells(record)
        if any(value.strip() for _, value in cells):
            found = True
            yield index, cells
    if not found:
        raise DataError("没有可写入的字段值，请检查源数据和目标列映射。")


def default_plan(records: list[dict], header_map: dict[str, str]) -> list[FieldMapping]:
    """Map every detected header to the matching source field by name."""
    by_norm = {}
    for key in records[0] if records else ():
        by_norm.setdefault(norm_header(key), key)
    return [FieldMapping(target=col, source=by_norm.get(key, key))
            for key, col in header_map.items()]


# ---------------------------------------------------------------------------
# Feature 1: image OCR batch fill
# ---------------------------------------------------------------------------

def fill_from_images(request: ImageFillRequest,
                     ocr_engine: OcrEngine | None = None,
                     should_stop=None, progress=None) -> FillReport:
    report = FillReport(title="图片识别批量填表")
    if not request.images:
        raise DataError("请至少选择一张图片。")
    if request.mode not in ("grid", "fields"):
        raise DataError(f"未知的填写方式：{request.mode}")
    if not request.target_path or not os.path.exists(request.target_path):
        raise DataError("请选择有效的目标表格文件。")

    raise_if_cancelled(should_stop)
    engine_ocr = ocr_engine or get_ocr_engine(request.ocr_engine)
    processed = 0
    with closing(pdf_io.iter_image_inputs(request.images, should_stop=should_stop)) as pages:
        engine = OpenpyxlEngine()
        engine.open(request.target_path)
        try:
            sheet = request.sheet or engine.active()
            engine.set_active(sheet)
            anchor_row, anchor_col = split_anchor((request.anchor or "A1").strip())
            if request.append and not request.clear_sheet and (anchor_row, anchor_col) == (1, 1):
                anchor_row = _append_start_row(engine, sheet)
            if request.mode == "fields":
                header_map = _target_header_map(engine, sheet, request.header_row, report)
                build_cells = cell_writer_from_plan(request.column_plan, header_map)
            if request.clear_sheet:
                engine.clear_sheet(sheet)

            cursor_row = anchor_row
            for image_path, source, name in pages:
                processed += 1
                raise_if_cancelled(should_stop)
                if progress:
                    progress(f"正在识别第 {processed} 张图片或页面：{name}")
                if request.mode == "fields":
                    result = engine_ocr.recognize(image_path)
                    raise_if_cancelled(should_stop)
                    fields = extract_ocr_fields(result.text, request.extraction_rules)
                    cells = build_cells(fields)
                    if not any(value.strip() for _, value in cells):
                        report.warn(
                            f"{name}：未识别到可填写的字段内容，已跳过。")
                        continue
                    engine.write_cells(sheet, ((cursor_row, col, value) for col, value in cells))
                    report.add(FillRecord(
                        target=f"{sheet}!{_col_letter(cells[0][0])}{cursor_row}",
                        value=" | ".join(value for _, value in cells),
                        source=name, file=source,
                    ))
                    cursor_row += 1
                else:
                    _, grid = _recognize_grid(image_path, engine_ocr)
                    raise_if_cancelled(should_stop)
                    matrix = grid.matrix()
                    if not matrix:
                        report.warn(f"{name}：未识别到表格内容。")
                        continue
                    # "写入位置" applies to the whole block: the first cell lands
                    # on the requested column.  Collect the rows and write them
                    # in one call; per-row writes re-resolved the worksheet.
                    block_rows: list[list[object]] = []
                    for row in matrix:
                        trimmed = [clean_text(v) for v in row]
                        if not any(trimmed):
                            continue
                        block_rows.append(list(trimmed))
                        report.add(FillRecord(
                            target=(f"{sheet}!{_col_letter(anchor_col)}"
                                    f"{cursor_row + len(block_rows) - 1}"),
                            value=" | ".join(trimmed), source=name,
                            file=source,
                        ))
                    if block_rows:
                        engine.write_block(sheet, cursor_row, anchor_col, block_rows)
                        cursor_row += len(block_rows)
            # Only persist on success and never in preview mode: saving in
            # ``finally`` would overwrite the target with a partial workbook.
            raise_if_cancelled(should_stop)
            if not report.records:
                report.warn("没有识别到可填写的内容，已跳过保存。")
            elif request.dry_run:
                report.warn("预览模式：未保存任何文件。")
            else:
                output = request.output_path or request.target_path
                engine.save(output, backup=request.backup, warnings=report.warnings)
                report.output_path = output
        finally:
            engine.close()
    report.warn(f"共处理 {processed} 张图片或 PDF 页面，写入 {report.written} 处。")
    return report


# ---------------------------------------------------------------------------
# Feature 2: text fill
# ---------------------------------------------------------------------------

def text_to_records(request: TextFillRequest, should_stop=None) -> list[dict]:
    """Turn pasted text / a data file into normalised records."""
    raise_if_cancelled(should_stop)
    if request.records:
        return list(request.records)
    if not request.text.strip():
        raise DataError("请输入要填写的文本或选择数据文件。")
    blocks = re.split(r"\n\s*\n|^\s*[-=—]{3,}\s*$", request.text, flags=re.M)
    blocks = [b for b in blocks if b.strip()]
    records: list[dict] = []
    for index, block in enumerate(blocks):
        if index % 200 == 0:
            raise_if_cancelled(should_stop)
        if request.extraction_rules:
            records.append(extract_fields(block, request.extraction_rules))
        else:
            records.append(parse_labeled_lines(block) or {"内容": clean_text(block)})
    return records


def fill_from_text(request: TextFillRequest, engine: OpenpyxlEngine | None = None,
                   should_stop=None, progress=None) -> FillReport:
    report = FillReport(title="文字填表")
    records = text_to_records(request, should_stop)
    if not records:
        raise DataError("没有可填写的数据。")
    if not request.target_path or not os.path.exists(request.target_path):
        raise DataError("请选择有效的目标表格文件。")

    eng = engine or OpenpyxlEngine()
    eng.open(request.target_path)
    try:
        sheet = request.sheet or eng.active()
        eng.set_active(sheet)
        header_map = _target_header_map(eng, sheet, request.header_row, report)
        plan = request.column_plan or default_plan(records, header_map)
        # Overwriting must start *below* the header row: writing at A1 would
        # replace the very headers the column mapping was resolved from.
        start_row = max(1, int(request.header_row or 1)) + 1
        if request.clear_sheet:
            eng.clear_sheet(sheet)
            start_row = 1
        elif request.append:
            start_row = _append_start_row(eng, sheet)

        def writes():
            rows = text_rows(records, plan, header_map, should_stop)
            for offset, (index, cells) in enumerate(rows):
                if progress and offset % 500 == 0:
                    progress(f"正在处理第 {index} / {len(records)} 条记录…")
                row = start_row + offset
                for column, value in cells:
                    yield row, column, value
                report.add(FillRecord(
                    target=f"{sheet}!{_col_letter(cells[0][0])}{row}",
                    value=" | ".join(value for _, value in cells),
                    source=f"记录{index}", file=request.target_path,
                ))

        eng.write_cells(sheet, writes())
        skipped = len(records) - len(report.records)
        if skipped:
            report.warn(f"有 {skipped} 行映射后内容为空，已跳过。")
        raise_if_cancelled(should_stop)
        if request.dry_run:
            report.warn("预览模式：未保存任何文件。")
        else:
            output = request.output_path or request.target_path
            eng.save(output, backup=request.backup, warnings=report.warnings)
            report.output_path = output
    finally:
        eng.close()
    return report


# ---------------------------------------------------------------------------
# Feature 3: cross-file fill
# ---------------------------------------------------------------------------

def merge_sources(paths: list[str], sheet: str, header_row: int,
                  should_stop=None) -> TableData:
    """Load several source files and union their headers into one table.

    Duplicate headers are kept per occurrence: a table with ``姓名 | 部门 |
    姓名`` keeps both name columns instead of collapsing them into one, and a
    later file's second ``姓名`` column lands in the second one too.
    """
    combined = TableData(source=";".join(paths))
    # Header -> positions it occupies in ``combined.headers`` (one per
    # occurrence), so duplicate columns from different files line up instead of
    # silently overwriting each other.
    index: dict[str, list[int]] = {}
    for path in paths:
        raise_if_cancelled(should_stop)
        table = load_table(path, sheet=sheet, header_row=header_row,
                           should_stop=should_stop)
        for message in table.warnings:
            if message not in combined.warnings:
                combined.warnings.append(message)
        if not combined.headers:
            # First table with headers: take it as-is instead of rebuilding
            # every row, which is what a single-source merge always hits.
            combined.headers = list(table.headers)
            combined.rows = table.rows
            for position, head in enumerate(combined.headers):
                index.setdefault(head, []).append(position)
            continue
        # Union headers by occurrence, not just by name.
        seen: dict[str, int] = {}
        original_width = len(combined.headers)
        placement: list[int] = []
        for head in table.headers:
            occurrence = seen.get(head, 0)
            seen[head] = occurrence + 1
            positions = index.setdefault(head, [])
            if occurrence < len(positions):
                placement.append(positions[occurrence])
            else:
                position = len(combined.headers)
                combined.headers.append(head)
                positions.append(position)
                placement.append(position)
        padding = [""] * (len(combined.headers) - original_width)
        if padding:
            for row_index, row in enumerate(combined.rows):
                if row_index % 500 == 0:
                    raise_if_cancelled(should_stop)
                row.extend(padding)
        if table.headers == combined.headers:
            combined.rows.extend(table.rows)
            continue
        for row_index, row in enumerate(table.rows):
            if row_index % 500 == 0:
                raise_if_cancelled(should_stop)
            new_row: list[object] = [""] * len(combined.headers)
            for i, position in enumerate(placement):
                new_row[position] = row[i] if i < len(row) else ""
            combined.rows.append(new_row)
    return combined


def _set_docx_cell(cell, text: str) -> None:
    """Write *text* into a Word table cell without discarding its formatting.

    ``cell.text = ...`` rebuilds the cell content, which resets the paragraph
    alignment and the run font of a formatted template cell.  Reusing the
    existing first paragraph/run keeps the template's look.
    """
    paragraphs = cell.paragraphs
    if not paragraphs:
        cell.add_paragraph(text)
        return
    first = paragraphs[0]
    for extra in paragraphs[1:]:
        extra.text = ""
    if first.runs:
        first.runs[0].text = text
        for run in first.runs[1:]:
            run.text = ""
    else:
        first.add_run(text)


def _set_pptx_cell(cell, text: str) -> None:
    """Write a PowerPoint table cell while preserving its text formatting.

    ``cell.text = ...`` replaces the text frame body and discards run fonts and
    paragraph alignment.  Reuse the first paragraph and its first run instead,
    dropping only the extra runs/paragraphs that would duplicate the value.
    """
    frame = cell.text_frame
    paragraphs = list(frame.paragraphs)
    if not paragraphs:
        frame.text = text
        return
    first = paragraphs[0]
    for extra in paragraphs[1:]:
        element = extra._p
        parent = element.getparent()
        if parent is not None:
            parent.remove(element)
    runs = list(first.runs)
    if runs:
        runs[0].text = text
        for run in runs[1:]:
            element = run._r
            parent = element.getparent()
            if parent is not None:
                parent.remove(element)
    else:
        first.add_run().text = text


def _cell_text(value: object) -> str:
    """Turn an arbitrary spreadsheet value into safe document text."""
    return "" if value is None else str(value)


def resolve_mapping_sources(entries: list[MappingEntry], fields: dict) -> list[MappingEntry]:
    """Bind source names once per batch, preferring exact keys such as 姓名_2."""
    lookup = {}
    for name in fields:
        lookup.setdefault(norm_header(name), name)
    mappings = []
    for entry in entries:
        source = entry.source
        if source not in fields:
            source = lookup.get(norm_header(source), source)
        mappings.append(replace(entry, source=source))
    return mappings


def mapping_value(entry: MappingEntry, record: dict) -> str:
    """Resolve one cross-file mapping value, including its empty-cell default."""
    value = record.get(entry.source, _MISSING)
    if value is _MISSING or value is None or value == "":
        value = entry.default
    return apply_transform(value, entry.transform)


def _replace_in_paragraph(paragraph, pattern, values: dict[str, str],
                          counts: dict[str, int]) -> None:
    """Match once against the original runs, never against inserted values."""
    runs = paragraph.runs
    texts = [run.text or "" for run in runs]
    full = "".join(texts)
    spans = []
    for match in pattern.finditer(full):
        key = match.group(1) or match.group(2)
        counts[key] += 1
        spans.append((match.start(), match.end(), values[key]))
    if not spans:
        return

    # Only the first run of a split token receives the replacement. Keep
    # styles and untouched runs intact, even with several matches in a run.
    start = 0
    index = 0
    for run, text in zip(runs, texts):
        end = start + len(text)
        cursor = start
        parts = []
        while index < len(spans) and spans[index][0] < end:
            left, right, value = spans[index]
            if left >= start:
                parts.extend((full[cursor:left], value))
            cursor = min(end, right)
            if right > end:
                break
            index += 1
        if cursor > start:
            parts.append(full[cursor:end])
            run.text = "".join(parts)
        start = end


def _iter_docx_paragraphs(container):
    """Yield every paragraph of a Word document, including tables and headers.

    ``Document.paragraphs`` only covers the body, so placeholders inside a
    table cell, a nested table or a page header/footer used to be ignored even
    though users clearly expect them to be filled.
    """
    seen = set()

    def walk(parent):
        for paragraph in getattr(parent, "paragraphs", []):
            yield paragraph
        for table in getattr(parent, "tables", []):
            for row in table.rows:
                for cell in row.cells:
                    # python-docx can create new wrappers for the same merged
                    # cell and reuse ids of wrappers from previous rows.
                    if cell._tc in seen:
                        continue
                    seen.add(cell._tc)
                    yield from walk(cell)

    yield from walk(container)
    for section in getattr(container, "sections", []):
        for name in ("header", "footer", "first_page_header", "first_page_footer",
                     "even_page_header", "even_page_footer"):
            try:
                part = getattr(section, name, None)
            except Exception:  # noqa: BLE001 - malformed section definition
                part = None
            if part is not None and not part.is_linked_to_previous:
                yield from walk(part)


def _iter_pptx_text_frames(shape):
    """Yield text frames of a shape, including tables and grouped shapes."""
    if getattr(shape, "has_text_frame", False):
        yield shape.text_frame
    if getattr(shape, "has_table", False) and shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                yield cell.text_frame
    if hasattr(shape, "shapes"):  # group shape
        for child in shape.shapes:
            yield from _iter_pptx_text_frames(child)


def _pptx_paragraphs(prs):
    for slide in prs.slides:
        for shape in slide.shapes:
            for frame in _iter_pptx_text_frames(shape):
                yield from frame.paragraphs


def _fill_placeholders(paragraphs, entries: list[MappingEntry], record: dict,
                       output: str, report: FillReport, should_stop) -> None:
    placeholders = [entry for entry in entries if entry.target.kind.endswith("_placeholder")]
    if not placeholders:
        return
    values = {}
    for entry in placeholders:
        key = entry.target.placeholder.strip()
        if not key or key in values:
            raise FillError(f"占位符为空或重复：{key}")
        values[key] = mapping_value(entry, record)
    # Match both brace styles, including the spaces accepted by the GUI.
    keys = "|".join(re.escape(key) for key in sorted(values, key=len, reverse=True))
    pattern = re.compile(r"\{\{\s*(" + keys + r")\s*\}\}|\{\s*(" + keys + r")\s*\}")
    counts = dict.fromkeys(values, 0)
    for index, paragraph in enumerate(paragraphs):
        if index % 100 == 0:
            raise_if_cancelled(should_stop)
        if "{" in paragraph.text:
            _replace_in_paragraph(paragraph, pattern, values, counts)
    for entry in placeholders:
        ref = entry.target
        key = ref.placeholder.strip()
        count = counts[key]
        if not count:
            report.warn(f"{os.path.basename(output)}：未找到占位符 {key}。")
        report.add(FillRecord(target=ref.describe(), value=values[key],
                              source=entry.source, file=output, ok=bool(count),
                              message=f"替换 {count} 处" if count else "未找到占位符"))


def _apply_docx(path: str, output: str, entries: list[MappingEntry],
                record: dict, report: FillReport, rows_data: list[list[object]],
                should_stop=None) -> None:
    try:
        import docx  # type: ignore
    except Exception as exc:
        raise DataError("未安装 python-docx，无法写入 Word 文件。") from exc
    document = docx.Document(path)
    _fill_placeholders(_iter_docx_paragraphs(document), entries, record, output,
                       report, should_stop)
    for entry in entries:
        raise_if_cancelled(should_stop)
        ref = entry.target
        if ref.kind == "docx_table_cell":
            value = mapping_value(entry, record)
            if ref.table < 0 or ref.table >= len(document.tables):
                raise FillError(f"Word 表格序号超出范围：{ref.table}")
            table = document.tables[ref.table]
            if ref.row < 0 or ref.row >= len(table.rows):
                raise FillError(f"Word 表格{ref.table + 1} 行号超出范围：{ref.row}")
            if ref.col < 0 or ref.col >= len(table.rows[ref.row].cells):
                raise FillError(f"Word 表格{ref.table + 1} 列号超出范围：{ref.col}")
            _set_docx_cell(table.rows[ref.row].cells[ref.col], value)
            report.add(FillRecord(target=ref.describe(), value=value,
                                  source=entry.source, file=output))
        elif ref.kind == "docx_table_rows":
            if ref.table < 0 or ref.table >= len(document.tables):
                raise FillError(f"Word 表格序号超出范围：{ref.table}")
            table = document.tables[ref.table]
            if ref.row_start < 0 or ref.row_start >= len(table.rows):
                raise FillError(f"Word 表格{ref.table + 1} 起始行超出范围：{ref.row_start}")
            header = [cell.text for cell in table.rows[ref.row_start].cells]
            for r_offset, data_row in enumerate(rows_data):
                raise_if_cancelled(should_stop)
                target_row = ref.row_start + 1 + r_offset
                if target_row >= len(table.rows):
                    table.add_row()
                cells = table.rows[target_row].cells
                for c_index, head in enumerate(header):
                    if c_index >= len(cells):
                        break
                    value = (data_row.get(head, "") if isinstance(data_row, dict)
                             else (data_row[c_index] if c_index < len(data_row) else ""))
                    _set_docx_cell(cells[c_index], _cell_text(value))
                report.add(FillRecord(target=ref.describe(), value="行" + str(r_offset + 1),
                                      source=entry.source, file=output))
    raise_if_cancelled(should_stop)
    save_with_backup(output, document.save, warnings=report.warnings)


def _apply_pptx(path: str, output: str, entries: list[MappingEntry],
                record: dict, report: FillReport, should_stop=None) -> None:
    try:
        from pptx import Presentation  # type: ignore
    except Exception as exc:
        raise DataError("未安装 python-pptx，无法写入 PPT 文件。") from exc
    prs = Presentation(path)
    _fill_placeholders(_pptx_paragraphs(prs), entries, record, output, report, should_stop)
    for entry in entries:
        raise_if_cancelled(should_stop)
        ref = entry.target
        if ref.kind == "pptx_table_cell":
            value = mapping_value(entry, record)
            if ref.slide < 0 or ref.slide >= len(prs.slides):
                raise FillError(f"PPT 页码超出范围：{ref.slide + 1}")
            slide = prs.slides[ref.slide]
            shape = _find_table_shape(slide, ref.table)
            if shape is None:
                raise FillError(f"PPT 第{ref.slide + 1}页没有表格{ref.table + 1}")
            table = shape.table
            if ref.row < 0 or ref.row >= len(table.rows) or ref.col < 0 or ref.col >= len(table.columns):
                raise FillError(f"PPT 表格单元格超出范围：{ref.row},{ref.col}")
            _set_pptx_cell(table.cell(ref.row, ref.col), value)
            report.add(FillRecord(target=ref.describe(), value=value,
                                  source=entry.source, file=output))
    raise_if_cancelled(should_stop)
    save_with_backup(output, prs.save, warnings=report.warnings)


def _find_table_shape(slide, table_index: int):
    tables = [s for s in slide.shapes if getattr(s, "has_table", False) and s.has_table]
    if 0 <= table_index < len(tables):
        return tables[table_index]
    return None


def _apply_xlsx(path: str, output: str, entries: list[MappingEntry],
                records: list[dict], report: FillReport, rows_data: list[list[object]],
                sheet_name: str = "", should_stop=None) -> None:
    eng = get_spreadsheet_engine("direct")
    eng.open(path)
    try:
        sheet = sheet_name or eng.active()
        # Resolve coordinates once. Keep the original entry order when a
        # whole-table write overlaps individual cells in the first record.
        plan = []
        for entry in entries:
            ref = entry.target
            start, col = split_anchor(ref.cell or "A1")
            target_sheet = eng.sheet_name(ref.sheet or sheet)
            step = max(1, ref.row) if ref.kind == "xlsx_cell" else 1
            if start + step * (len(records) - 1) > _MAX_ROW:
                raise FillError(f"单元格行号超出 Excel 范围：{target_sheet}!{ref.cell}")
            plan.append((entry, target_sheet, start, col, _col_letter(col), step))

        pending: dict[str, list[tuple[int, int, object]]] = {}

        def flush() -> None:
            for target_sheet, cells in pending.items():
                eng.write_cells(target_sheet, cells)
            pending.clear()

        for index, record in enumerate(records):
            if index % 200 == 0:
                raise_if_cancelled(should_stop)
                flush()
            for entry, target_sheet, start, col, letter, step in plan:
                ref = entry.target
                if ref.kind == "xlsx_rows":
                    if index == 0:
                        flush()
                        for offset in range(0, len(rows_data), 500):
                            raise_if_cancelled(should_stop)
                            eng.write_block(target_sheet, start + offset, col,
                                            rows_data[offset:offset + 500])
                        report.add(FillRecord(target=ref.describe(), value=f"写入{len(rows_data)}行",
                                              source=entry.source, file=output))
                    continue
                row = start + step * index
                value = mapping_value(entry, record)
                pending.setdefault(target_sheet, []).append((row, col, value))
                report.add(FillRecord(target=f"{target_sheet}!{letter}{row}", value=value,
                                      source=entry.source, file=output))
        flush()
        raise_if_cancelled(should_stop)
        eng.save(output, warnings=report.warnings)
    finally:
        eng.close()


def _path_key(path: str) -> str:
    return os.path.normcase(os.path.abspath(path))


def _planned_output(output_dir: str, target: str, index: int, total: int,
                    overwrite: bool, reserved: set[str],
                    inputs: set[str]) -> tuple[str, bool]:
    """Return ``(output path, renamed)`` for one generated file.

    Protects two things that used to be silent data loss:

    * the source/template file itself (``target``), unless ``overwrite`` is on;
    * any file that already exists in the output folder, and any other output
      planned in this same run (two ``A/员工.xlsx`` and ``B/员工.xlsx`` used to
      write the same path, so the second silently replaced the first).
    """
    target_key = _path_key(target)
    out = _batch_output(output_dir, os.path.basename(target), index, total)
    if _path_key(out) == target_key and not overwrite:
        stem, ext = os.path.splitext(os.path.basename(target))
        suffix = f"_{index + 1:03d}" if total > 1 else ""
        out = os.path.join(output_dir, f"{stem}{suffix}_filled{ext}")
    stem, ext = os.path.splitext(out)
    counter = 1
    candidate = out
    while True:
        key = _path_key(candidate)
        # Even overwrite=True must never replace a different template that
        # a later iteration still needs to read, or a selected source file.
        protected = key in inputs and key != target_key
        if key not in reserved and not protected and (overwrite or not os.path.exists(candidate)):
            reserved.add(key)
            return candidate, candidate != out
        counter += 1
        candidate = f"{stem}-{counter}{ext}"


def fill_cross_files(request: CrossFillRequest, should_stop=None, progress=None) -> FillReport:
    report = FillReport(title="跨文件填表")
    if not request.source_paths:
        raise DataError("请选择至少一个源文件。")
    if not request.target_paths:
        raise DataError("请选择至少一个目标文件。")
    if not request.mappings:
        raise DataError("请至少添加一条字段映射。")

    if progress:
        progress(f"正在读取 {len(request.source_paths)} 个源文件…")
    sources = merge_sources(request.source_paths, request.source_sheet,
                            request.source_header_row, should_stop=should_stop)
    records = sources.as_records(should_stop=should_stop)
    if not records:
        raise DataError("源文件没有数据行。")
    for message in sources.warnings:
        report.warn(message)
    mappings = resolve_mapping_sources(request.mappings, records[0])
    report.warn(f"源数据：{len(records)} 行 / {len(sources.headers)} 列。")

    output_dir = request.output_dir or os.path.dirname(request.target_paths[0]) or "."

    if request.dry_run:
        planned: list[str] = []
        for target in request.target_paths:
            entries = entries_for_target(mappings, target)
            if not entries:
                planned.append(f"{os.path.basename(target)}（无映射，跳过）")
                continue
            lower = target.lower()
            if lower.endswith((".xlsx", ".xlsm", ".xltx", ".xltm")):
                planned.append(f"{os.path.basename(target)}（{len(entries)} 条映射）")
            else:
                copies = len(records) if request.batch_by_row else 1
                planned.append(f"{os.path.basename(target)}（{len(entries)} 条映射 × {copies} 份）")
        report.warn("预览模式：未写入任何文件。")
        report.warn("计划：" + "；".join(planned))
        report.output_path = output_dir
        return report

    try:
        os.makedirs(output_dir, exist_ok=True)
    except OSError as exc:
        raise FillError(f"无法创建输出目录 {output_dir}：{exc}") from exc
    inputs = {_path_key(path) for path in request.source_paths + request.target_paths}
    reserved: set[str] = set()
    generated = 0
    renamed: list[str] = []

    def plan(target: str, index: int, total: int) -> str:
        out, changed = _planned_output(
            output_dir, target, index, total, request.overwrite, reserved, inputs)
        if changed and len(renamed) < 5:
            renamed.append(f"{os.path.basename(target)} → {os.path.basename(out)}")
        return out

    for number, target in enumerate(request.target_paths, start=1):
        raise_if_cancelled(should_stop)
        base = os.path.basename(target)
        if progress:
            progress(f"正在填写第 {number} / {len(request.target_paths)} 个目标：{base}")
        lower = target.lower()
        entries = entries_for_target(mappings, target)
        if not entries:
            report.warn(f"跳过 {base}：没有适用于该目标的映射。")
            continue
        try:
            # Read the template directly. Only publish a fully populated file,
            # with a single backup at save time, even for in-place fills.
            if lower.endswith((".xlsx", ".xlsm", ".xltx", ".xltm")):
                out = plan(target, 0, 1)
                _apply_xlsx(target, out, entries, records, report, sources.rows,
                            sheet_name=request.sheet_for_target, should_stop=should_stop)
                generated += 1
                continue
            used = records if request.batch_by_row else records[:1]
            for index, record in enumerate(used):
                raise_if_cancelled(should_stop)
                if progress and len(used) > 1:
                    progress(f"{base}：正在生成第 {index + 1} / {len(used)} 份…")
                out = plan(target, index, len(used))
                if lower.endswith((".docx", ".docm")):
                    _apply_docx(target, out, entries, record, report, sources.rows,
                                should_stop=should_stop)
                else:
                    _apply_pptx(target, out, entries, record, report, should_stop=should_stop)
                generated += 1
        except CancelledError:
            raise
        except AppError as exc:
            # Name the failing file: a batch of twenty templates otherwise
            # reports only "Word 表格序号超出范围" with no way to tell which one.
            raise FillError(f"{base} 填写失败：{exc}") from exc
        except Exception as exc:  # noqa: BLE001 - name the file for document-parser errors
            raise FillError(f"{base} 填写失败：{exc}") from exc

    if renamed:
        more = "" if len(renamed) < 5 else " 等"
        report.warn(
            "为避免覆盖已有文件或互相覆盖，以下输出已自动改名："
            + "；".join(renamed) + more)
    report.output_path = output_dir
    report.warn(f"已生成 {generated} 个目标文件于 {output_dir}")
    return report


# ---------------------------------------------------------------------------
# Preview helpers (used by the GUI)
# ---------------------------------------------------------------------------

def _recognize_grid(image_path: str, engine: OcrEngine):
    result, prepared = engine.recognize_with_image(image_path)
    words = result.words_as_tuples()
    grid = build_grid_from_ocr(prepared, words)
    if not grid.used_lines and not grid.cells:
        grid = cluster_words_to_grid(words)
    return result, grid


def preview_image(image_path: str, ocr_engine: OcrEngine | None = None,
                  engine_pref: str = "auto", should_stop=None) -> dict:
    raise_if_cancelled(should_stop)
    engine = ocr_engine or get_ocr_engine(engine_pref)
    with closing(pdf_io.iter_image_inputs([image_path], 1, should_stop)) as pages:
        page = next(pages, None)
        if page is None:
            raise DataError("PDF 没有可预览的页面。")
        path, _, name = page
        result, grid = _recognize_grid(path, engine)
        raise_if_cancelled(should_stop)
    return {
        "path": image_path,
        "label": name,
        "text": result.text,
        "words": [(w.text, w.x, w.y, w.w, w.h) for w in result.words],
        "engine": result.engine,
        "elapsed": result.elapsed,
        "rows": grid.rows,
        "cols": grid.cols,
        "used_lines": grid.used_lines,
        "matrix": grid.matrix(),
    }
