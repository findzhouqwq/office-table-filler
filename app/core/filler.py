"""High-level fill operations for the three features.

* :func:`fill_from_images`  — image OCR batch fill into a spreadsheet
* :func:`fill_from_text`    — text / records fill into a spreadsheet or table
* :func:`fill_cross_files`  — read one or more sources and write one or more targets
"""

from __future__ import annotations

import os
import re
import shutil
from dataclasses import dataclass, field

from .errors import (AppError, CancelledError, DataError, FillError,
                     MappingError)
from .models import (KIND_EXTENSIONS, ExtractionRule, FillReport,
                     FillRecord, FieldMapping, MappingEntry)
from .ocr import OcrEngine, get_ocr_engine
from .spreadsheet import OpenpyxlEngine, get_spreadsheet_engine
from .table_detect import build_grid_from_ocr, cluster_words_to_grid
from .utils import apply_transform, clean_text, norm_header
from .mapping import (duplicate_headers, extract_fields, extract_ocr_fields,
                      parse_labeled_lines, resolve_column)
from .data_io import TableData, load_table
from . import pdf_io
from .safeio import save_with_backup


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
    max_row, max_col = engine.dims(sheet)
    if max_row > 1:
        return max_row + 1
    first_row = engine.read_block(sheet, 1, 1, 1, max_col)
    if first_row and any(value is not None and value != "" for value in first_row[0]):
        return 2
    return 1


def _copy_to_output(src: str, output: str,
                    warnings: list[str] | None = None) -> str:
    """Copy the template to *output* atomically, backing up an old result."""
    if not output or os.path.abspath(output) == os.path.abspath(src):
        return src
    directory = os.path.dirname(os.path.abspath(output))
    if directory and not os.path.isdir(directory):
        try:
            os.makedirs(directory, exist_ok=True)
        except OSError as exc:
            raise FillError(f"无法创建输出目录：{directory}（{exc}）") from exc
    saved, _ = save_with_backup(
        output, lambda tmp: shutil.copy2(src, tmp), backup=True,
        warnings=warnings)
    return saved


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


def raise_if_cancelled(should_stop) -> None:
    """Abort a long batch when the GUI asked it to stop.

    Cancellation is cooperative: the worker sets a flag and these checks unwind
    the fill before it saves, so a cancelled run never writes a partial result.
    """
    if should_stop is not None and should_stop():
        raise CancelledError("操作已取消。")


def _warn_duplicate_target_headers(engine, sheet: str, header_row: int,
                                   report: FillReport) -> None:
    """Add a clear warning when the target table repeats a header name."""
    try:
        _, max_col = engine.dims(sheet)
        row = engine.read_block(sheet, max(1, header_row), 1,
                                max(1, header_row), max_col)
    except AppError:
        return
    names = [clean_text(value) for value in (row[0] if row else [])]
    duplicated = duplicate_headers([name for name in names if name])
    if duplicated:
        report.warn(
            f"目标表头重复：{'、'.join(duplicated)}。按表头名映射只会写入第一列，"
            "建议改用列字母或先修改目标表头。")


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
    for mapping in plan:
        try:
            col_letter = resolve_column(mapping.target, header_map)
        except MappingError as exc:
            raise FillError(f"无法解析目标列 “{mapping.target}”：{exc}") from exc
        index = _letter_to_index(col_letter)
        if not 1 <= index <= _MAX_COL:
            raise FillError(f"目标列超出 Excel 范围：{mapping.target}")
        slots.append((index, mapping, norm_header(mapping.source)))
    return slots


def _build_row(slots: list[tuple[int, FieldMapping, str]], fields: dict,
               width: int, width_from_fields: bool) -> list[object]:
    if width_from_fields and fields:
        # No plan given: lay the fields out in order, one per column.
        slots = [(i + 1, FieldMapping(target="", source=key), norm_header(key))
                 for i, key in enumerate(fields)]
    width = min(max(width, max((s for s, _, _ in slots), default=0), 1), _MAX_COL)
    row: list[object] = ["" for _ in range(width)]
    if not slots:
        return row
    normalised: dict[str, object] | None = None
    for index, mapping, key in slots:
        value = fields.get(mapping.source, _MISSING)
        if value is _MISSING:
            if normalised is None:
                normalised = _normalised_fields(fields)
            value = normalised.get(key, "")
        value = "" if value is None else str(value)
        if value == "" and mapping.default:
            value = mapping.default
        if index <= width:
            row[index - 1] = apply_transform(value, mapping.transform)
    return row


def row_values_from_plan(plan: list[FieldMapping], fields: dict,
                         header_map: dict[str, str], width: int) -> list[object]:
    """Build a row where ``plan[i]`` writes the matching source field."""
    slots = _plan_slots(plan, header_map) if plan else []
    return _build_row(slots, fields, width, width_from_fields=not plan)


def row_writer_from_plan(plan: list[FieldMapping], header_map: dict[str, str],
                         width: int):
    """Return a reusable ``fields -> row`` callable for *plan*.

    Filling N records with :func:`row_values_from_plan` re-resolved every
    column N times; this resolves the plan once and returns a closure, which is
    what the batch fillers and the preview builders use.
    """
    slots = _plan_slots(plan, header_map) if plan else []

    def build(fields: dict) -> list[object]:
        return _build_row(slots, fields, width, width_from_fields=not plan)

    return build


def default_plan(records: list[dict], header_map: dict[str, str]) -> list[FieldMapping]:
    """Map every detected header to the matching source field by name."""
    keys = list(records[0].keys()) if records else []
    by_norm = {norm_header(key): key for key in keys}
    return [FieldMapping(target=col, source=by_norm.get(key, key))
            for key, col in header_map.items()]


# ---------------------------------------------------------------------------
# Feature 1: image OCR batch fill
# ---------------------------------------------------------------------------

def fill_from_images(request: ImageFillRequest,
                     ocr_engine: OcrEngine | None = None,
                     should_stop=None) -> FillReport:
    report = FillReport(title="图片识别批量填表")
    if not request.images:
        raise DataError("请至少选择一张图片。")
    if not request.target_path or not os.path.exists(request.target_path):
        raise DataError("请选择有效的目标表格文件。")

    engine_ocr = ocr_engine or get_ocr_engine(request.ocr_engine)
    # PDFs are rendered to temporary page images so scanned documents follow
    # exactly the same OCR pipeline as photos.
    image_paths, temp_dir = pdf_io.expand_image_inputs(request.images)
    try:
        engine = OpenpyxlEngine()
        engine.open(request.target_path)
        try:
            sheet = request.sheet or engine.active()
            engine.set_active(sheet)
            anchor_row, anchor_col = split_anchor((request.anchor or "A1").strip())
            if request.append and not request.clear_sheet and (anchor_row, anchor_col) == (1, 1):
                anchor_row = _append_start_row(engine, sheet)
            if request.mode == "fields":
                header_map = engine.header_map(sheet, request.header_row)
                _warn_duplicate_target_headers(engine, sheet, request.header_row, report)
                width = max(len(header_map), 1)
                build_row = row_writer_from_plan(request.column_plan, header_map, width)
            if request.clear_sheet:
                ws = engine.worksheet(sheet)
                ws.delete_rows(1, ws.max_row)
                ws.delete_cols(1, ws.max_column)

            cursor_row = anchor_row
            for image_path in image_paths:
                raise_if_cancelled(should_stop)
                if request.mode == "fields":
                    result = engine_ocr.recognize(image_path)
                    fields = extract_ocr_fields(result.text, request.extraction_rules)
                    if not any(clean_text(value) for value in fields.values()):
                        report.warn(
                            f"{os.path.basename(image_path)}：未识别到可填写的字段内容，已跳过。")
                        continue
                    row = build_row(fields)
                    if not any(clean_text(value) for value in row):
                        report.warn(
                            f"{os.path.basename(image_path)}：字段未映射到目标列，已跳过。")
                        continue
                    engine.write_row(sheet, cursor_row, row)
                    report.add(FillRecord(
                        target=f"{sheet}!{_col_letter(1)}{cursor_row}",
                        value=str(row), source=os.path.basename(image_path), file=image_path,
                    ))
                    cursor_row += 1
                else:
                    result, prepared = engine_ocr.recognize_with_image(image_path)
                    words = result.words_as_tuples()
                    grid = build_grid_from_ocr(prepared, words)
                    if not grid.used_lines and not grid.cells:
                        grid = cluster_words_to_grid(words)
                    matrix = grid.matrix()
                    if not matrix:
                        report.warn(f"{os.path.basename(image_path)}：未识别到表格内容。")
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
                            value=" | ".join(trimmed), source=os.path.basename(image_path),
                            file=image_path,
                        ))
                    if block_rows:
                        engine.write_block(sheet, cursor_row, anchor_col, block_rows)
                        cursor_row += len(block_rows)
            # Only persist on success and never in preview mode: saving in
            # ``finally`` would overwrite the target with a partial workbook.
            raise_if_cancelled(should_stop)
            if request.dry_run:
                report.warn("预览模式：未保存任何文件。")
            else:
                output = request.output_path or request.target_path
                engine.save(output, backup=request.backup, warnings=report.warnings)
                report.output_path = output
        finally:
            engine.close()
    finally:
        pdf_io.cleanup_temp_dir(temp_dir)
    report.warn(f"共处理 {len(image_paths)} 张图片，写入 {report.written} 处。")
    return report


# ---------------------------------------------------------------------------
# Feature 2: text fill
# ---------------------------------------------------------------------------

def text_to_records(request: TextFillRequest) -> list[dict]:
    """Turn pasted text / a data file into normalised records."""
    if request.records:
        return list(request.records)
    if not request.text.strip():
        raise DataError("请输入要填写的文本或选择数据文件。")
    blocks = re.split(r"\n\s*\n|^\s*[-=—]{3,}\s*$", request.text, flags=re.M)
    blocks = [b for b in blocks if b.strip()]
    records: list[dict] = []
    for block in blocks:
        if request.extraction_rules:
            records.append(extract_fields(block, request.extraction_rules))
        else:
            records.append(parse_labeled_lines(block) or {"内容": clean_text(block)})
    return records


def fill_from_text(request: TextFillRequest, engine: OpenpyxlEngine | None = None,
                   should_stop=None) -> FillReport:
    report = FillReport(title="文字填表")
    records = text_to_records(request)
    if not records:
        raise DataError("没有可填写的数据。")
    if not request.target_path or not os.path.exists(request.target_path):
        raise DataError("请选择有效的目标表格文件。")

    eng = engine or OpenpyxlEngine()
    eng.open(request.target_path)
    try:
        sheet = request.sheet or eng.active()
        eng.set_active(sheet)
        header_map = eng.header_map(sheet, request.header_row)
        _warn_duplicate_target_headers(eng, sheet, request.header_row, report)
        plan = request.column_plan or default_plan(records, header_map)
        width = max(len(header_map), len(plan), 1)
        # Overwriting must start *below* the header row: writing at A1 would
        # replace the very headers the column mapping was resolved from.
        start_row = max(1, int(request.header_row or 1)) + 1
        if request.clear_sheet:
            ws = eng.worksheet(sheet)
            ws.delete_rows(1, ws.max_row)
            ws.delete_cols(1, ws.max_column)
            start_row = 1
        elif request.append:
            start_row = _append_start_row(eng, sheet)
        # Resolve the plan once, then reuse it for every record.
        build_row = row_writer_from_plan(plan, header_map, width)
        pending: list[list[object]] = []
        write_row = start_row
        skipped = 0
        for offset, record in enumerate(records):
            if offset % 200 == 0:
                raise_if_cancelled(should_stop)
            row = build_row(record)
            if not any(clean_text(value) for value in row):
                # validate_records() tells the user blank rows are skipped;
                # writing them anyway appended stray blank rows.  Check the
                # built row so mapping defaults still produce a real row.
                skipped += 1
                continue
            pending.append(row)
            report.add(FillRecord(
                target=f"{sheet}!{_col_letter(1)}{write_row}",
                value=" | ".join(str(v) for v in row),
                source=f"记录{offset + 1}", file=request.target_path,
            ))
            write_row += 1
        if skipped:
            report.warn(f"跳过 {skipped} 条空记录。")
        # One bulk write; a per-row call re-resolves the worksheet every time.
        if pending:
            eng.write_rows(sheet, start_row, pending)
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
        table = load_table(path, sheet=sheet, header_row=header_row)
        for message in table.warnings:
            if message not in combined.warnings:
                combined.warnings.append(message)
        if not combined.headers:
            # First table with headers: take it as-is instead of rebuilding
            # every row, which is what a single-source merge always hits.
            combined.headers = list(table.headers)
            combined.rows = list(table.rows)
            for position, head in enumerate(combined.headers):
                index.setdefault(head, []).append(position)
            continue
        # Union headers by occurrence, not just by name.
        seen: dict[str, int] = {}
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
                for row in combined.rows:
                    row.append("")
                placement.append(position)
        for row in table.rows:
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


def _token_spans(text: str, tokens: list[tuple[str, str, str]]) -> list[tuple[int, int, str, str]]:
    """Find placeholder spans, longest token first.

    ``tokens`` is ``(literal, key, replacement)``.  ``{{姓名}}`` must win over
    ``{姓名}`` (which is a substring of it), hence the length sort.  Returned
    spans are ``(start, end, key, replacement)``.
    """
    ordered = sorted(tokens, key=lambda item: -len(item[0]))
    spans: list[tuple[int, int, str, str]] = []
    cursor = 0
    while cursor < len(text):
        match = None
        for token, key, replacement in ordered:
            if token and text.startswith(token, cursor):
                match = (cursor, cursor + len(token), key, replacement)
                break
        if match is None:
            cursor += 1
            continue
        spans.append(match)
        cursor = match[1]
    return spans


def _replace_in_paragraph(paragraph,
                          tokens: list[tuple[str, str, str]]) -> list[str]:
    """Replace placeholders inside one paragraph, preserving run formatting.

    The old implementation flattened the whole paragraph into its first run,
    which silently dropped bold/colour/font settings for the rest of the text.
    Here only runs that actually overlap a placeholder are rewritten; every
    other run is left completely untouched.

    Returns the keys of the placeholders that were replaced, one entry per
    occurrence, so callers can report an accurate count.
    """
    runs = paragraph.runs
    if not runs:
        full = paragraph.text
        spans = _token_spans(full, tokens)
        if not spans:
            return []
        paragraph.add_run(_apply_spans(full, spans))
        return [span[2] for span in spans]

    texts = [run.text or "" for run in runs]
    full = "".join(texts)
    spans = _token_spans(full, tokens)
    if not spans:
        return []

    # Character range each run covers in the concatenated paragraph.
    ranges: list[tuple[int, int]] = []
    cursor = 0
    for text in texts:
        ranges.append((cursor, cursor + len(text)))
        cursor += len(text)

    replaced: list[str] = []
    for index, (start, end) in enumerate(ranges):
        overlapping = [span for span in spans if span[0] < end and span[1] > start]
        if not overlapping:
            continue
        parts: list[str] = []
        position = start
        while position < end:
            span = next((s for s in overlapping if s[0] <= position < s[1]), None)
            if span is None:
                parts.append(full[position])
                position += 1
                continue
            # The replacement is emitted by the run that starts the placeholder;
            # later runs inside the same placeholder drop their characters.
            if position == span[0]:
                parts.append(span[3])
                replaced.append(span[2])
            position = min(span[1], end)
        runs[index].text = "".join(parts)
    return replaced


def _apply_spans(text: str, spans: list[tuple[int, int, str, str]]) -> str:
    parts: list[str] = []
    cursor = 0
    for start, end, _key, replacement in spans:
        parts.append(text[cursor:start])
        parts.append(replacement)
        cursor = end
    parts.append(text[cursor:])
    return "".join(parts)


def _iter_docx_paragraphs(container):
    """Yield every paragraph of a Word document, including tables and headers.

    ``Document.paragraphs`` only covers the body, so placeholders inside a
    table cell, a nested table or a page header/footer used to be ignored even
    though users clearly expect them to be filled.

    Existing header/footer parts are checked via ``is_linked_to_previous``
    before touching them: reading ``section.even_page_header.paragraphs`` on a
    document that has none makes python-docx *create* six empty header/footer
    parts, which mutates the template and bloats the output.
    """
    seen: set[int] = set()

    def walk(parent):
        for paragraph in getattr(parent, "paragraphs", []):
            yield paragraph
        for table in getattr(parent, "tables", []):
            for row in table.rows:
                for cell in row.cells:
                    if id(cell) in seen:  # merged cells repeat the same object
                        continue
                    seen.add(id(cell))
                    yield from walk(cell)

    yield from walk(container)
    for section in getattr(container, "sections", []):
        for name in ("header", "footer", "first_page_header", "first_page_footer",
                     "even_page_header", "even_page_footer"):
            try:
                part = getattr(section, name, None)
                if part is None or part.is_linked_to_previous:
                    continue
            except Exception:  # noqa: BLE001 - malformed section definition
                continue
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


def _placeholder_tokens(mapping: dict[str, str]) -> list[tuple[str, str, str]]:
    return [(token, key, str(mapping[key]))
            for key in mapping
            for token in ("{{" + key + "}}", "{" + key + "}")]


def _replace_in_runs(container, mapping: dict[str, str]) -> dict[str, int]:
    """Replace ``{key}`` / ``{{key}}`` placeholders across a container's runs.

    ``container`` is anything exposing ``paragraphs`` (a docx ``Document`` /
    table cell / header, or a pptx ``TextFrame``).  Returns how many times each
    placeholder key was replaced.
    """
    if not mapping:
        return {}
    tokens = _placeholder_tokens(mapping)
    counts: dict[str, int] = {}
    for paragraph in container.paragraphs:
        if "{" not in (paragraph.text or ""):
            continue
        for key in _replace_in_paragraph(paragraph, tokens):
            counts[key] = counts.get(key, 0) + 1
    return counts


def _replace_in_docx(document, mapping: dict[str, str]) -> dict[str, int]:
    """Replace placeholders in body text, tables, headers and footers."""
    if not mapping:
        return {}
    tokens = _placeholder_tokens(mapping)
    counts: dict[str, int] = {}
    for paragraph in _iter_docx_paragraphs(document):
        if "{" not in (paragraph.text or ""):
            continue
        for key in _replace_in_paragraph(paragraph, tokens):
            counts[key] = counts.get(key, 0) + 1
    return counts


def _apply_docx(path: str, output: str, entries: list[MappingEntry],
                record_index: int, record: dict, report: FillReport,
                backup: bool = False, rows_key: str = "_rows") -> None:
    try:
        import docx  # type: ignore
    except Exception as exc:
        raise DataError("未安装 python-docx，无法写入 Word 文件。") from exc
    try:
        document = docx.Document(path)
    except Exception as exc:  # noqa: BLE001 - corrupt / not-a-docx package
        raise FillError(f"无法打开 Word 模板：{exc}") from exc
    # Collect every placeholder first and replace them in a single pass.  The
    # old code replaced one mapping at a time, so a value that itself looked
    # like ``{{other}}`` was replaced again by the next mapping (silent data
    # corruption).  One pass over the original text cannot recurse.
    placeholder_values: dict[str, str] = {}
    placeholder_entries: list[MappingEntry] = []
    effective: dict[str, int] = {}
    for entry in entries:
        ref = entry.target
        value = apply_transform(record.get(entry.source, entry.default), entry.transform)
        if ref.kind == "docx_table_cell":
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
            rows_data = record.get(rows_key) or []
            if not isinstance(rows_data, list) or not rows_data:
                continue
            if ref.row_start < 0 or ref.row_start >= len(table.rows):
                raise FillError(f"Word 表格{ref.table + 1} 起始行超出范围：{ref.row_start}")
            header = [cell.text for cell in table.rows[ref.row_start].cells]
            for r_offset, data_row in enumerate(rows_data):
                target_row = ref.row_start + 1 + r_offset
                if target_row >= len(table.rows):
                    table.add_row()
                cells = table.rows[target_row].cells
                for c_index, head in enumerate(header):
                    if c_index >= len(cells):
                        break
                    _set_docx_cell(cells[c_index], str(data_row.get(head, "")) if isinstance(data_row, dict) else (data_row[c_index] if c_index < len(data_row) else ""))
                report.add(FillRecord(target=ref.describe(), value="行" + str(r_offset + 1),
                                      source=entry.source, file=output))
        elif ref.kind == "docx_placeholder":
            if ref.placeholder in placeholder_values:
                report.warn(
                    f"Word 占位符 {{{{{ref.placeholder}}}}} 被多条映射使用，"
                    "只有最后一条的值会写入。")
            placeholder_values[ref.placeholder] = value
            placeholder_entries.append(entry)
            effective[ref.placeholder] = len(placeholder_entries) - 1
    if placeholder_values:
        counts = _replace_in_docx(document, placeholder_values)
        for index, entry in enumerate(placeholder_entries):
            key = entry.target.placeholder
            count = counts.get(key, 0)
            superseded = effective.get(key) != index
            report.add(FillRecord(
                target=entry.target.describe(),
                value=placeholder_values[key],
                source=entry.source, file=output,
                message=(f"替换 {count} 处" if count else "未找到占位符")
                if not superseded else "被后续同占位符映射覆盖，未写入"))
    save_with_backup(output, lambda tmp: document.save(tmp), backup=backup,
                     warnings=report.warnings)


def _apply_pptx(path: str, output: str, entries: list[MappingEntry],
                record_index: int, record: dict, report: FillReport,
                backup: bool = False) -> None:
    try:
        from pptx import Presentation  # type: ignore
    except Exception as exc:
        raise DataError("未安装 python-pptx，无法写入 PPT 文件。") from exc
    try:
        prs = Presentation(path)
    except Exception as exc:  # noqa: BLE001 - corrupt / not-a-pptx package
        raise FillError(f"无法打开 PowerPoint 模板：{exc}") from exc
    placeholder_values: dict[str, str] = {}
    placeholder_entries: list[MappingEntry] = []
    effective: dict[str, int] = {}
    for entry in entries:
        ref = entry.target
        value = apply_transform(record.get(entry.source, entry.default), entry.transform)
        if ref.kind == "pptx_table_cell":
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
        elif ref.kind == "pptx_placeholder":
            if ref.placeholder in placeholder_values:
                report.warn(
                    f"PPT 占位符 {{{{{ref.placeholder}}}}} 被多条映射使用，"
                    "只有最后一条的值会写入。")
            placeholder_values[ref.placeholder] = value
            placeholder_entries.append(entry)
            effective[ref.placeholder] = len(placeholder_entries) - 1
    if placeholder_values:
        counts: dict[str, int] = {}
        for slide in prs.slides:
            for shape in slide.shapes:
                for text_frame in _iter_pptx_text_frames(shape):
                    for key, number in _replace_in_runs(text_frame, placeholder_values).items():
                        counts[key] = counts.get(key, 0) + number
        for index, entry in enumerate(placeholder_entries):
            key = entry.target.placeholder
            count = counts.get(key, 0)
            superseded = effective.get(key) != index
            report.add(FillRecord(
                target=entry.target.describe(),
                value=placeholder_values[key],
                source=entry.source, file=output,
                message=(f"替换 {count} 处" if count else "未找到占位符")
                if not superseded else "被后续同占位符映射覆盖，未写入"))
    save_with_backup(output, lambda tmp: prs.save(tmp), backup=backup,
                     warnings=report.warnings)


def _set_pptx_cell(cell, text: str) -> None:
    """Write *text* into a PPT table cell without discarding its formatting.

    ``cell.text = ...`` rebuilds the text frame and drops the run font/colour
    of a formatted template cell; reusing the first paragraph/run keeps it.
    """
    paragraphs = cell.text_frame.paragraphs
    if not paragraphs:
        cell.text = text
        return
    first = paragraphs[0]
    for extra in paragraphs[1:]:
        for run in extra.runs:
            run.text = ""
    if first.runs:
        first.runs[0].text = text
        for run in first.runs[1:]:
            run.text = ""
    else:
        first.add_run().text = text


def _find_table_shape(slide, table_index: int):
    tables = [s for s in slide.shapes if getattr(s, "has_table", False) and s.has_table]
    if 0 <= table_index < len(tables):
        return tables[table_index]
    return None


def entries_for_target(entries: list[MappingEntry], target: str) -> list[MappingEntry]:
    """Keep only the mappings that apply to *target*.

    A mapping applies when its target kind matches the file extension and its
    ``file`` is either empty (any compatible target) or matches *target* by
    full path or basename.
    """
    base = os.path.basename(target)
    lower = target.lower()
    matched: list[MappingEntry] = []
    for entry in entries:
        kind_exts = KIND_EXTENSIONS.get(entry.target.kind)
        if kind_exts and not lower.endswith(kind_exts):
            continue
        ref_file = entry.target.file
        if not ref_file:
            matched.append(entry)
            continue
        if os.path.abspath(ref_file) == os.path.abspath(target) or os.path.basename(ref_file) == base:
            matched.append(entry)
    return matched


def _apply_xlsx(path: str, output: str, entries: list[MappingEntry],
                records: list[dict], report: FillReport,
                sheet_name: str = "", backup: bool = False,
                should_stop=None, rows_key: str = "_rows") -> None:
    eng = get_spreadsheet_engine("direct")
    eng.open(path)
    try:
        sheet = sheet_name or eng.active()
        # Buffer cell writes per worksheet and hand the engine one batched call
        # instead of a ``write_value`` per cell: that path re-resolved the
        # worksheet and re-parsed the coordinate for every single cell, which
        # dominated a column-wise fill of a large source table.
        pending: dict[str, list[tuple[int, int, object]]] = {}

        def flush() -> None:
            for target_sheet, cells in pending.items():
                eng.write_cells(target_sheet, cells)
            pending.clear()

        for index, record in enumerate(records):
            if index % 200 == 0:
                raise_if_cancelled(should_stop)
            for entry in entries:
                ref = entry.target
                value = apply_transform(record.get(entry.source, entry.default), entry.transform)
                target_sheet = ref.sheet or sheet
                if ref.kind == "xlsx_cell":
                    coord = ref.cell or "A1"
                    advance = ref.row if ref.row > 0 else 1
                    if index > 0:
                        coord = _advance_coord(coord, advance * index)
                    row_index, col_index = split_anchor(coord)
                    pending.setdefault(target_sheet, []).append(
                        (row_index, col_index, value))
                    report.add(FillRecord(target=f"{target_sheet}!{coord}", value=value,
                                          source=entry.source, file=output))
                elif ref.kind == "xlsx_rows":
                    # The whole source table is written once, not once per record.
                    if index > 0:
                        continue
                    rows = record.get(rows_key)
                    if not rows:
                        report.warn("没有可写入的行数据（_rows 为空）。")
                        continue
                    start_row, _ = split_anchor(ref.cell or "A1")
                    # Keep the on-sheet order: buffered cell writes land first.
                    flush()
                    written = eng.write_rows(target_sheet, start_row, rows)
                    report.add(FillRecord(target=ref.describe(), value=f"写入{written}行",
                                          source=entry.source, file=output))
                else:
                    raise FillError(f"不支持的目标类型：{ref.kind}")
        flush()
        eng.save(output, backup=backup, warnings=report.warnings)
    finally:
        eng.close()


def _advance_coord(coord: str, steps: int) -> str:
    if steps <= 0:
        return coord
    match = re.match(r"^(\$?[A-Za-z]{1,3})(\$?\d{1,7})$", coord)
    if not match:
        return coord
    prefix, row_part = match.group(1), match.group(2)
    row = int(re.sub(r"[^0-9]", "", row_part))
    if row + steps > _MAX_ROW:
        raise FillError(f"单元格行号超出 Excel 范围：{coord} + {steps}")
    return f"{prefix}{row + steps}"


def _planned_output(output_dir: str, target: str, index: int, total: int,
                    overwrite: bool, reserved: set[str]) -> tuple[str, bool]:
    """Return ``(output path, renamed)`` for one generated file.

    Protects two things that used to be silent data loss:

    * the source/template file itself (``target``), unless ``overwrite`` is on;
    * any file that already exists in the output folder, and any other output
      planned in this same run (two ``A/员工.xlsx`` and ``B/员工.xlsx`` used to
      write the same path, so the second silently replaced the first).
    """
    out = _batch_output(output_dir, os.path.basename(target), index, total)
    if os.path.abspath(out) == os.path.abspath(target) and not overwrite:
        stem, ext = os.path.splitext(os.path.basename(target))
        suffix = f"_{index + 1:03d}" if total > 1 else ""
        out = os.path.join(output_dir, f"{stem}{suffix}_filled{ext}")
    unique = _unique_output(out, reserved, overwrite)
    return unique, unique != out


def _unique_output(path: str, reserved: set[str], overwrite: bool) -> str:
    """Pick a path that does not clobber an existing file or a planned one."""
    def taken(candidate: str) -> bool:
        absolute = os.path.abspath(candidate)
        if absolute in reserved:
            return True
        # Even with overwrite=True two outputs of this run must not share a
        # name; only files that existed before the run may be replaced.
        return not overwrite and os.path.exists(candidate)

    if not taken(path):
        reserved.add(os.path.abspath(path))
        return path
    stem, ext = os.path.splitext(path)
    counter = 2
    while True:
        candidate = f"{stem}-{counter}{ext}"
        if not taken(candidate):
            reserved.add(os.path.abspath(candidate))
            return candidate
        counter += 1


def fill_cross_files(request: CrossFillRequest, should_stop=None) -> FillReport:
    report = FillReport(title="跨文件填表")
    if not request.source_paths:
        raise DataError("请选择至少一个源文件。")
    if not request.target_paths:
        raise DataError("请选择至少一个目标文件。")
    if not request.mappings:
        raise DataError("请至少添加一条字段映射。")
    # Fail with the file name instead of a bare FileNotFoundError from the copy
    # step (a target can be deleted between the file picker and the run).
    missing = [path for path in request.target_paths if not os.path.isfile(path)]
    if missing:
        raise DataError(f"目标文件不存在：{missing[0]}")

    sources = merge_sources(request.source_paths, request.source_sheet, request.source_header_row)
    records = sources.as_records()
    if not records:
        raise DataError("源文件没有数据行。")
    for message in sources.warnings:
        report.warn(message)
    # Make the raw row set available to "fill rows" targets (xlsx_rows / table_rows).
    raw_rows = [list(row) for row in sources.rows]
    # A source column could itself be called ``_rows``; pick a key that does not
    # collide so that column's data is never overwritten by the row payload.
    rows_key = "_rows"
    while rows_key in (records[0] if records else {}):
        rows_key = "_" + rows_key
    for record in records:
        record[rows_key] = raw_rows
    report.warn(f"源数据：{len(records)} 行 / {len(sources.headers)} 列。")

    output_dir = request.output_dir or os.path.dirname(request.target_paths[0]) or "."

    if request.dry_run:
        planned: list[str] = []
        for target in request.target_paths:
            entries = entries_for_target(request.mappings, target)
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
        raise FillError(f"无法创建输出目录：{output_dir}（{exc}）") from exc
    reserved: set[str] = set()
    renamed: list[str] = []

    def plan(target: str, index: int, total: int) -> str:
        out, changed = _planned_output(
            output_dir, target, index, total, request.overwrite, reserved)
        if changed and len(renamed) < 5:
            renamed.append(f"{os.path.basename(target)} → {os.path.basename(out)}")
        return out

    for target in request.target_paths:
        raise_if_cancelled(should_stop)
        base = os.path.basename(target)
        lower = target.lower()
        entries = entries_for_target(request.mappings, target)
        if not entries:
            report.warn(f"跳过 {base}：没有适用于该目标的映射。")
            continue
        if lower.endswith(".docm"):
            # python-docx rejects macro-enabled Word files with "not a Word
            # file"; report that clearly instead of letting a ValueError escape.
            raise FillError(
                f"{base} 是宏启用的 Word 文档（.docm），暂不支持；"
                "请在 Word 中另存为 .docx 后再填。")
        if lower.endswith(".pptm"):
            # python-pptx silently drops vbaProject.bin when saving, which
            # would strip the presentation's macros.
            raise FillError(
                f"{base} 是宏启用的 PowerPoint 文档（.pptm），暂不支持；"
                "请在 PowerPoint 中另存为 .pptx 后再填。")
        try:
            if lower.endswith((".xlsx", ".xlsm", ".xltx", ".xltm")):
                out = plan(target, 0, 1)
                _copy_to_output(target, out, report.warnings)
                _apply_xlsx(target, out, entries, records, report,
                            sheet_name=request.sheet_for_target,
                            backup=os.path.abspath(out) == os.path.abspath(target),
                            should_stop=should_stop, rows_key=rows_key)
            elif lower.endswith((".docx", ".docm")):
                used = records if request.batch_by_row else [records[0]]
                for index, record in enumerate(used):
                    raise_if_cancelled(should_stop)
                    out = plan(target, index, len(used))
                    _copy_to_output(target, out, report.warnings)
                    _apply_docx(target, out, entries, index, record, report,
                                backup=os.path.abspath(out) == os.path.abspath(target),
                                rows_key=rows_key)
            elif lower.endswith((".pptx", ".pptm")):
                used = records if request.batch_by_row else [records[0]]
                for index, record in enumerate(used):
                    raise_if_cancelled(should_stop)
                    out = plan(target, index, len(used))
                    _copy_to_output(target, out, report.warnings)
                    _apply_pptx(target, out, entries, index, record, report,
                                backup=os.path.abspath(out) == os.path.abspath(target))
            else:
                report.warn(f"跳过不支持的目标文件：{base}")
        except CancelledError:
            raise
        except AppError as exc:
            # Name the failing file: a batch of twenty templates otherwise
            # reports only "Word 表格序号超出范围" with no way to tell which one.
            raise FillError(f"{base} 填写失败：{exc}") from exc

    if renamed:
        more = "" if len(renamed) < 5 else " 等"
        report.warn(
            "为避免覆盖已有文件或互相覆盖，以下输出已自动改名："
            + "；".join(renamed) + more)
    report.output_path = output_dir
    report.warn(f"已生成 {len(request.target_paths)} 个目标文件于 {output_dir}")
    return report


# ---------------------------------------------------------------------------
# Preview helpers (used by the GUI)
# ---------------------------------------------------------------------------

def preview_image(image_path: str, ocr_engine: OcrEngine | None = None,
                  engine_pref: str = "auto") -> dict:
    engine = ocr_engine or get_ocr_engine(engine_pref)
    result, prepared = engine.recognize_with_image(image_path)
    words = result.words_as_tuples()
    grid = build_grid_from_ocr(prepared, words)
    if not grid.used_lines and not grid.cells:
        grid = cluster_words_to_grid(words)
    return {
        "path": image_path,
        "text": result.text,
        "words": [(w.text, w.x, w.y, w.w, w.h) for w in result.words],
        "engine": result.engine,
        "elapsed": result.elapsed,
        "rows": grid.rows,
        "cols": grid.cols,
        "used_lines": grid.used_lines,
        "matrix": grid.matrix(),
    }
