"""Read source material (xlsx / csv / txt / json / docx / pptx / pdf) into models.

Everything here is read-only; writing is handled by the engines.
"""

from __future__ import annotations

import csv
import json
import os
import re
from dataclasses import dataclass, field

from . import pdf_io
from .errors import DataError, raise_if_cancelled
from .mapping import parse_labeled_lines
from .spreadsheet import get_spreadsheet_engine, open_for_reading
from .utils import clean_text, detect_delimiter, norm_header, text_encodings


# ---------------------------------------------------------------------------
# Structured table model
# ---------------------------------------------------------------------------

@dataclass
class TableData:
    headers: list[str] = field(default_factory=list)
    rows: list[list[object]] = field(default_factory=list)
    source: str = ""
    # Non-fatal problems found while loading (e.g. duplicate headers).
    warnings: list[str] = field(default_factory=list)

    def duplicate_headers(self) -> list[str]:
        """Return header names that appear more than once (normalised).

        ``姓名 | 部门 | 姓名`` is a valid spreadsheet but not a valid dict:
        converting it by name would silently drop one of the columns.
        """
        seen: set[str] = set()
        duplicated: list[str] = []
        for head in self.headers:
            text = str(head).strip()
            key = norm_header(text) or text
            if key in seen and text not in duplicated:
                duplicated.append(text)
            seen.add(key)
        return duplicated

    def record_keys(self) -> list[str]:
        """Stable, unique keys for :meth:`as_records` — one per column.

        The first ``姓名`` keeps its name, later duplicates become ``姓名_2``,
        ``姓名_3``… so every column survives the conversion while existing
        mappings (which reference ``姓名``) keep working against the first one.
        """
        keys: list[str] = []
        used: set[str] = set()
        next_suffix: dict[str, int] = {}
        for index, head in enumerate(self.headers, start=1):
            base = str(head).strip() or f"列{index}"
            key = base
            suffix = next_suffix.get(base, 2)
            while key in used:
                key = f"{base}_{suffix}"
                suffix += 1
            next_suffix[base] = suffix
            used.add(key)
            keys.append(key)
        return keys

    def as_records(self, should_stop=None) -> list[dict]:
        keys = self.record_keys()
        duplicated = self.duplicate_headers()
        if duplicated:
            message = (
                f"表头重复：{'、'.join(duplicated)}。"
                "所有列的数据都会保留，重复列按“名称_2”区分；"
                "按表头名映射时默认使用第一列。")
            if message not in self.warnings:
                self.warnings.append(message)
        records: list[dict] = []
        for index, row in enumerate(self.rows):
            if index % 500 == 0:
                raise_if_cancelled(should_stop)
            record = dict(zip(keys, row))
            for key in keys[len(row):]:
                record[key] = ""
            records.append(record)
        return records

    def __len__(self) -> int:
        return len(self.rows)


def _pad_ragged_table(headers: list[str], rows: list[list[object]],
                      source: str) -> TableData:
    """Keep values in data rows that are wider than the declared header row.

    CSV/JSON files in the wild are not always rectangular.  Iterating only the
    header names used to silently discard every extra cell on the right.  Add
    clearly named columns for those positions instead and expose short rows as
    empty strings so all downstream code sees a rectangular table.
    """
    # Loaders own these lists. Pad them in place without duplicating all rows.
    original_width = len(headers)
    width = max(original_width, max(map(len, rows), default=0))
    used = set(headers)
    while len(headers) < width:
        index = len(headers) + 1
        name = f"列{index}"
        while name in used:
            name += "_"
        used.add(name)
        headers.append(name)
    for row in rows:
        if len(row) < width:
            row.extend([""] * (width - len(row)))
    warnings: list[str] = []
    if len(headers) > original_width:
        warnings.append(
            f"部分数据行比表头多 {len(headers) - original_width} 列，"
            "已按列顺序补全表头，请核对列对应关系。")
    return TableData(headers=headers, rows=rows, source=source, warnings=warnings)


# ---------------------------------------------------------------------------
# Delimited text
# ---------------------------------------------------------------------------

def load_delimited(path: str, encoding: str | None = None, delimiter: str | None = None,
                   header_row: int = 1, should_stop=None) -> TableData:
    """Stream logical CSV records, retaining embedded line breaks."""
    header_row = max(1, header_row)
    for enc in text_encodings(path, encoding):
        try:
            with open(path, "r", encoding=enc) as fh:
                delim = delimiter
                if not delim:
                    delim = detect_delimiter(fh.read(65536), header_row)
                    fh.seek(0)
                headers = []
                rows = []
                logical_row = 0
                for index, row in enumerate(csv.reader(fh, delimiter=delim)):
                    if index % 500 == 0:
                        raise_if_cancelled(should_stop)
                    if not any(map(str.strip, row)):
                        continue
                    logical_row += 1
                    if logical_row == header_row:
                        headers = [clean_text(cell) or f"列{i}"
                                   for i, cell in enumerate(row, start=1)]
                    elif logical_row > header_row:
                        rows.append(row)
        except UnicodeError:
            continue
        except (csv.Error, OSError, LookupError, TypeError) as exc:
            raise DataError(f"无法读取分隔文本 {os.path.basename(path)}：{exc}") from exc
        if not logical_row:
            raise DataError(f"文件没有可用的数据行：{path}")
        if not headers:
            raise DataError(f"表头行 {header_row} 超出文件范围：{path}")
        return _pad_ragged_table(headers, rows, path)
    raise DataError(f"无法识别文件编码：{path}")


def load_json_table(path: str, should_stop=None) -> TableData:
    raise_if_cancelled(should_stop)
    try:
        with open(path, "r", encoding="utf-8-sig") as fh:
            data = json.load(fh)
    except (json.JSONDecodeError, UnicodeDecodeError) as exc:
        raise DataError(f"JSON 解析失败：{exc}") from exc
    except OSError as exc:
        raise DataError(f"无法读取 JSON 文件：{exc}") from exc
    if isinstance(data, dict):
        # {"headers": [...], "rows": [[...]]} or {"name": "value", ...}
        if "rows" in data:
            raw_rows = data["rows"]
            raw_headers = data.get("headers", [])
            if not isinstance(raw_rows, list) or not isinstance(raw_headers, list):
                raise DataError("JSON 中的 headers 和 rows 必须是数组。")
            headers = [str(h) for h in raw_headers]
            known = set(headers)
            for index, item in enumerate(raw_rows):
                if index % 500 == 0:
                    raise_if_cancelled(should_stop)
                if isinstance(item, dict):
                    for key in item:
                        if key not in known:
                            known.add(key)
                            headers.append(key)
            rows: list[list[object]] = []
            for index, item in enumerate(raw_rows):
                if index % 500 == 0:
                    raise_if_cancelled(should_stop)
                if isinstance(item, dict):
                    rows.append([item.get(head, "") for head in headers])
                elif isinstance(item, (list, tuple)):
                    # Preserve list rows as-is; selecting by `headers` here
                    # would keep only the first cell (or nest the whole row).
                    rows.append(list(item))
                else:
                    rows.append([item])
            if not headers:
                width = max((len(r) for r in rows), default=0)
                headers = [f"列{i + 1}" for i in range(width)]
            return _pad_ragged_table(headers, rows, path)
        data = [data]
    if not isinstance(data, list) or not data:
        raise DataError("JSON 顶层应为数组或带 rows 的对象。")
    if all(isinstance(item, dict) for item in data):
        headers = list(dict.fromkeys(key for item in data for key in item))
        rows = []
        for index, item in enumerate(data):
            if index % 500 == 0:
                raise_if_cancelled(should_stop)
            rows.append([item.get(h, "") for h in headers])
        return TableData(headers, rows, path)
    rows = [item if isinstance(item, list) else [item] for item in data]
    width = max(len(r) for r in rows)
    return _pad_ragged_table([f"列{i + 1}" for i in range(width)], rows, path)


# ---------------------------------------------------------------------------
# Spreadsheets
# ---------------------------------------------------------------------------

def load_spreadsheet(path: str, sheet: str = "", header_row: int = 1,
                     engine: str = "direct", should_stop=None) -> TableData:
    # Reading never needs a live Office instance; the direct engine avoids
    # launching Excel/WPS just to inspect a workbook.  It also opens read-only,
    # which streams the sheet instead of building a Cell object per coordinate.
    raise_if_cancelled(should_stop)
    grid = None
    if engine == "direct":
        eng = open_for_reading(path)
    else:
        eng = get_spreadsheet_engine(engine)
        eng.open(path)
    try:
        names = eng.sheets()
        target = sheet or names[0]
        if target not in names:
            raise DataError(f"找不到工作表：{target}")
        header_row = max(1, int(header_row or 1))
        if engine == "direct":
            # Exports may omit <dimension>, report only A1, or count a
            # formatted region extending to the last row. Let openpyxl infer
            # each row's actual width and stream sparse gaps as empty tuples.
            ws = eng.worksheet(target)
            ws.reset_dimensions()
            grid = ws.iter_rows(min_row=header_row, values_only=True)
        else:
            max_row, max_col = eng.dims(target)
            grid = iter(eng.read_block(target, header_row, 1, max_row, max_col))
        header_cells = next(grid, None)
        if header_cells is None:
            if header_row > 1:
                raise DataError(f"表头行 {header_row} 超出工作表范围：{target}")
            return TableData([], [], path)
        headers = [clean_text(value) for value in header_cells]
        while headers and not headers[-1]:
            headers.pop()
        headers = [head or f"列{c}" for c, head in enumerate(headers, start=1)]
        rows = []
        for index, row in enumerate(grid):
            if index % 500 == 0:
                raise_if_cancelled(should_stop)
            if row and any(value is not None and str(value).strip() for value in row):
                # A style on XFD in one row must not expand every other row
                # to 16,384 cells. Keep blanks between actual values.
                values = list(row)
                while values and values[-1] is None:
                    values.pop()
                rows.append(values)
        # Missing cells in Excel are None, including those beyond the last
        # explicit cell of a short row. Preserve that contract for callers.
        width = max(len(headers), max(map(len, rows), default=0))
        headers.extend(f"列{col}" for col in range(len(headers) + 1, width + 1))
        for index, row in enumerate(rows):
            if index % 500 == 0:
                raise_if_cancelled(should_stop)
            if len(row) < width:
                row.extend([None] * (width - len(row)))
        return TableData(headers, rows, path)
    finally:
        if engine == "direct" and grid is not None:
            grid.close()
        eng.close()


# ---------------------------------------------------------------------------
# Unified loader
# ---------------------------------------------------------------------------

def load_table(path: str, sheet: str = "", header_row: int = 1,
               encoding: str | None = None, should_stop=None) -> TableData:
    if not os.path.exists(path):
        raise DataError(f"文件不存在：{path}")
    lower = path.lower()
    if lower.endswith((".xlsx", ".xlsm", ".xltx", ".xltm")):
        return load_spreadsheet(path, sheet=sheet, header_row=header_row,
                                should_stop=should_stop)
    if lower.endswith((".csv", ".tsv", ".txt")):
        return load_delimited(path, encoding=encoding, header_row=header_row,
                              should_stop=should_stop)
    if lower.endswith(".json"):
        return load_json_table(path, should_stop=should_stop)
    if lower.endswith(".pdf"):
        return load_pdf_table(path, should_stop=should_stop)
    raise DataError(f"不支持的源文件类型：{os.path.basename(path)}")


def load_pdf_table(path: str, should_stop=None) -> TableData:
    """Read a text-based PDF as a table.

    Paragraphs containing ``label: value`` pairs become columns; otherwise the
    whole document is exposed as a single ``内容`` column.  Scanned PDFs have no
    text layer and must go through the image/OCR tab instead.
    """
    text = pdf_io.extract_pdf_text(path, should_stop=should_stop)
    if not text.strip():
        raise DataError(
            "PDF 中没有可提取的文字（可能是扫描件）。"
            "请改用「图片识别填表」并选择该 PDF，程序会自动按页 OCR。")
    blocks = [block for block in re.split(r"\n\s*\n", text) if block.strip()]
    parsed = [parse_labeled_lines(block) for block in blocks]
    meaningful = [item for item in parsed if item]
    if meaningful:
        headers: list[str] = []
        for item in meaningful:
            for key in item:
                if key not in headers:
                    headers.append(key)
        rows = [[item.get(head, "") for head in headers] for item in meaningful]
        return TableData(headers, rows, path)
    lines = [clean_text(line) for line in text.splitlines() if clean_text(line)]
    return TableData(["内容"], [[line] for line in lines], path)


# ---------------------------------------------------------------------------
# Word / PowerPoint models (for cross-file fill targets)
# ---------------------------------------------------------------------------

@dataclass
class DocxModel:
    path: str
    paragraphs: list[str] = field(default_factory=list)
    tables: list[list[list[str]]] = field(default_factory=list)

    @property
    def table_count(self) -> int:
        return len(self.tables)


@dataclass
class SlideModel:
    index: int
    shapes: list[tuple[str, str]] = field(default_factory=list)
    tables: list[list[list[str]]] = field(default_factory=list)


@dataclass
class PptxModel:
    path: str
    slides: list[SlideModel] = field(default_factory=list)


def load_docx(path: str) -> DocxModel:
    try:
        import docx  # type: ignore
    except Exception as exc:
        raise DataError("未安装 python-docx，无法读取 Word 文件。") from exc
    document = docx.Document(path)
    model = DocxModel(path=os.path.abspath(path))
    model.paragraphs = [p.text for p in document.paragraphs]
    for table in document.tables:
        rows: list[list[str]] = []
        for row in table.rows:
            rows.append([cell.text for cell in row.cells])
        model.tables.append(rows)
    return model


def load_pptx(path: str) -> PptxModel:
    try:
        from pptx import Presentation  # type: ignore
    except Exception as exc:
        raise DataError("未安装 python-pptx，无法读取 PPT 文件。") from exc
    prs = Presentation(path)
    model = PptxModel(path=os.path.abspath(path))
    for i, slide in enumerate(prs.slides):
        slide_model = SlideModel(index=i)
        for shape in slide.shapes:
            name = shape.name or f"形状{i}"
            if shape.has_text_frame:
                text = "\n".join(p.text for p in shape.text_frame.paragraphs)
                slide_model.shapes.append((name, text))
            if getattr(shape, "has_table", False) and shape.has_table:
                tbl = shape.table
                rows = [[cell.text for cell in row.cells] for row in tbl.rows]
                slide_model.tables.append(rows)
        model.slides.append(slide_model)
    return model
