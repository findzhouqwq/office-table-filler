"""Read source material (xlsx / csv / txt / json / docx / pptx / pdf) into models.

Everything here is read-only; writing is handled by the engines.
"""

from __future__ import annotations

import csv
import io
import json
import os
import re
from dataclasses import dataclass, field

from . import pdf_io
from .errors import DataError
from .mapping import parse_labeled_lines
from .spreadsheet import get_spreadsheet_engine, open_for_reading
from .utils import (clean_text, detect_delimiter, norm_header, read_text_file,
                    split_lines)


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
        for index, head in enumerate(self.headers, start=1):
            # Blank headers are already displayed as 列N, so they are not
            # ambiguous and must not produce a "表头重复：。" warning.
            text = str(head).strip() or f"列{index}"
            key = norm_header(text) or text
            if key in seen and text not in duplicated:
                duplicated.append(text)
            seen.add(key)
        return duplicated

    def record_keys(self, width: int = 0) -> list[str]:
        """Stable, unique keys for :meth:`as_records` — one per column.

        The first ``姓名`` keeps its name, later duplicates become ``姓名_2``,
        ``姓名_3``… so every column survives the conversion while existing
        mappings (which reference ``姓名``) keep working against the first one.

        *width* lets a row that is wider than the header keep its extra cells
        as ``列N`` instead of silently dropping them.
        """
        keys: list[str] = []
        used: set[str] = set()
        count = max(len(self.headers), int(width or 0))
        for index in range(1, count + 1):
            head = self.headers[index - 1] if index <= len(self.headers) else f"列{index}"
            base = str(head).strip() or f"列{index}"
            key = base
            suffix = 2
            while key in used:
                key = f"{base}_{suffix}"
                suffix += 1
            used.add(key)
            keys.append(key)
        return keys

    def as_records(self) -> list[dict]:
        width = max((len(row) for row in self.rows), default=0)
        keys = self.record_keys(width)
        if width > len(self.headers):
            message = (
                f"有数据行的列数（{width}）多于表头（{len(self.headers)}），"
                "多出的列已按“列N”保留。")
            if message not in self.warnings:
                self.warnings.append(message)
        duplicated = self.duplicate_headers()
        if duplicated:
            message = (
                f"表头重复：{'、'.join(duplicated)}。"
                "所有列的数据都会保留，重复列按“名称_2”区分；"
                "按表头名映射时默认使用第一列。")
            if message not in self.warnings:
                self.warnings.append(message)
        records: list[dict] = []
        for row in self.rows:
            record = {}
            for i, key in enumerate(keys):
                record[key] = row[i] if i < len(row) else ""
            records.append(record)
        return records

    def __len__(self) -> int:
        return len(self.rows)


# ---------------------------------------------------------------------------
# Delimited text
# ---------------------------------------------------------------------------

def load_delimited(path: str, encoding: str | None = None, delimiter: str | None = None,
                   header_row: int = 1) -> TableData:
    text = read_text_file(path, encoding)
    if not text.strip():
        raise DataError(f"文件为空：{path}")
    delim = delimiter or detect_delimiter(text)
    # Hand the whole text to csv.reader: splitting on newlines first would cut
    # quoted cells that legitimately contain line breaks in two.
    try:
        rows = list(csv.reader(io.StringIO(text), delimiter=delim))
    except csv.Error as exc:
        # e.g. "field larger than field limit" for a >128 KB cell; surfacing a
        # raw _csv.Error would show a traceback in the GUI.
        raise DataError(f"CSV 解析失败：{exc}") from exc
    rows = [r for r in rows if any(str(c).strip() for c in r)]
    if not rows:
        raise DataError(f"文件没有可用的数据行：{path}")
    if header_row <= 1:
        headers = [clean_text(c) or f"列{i + 1}" for i, c in enumerate(rows[0])]
        data = rows[1:]
    else:
        if header_row > len(rows):
            raise DataError(
                f"表头行 {header_row} 超出文件范围（共 {len(rows)} 行）：{path}")
        headers = [clean_text(c) or f"列{i + 1}" for i, c in enumerate(rows[header_row - 1])]
        data = rows[header_row:]
    # A data row can be wider than the header row (ragged CSV).  Without the
    # padding the extra cells would be dropped when rows become records.
    width = max([len(headers)] + [len(row) for row in data])
    used = set(headers)
    next_index = len(headers) + 1
    while len(headers) < width:
        name = f"列{next_index}"
        while name in used:
            next_index += 1
            name = f"列{next_index}"
        headers.append(name)
        used.add(name)
        next_index += 1
    return TableData(headers=headers, rows=[list(r) for r in data], source=path)


def load_json_table(path: str) -> TableData:
    try:
        with open(path, "r", encoding="utf-8-sig") as fh:
            data = json.load(fh)
    except json.JSONDecodeError as exc:
        raise DataError(f"JSON 解析失败：{exc}") from exc
    except OSError as exc:
        raise DataError(f"无法读取 JSON 文件：{exc}") from exc
    if isinstance(data, dict):
        # {"headers": [...], "rows": [[...]]} or {"name": "value", ...}
        if "rows" in data:
            raw_rows = data.get("rows") or []
            if not isinstance(raw_rows, list):
                raise DataError("JSON 中的 rows 必须是数组。")
            raw_headers = data.get("headers", [])
            if not isinstance(raw_headers, list):
                raise DataError("JSON 中的 headers 必须是数组。")
            headers = [str(h) for h in raw_headers]
            if not headers and raw_rows and all(isinstance(r, dict) for r in raw_rows):
                for item in raw_rows:
                    for key in item:
                        if str(key) not in headers:
                            headers.append(str(key))
            rows = [[r if not isinstance(r, dict) else r.get(h, "") for h in headers]
                    for r in raw_rows]
            if not headers:
                width = max((len(r) for r in raw_rows if isinstance(r, list)), default=0)
                headers = [f"列{i + 1}" for i in range(width)]
            return TableData(headers, rows, path)
        data = [data]
    if not isinstance(data, list) or not data:
        raise DataError("JSON 顶层应为数组或带 rows 的对象。")
    if all(isinstance(item, dict) for item in data):
        headers: list[str] = []
        for item in data:
            for key in item:
                if key not in headers:
                    headers.append(str(key))
        rows = [[item.get(h, "") for h in headers] for item in data]
        return TableData(headers, rows, path)
    rows = [item if isinstance(item, list) else [item] for item in data]
    width = max(len(r) for r in rows)
    return TableData([f"列{i + 1}" for i in range(width)], rows, path)


# ---------------------------------------------------------------------------
# Spreadsheets
# ---------------------------------------------------------------------------

def load_spreadsheet(path: str, sheet: str = "", header_row: int = 1,
                     engine: str = "direct") -> TableData:
    # Reading never needs a live Office instance; the direct engine avoids
    # launching Excel/WPS just to inspect a workbook.  It also opens read-only,
    # which streams the sheet instead of building a Cell object per coordinate.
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
        max_row, max_col = eng.dims(target)
        if max_col <= 0:
            return TableData([], [], path)
        # Read the header and body in a single bulk call.  The previous
        # per-cell ``cell_value`` loop re-resolved the worksheet and parsed a
        # coordinate string for every cell, which dominates load time for large
        # sheets on low-end machines.
        end_row = max(max_row, header_row)
        grid = eng.read_block(target, header_row, 1, end_row, max_col)
        header_cells = grid[0] if grid else []
        headers = [clean_text(value) or f"列{c}"
                   for c, value in enumerate(header_cells, start=1)]
        rows: list[list[object]] = []
        for row in grid[1:]:
            if all(v is None or str(v).strip() == "" for v in row):
                continue
            rows.append(row)
        return TableData(headers, rows, path)
    finally:
        eng.close()


# ---------------------------------------------------------------------------
# Unified loader
# ---------------------------------------------------------------------------

def load_table(path: str, sheet: str = "", header_row: int = 1,
               encoding: str | None = None) -> TableData:
    if not os.path.exists(path):
        raise DataError(f"文件不存在：{path}")
    lower = path.lower()
    if lower.endswith((".xlsx", ".xlsm", ".xltx", ".xltm")):
        return load_spreadsheet(path, sheet=sheet, header_row=header_row)
    if lower.endswith(".csv"):
        return load_delimited(path, encoding=encoding, header_row=header_row)
    if lower.endswith((".tsv", ".txt")):
        return load_delimited(path, encoding=encoding, header_row=header_row)
    if lower.endswith(".json"):
        return load_json_table(path)
    if lower.endswith(".pdf"):
        return load_pdf_table(path)
    raise DataError(f"不支持的源文件类型：{os.path.basename(path)}")


def load_pdf_table(path: str) -> TableData:
    """Read a text-based PDF as a table.

    Paragraphs containing ``label: value`` pairs become columns; otherwise the
    whole document is exposed as a single ``内容`` column.  Scanned PDFs have no
    text layer and must go through the image/OCR tab instead.
    """
    text = pdf_io.extract_pdf_text(path)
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


