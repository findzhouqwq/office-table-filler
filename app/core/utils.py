"""Small, dependency-light helpers shared across the core layer."""

from __future__ import annotations

import datetime as _dt
import functools
import os
import re
import unicodedata
from typing import Iterable, Sequence

from .errors import DataError

# ---------------------------------------------------------------------------
# Text helpers
# ---------------------------------------------------------------------------

_WS_RE = re.compile(r"[ \t\u3000]+")


def clean_text(value: object) -> str:
    """Collapse whitespace/newlines and strip unicode control noise."""
    if value is None:
        return ""
    text = str(value)
    text = unicodedata.normalize("NFKC", text)
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = _WS_RE.sub(" ", text)
    if "\n" not in text:
        return text.strip()
    text = "\n".join(line.strip() for line in text.split("\n"))
    return text.strip()


def flatten_text(value: object) -> str:
    """Like :func:`clean_text` but with no line breaks at all."""
    return clean_text(value).replace("\n", " ")


# Header punctuation that never distinguishes two real headers.
_HEADER_NOISE_RE = re.compile(r"[\s:：_\-—/\\()（）\[\]【】]+")


def _squash_header(text: str) -> str:
    return _HEADER_NOISE_RE.sub("", text).lower()


@functools.lru_cache(maxsize=4096)
def _norm_header_cached(text: str) -> str:
    return _squash_header(flatten_text(text))


def norm_header(value: object) -> str:
    """Normalise a header so ``" 姓名 "`` and ``"姓名"`` compare equal.

    The same handful of header strings is normalised over and over (once per
    column per row while a fill runs), and the pass is a unicode NFKC
    normalisation plus a regex; caching the string results makes the repeated
    work a dict lookup.
    """
    if isinstance(value, str):
        return _norm_header_cached(value)
    return _squash_header(flatten_text(value))


# ---------------------------------------------------------------------------
# Number helpers
# ---------------------------------------------------------------------------

_NUM_RE = re.compile(r"-?\+?\d[\d,]*(?:\.\d+)?%?")


def parse_number(value: object) -> tuple[float | None, str]:
    """Return ``(number, raw_text)`` for the first number found in *value*.

    Full-width digits and Chinese units are normalised. ``None`` is returned
    when no number is present.
    """
    if value is None:
        return None, ""
    if isinstance(value, bool):
        return None, ""
    if isinstance(value, (int, float)):
        return float(value), str(value)
    text = unicodedata.normalize("NFKC", str(value))
    m = _NUM_RE.search(text)
    if not m:
        return None, text
    raw = m.group(0)
    try:
        number = float(raw.replace(",", "").rstrip("%"))
    except ValueError:
        return None, text
    if raw.endswith("%"):
        number /= 100.0
    return number, raw


def to_number(value: object, default: object = None):
    """Coerce *value* to int/float when it contains a number, else ``default``."""
    number, _ = parse_number(value)
    if number is None:
        return default
    if float(number).is_integer() and abs(number) < 1e15:
        return int(number)
    return number


def looks_numeric(value: object) -> bool:
    return parse_number(value)[0] is not None


# ---------------------------------------------------------------------------
# Transform helpers (used by mapping rules)
# ---------------------------------------------------------------------------

_TRANSFORMS = {
    "text": lambda v: flatten_text(v),
    "raw": lambda v: v if v is None else str(v),
    "upper": lambda v: flatten_text(v).upper(),
    "lower": lambda v: flatten_text(v).lower(),
    "title": lambda v: flatten_text(v).title(),
    "number": lambda v: to_number(v, ""),
    "percent": lambda v: to_number(v, ""),
    "strip": lambda v: clean_text(v),
}


def apply_transform(value: object, transform: str = "text") -> str:
    """Apply a named transform to a value.

    Unknown transforms fall back to plain text so a typo never crashes a fill.
    """
    fn = _TRANSFORMS.get(transform)
    if fn is None:
        return flatten_text(value)
    return str(fn(value))


# ---------------------------------------------------------------------------
# File / encoding helpers
# ---------------------------------------------------------------------------

def text_encodings(path: str, encoding: str | None = None) -> tuple[str, ...]:
    """Include Excel's UTF-16 Unicode text export when a BOM is present."""
    if encoding:
        return (encoding,)
    try:
        with open(path, "rb") as fh:
            prefix = fh.read(4)
    except OSError as exc:
        raise DataError(f"无法读取文件：{exc}") from exc
    if prefix.startswith((b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff")):
        return ("utf-32",)
    if prefix.startswith((b"\xff\xfe", b"\xfe\xff")):
        return ("utf-16",)
    return ("utf-8-sig", "gb18030", "big5", "cp1252", "latin-1")


def read_text_file(path: str, encoding: str | None = None) -> str:
    """Read a text file, tolerating the encodings common on Chinese Windows."""
    for enc in text_encodings(path, encoding):
        try:
            with open(path, "r", encoding=enc) as fh:
                return fh.read()
        except UnicodeDecodeError:
            continue
        except (OSError, LookupError) as exc:
            raise DataError(f"无法读取文件：{exc}") from exc
    raise DataError(f"无法识别文件编码：{path}")


def detect_delimiter(sample: str, header_row: int = 1) -> str:
    """Count separators outside quoted cells in the selected header."""
    unquoted = re.sub(r'"(?:[^"]|"")*"', "x", sample)
    header = ""
    for line in unquoted.splitlines():
        if line.strip():
            header = line
            header_row -= 1
            if header_row <= 0:
                break
    best = max(("\t", ";", "|", ","), key=header.count)
    return best if best in header else ","


def safe_filename(name: str, fallback: str = "output") -> str:
    bad = re.compile(r'[\\/:*?"<>|\r\n\t]+')
    cleaned = bad.sub("_", name).strip().strip(".")
    return cleaned or fallback


def ensure_dir(path: str) -> str:
    os.makedirs(path, exist_ok=True)
    return path


def split_lines(text: str) -> list[str]:
    return [ln for ln in (line.strip() for line in text.splitlines()) if ln]


def chunked(items: Sequence, size: int) -> Iterable[list]:
    for i in range(0, len(items), size):
        yield list(items[i : i + size])


# ---------------------------------------------------------------------------
# Date helpers
# ---------------------------------------------------------------------------

_DATE_PATTERNS = (
    (re.compile(r"(\d{4})\s*[-/年]\s*(\d{1,2})\s*[-/月]\s*(\d{1,2})"), "%Y-%m-%d"),
    (re.compile(r"(\d{4})\s*[-/年]\s*(\d{1,2})\s*月?"), "%Y-%m"),
)


def parse_date(value: object) -> str:
    """Best-effort date extraction producing ``YYYY-MM-DD`` (or ``YYYY-MM``)."""
    if isinstance(value, (_dt.date, _dt.datetime)):
        return value.strftime("%Y-%m-%d")
    text = flatten_text(value)
    for pattern, fmt in _DATE_PATTERNS:
        m = pattern.search(text)
        if m:
            try:
                return _dt.datetime.strptime("-".join(m.groups()), fmt).strftime(fmt)
            except ValueError:
                continue
    return text
