"""Pure-stdlib OOXML (.xlsx) exporter for Yuque LakeSheet spreadsheets and Lake documents.

Preserves annotations/comments, marks/highlights/labels, font styles & colors,
background fills, borders, alignments, merged cells, formulas, number formats,
hyperlinks, row heights, column widths, hidden rows/columns, frozen panes,
auto-filters, data validations, conditional formatting, and sheet tab colors.
"""

from __future__ import annotations

import base64
import io
import json
import math
import re
import urllib.parse
import zipfile
import zlib
from dataclasses import dataclass, field
from html.parser import HTMLParser
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape as xml_escape


XML_INVALID_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
INVALID_SHEET_NAME_RE = re.compile(r"[\[\]:*?/\\]")
CELL_REF_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+)$")
RANGE_REF_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+):\$?([A-Za-z]{1,3})\$?(\d+)$")
RGBA_RE = re.compile(
    r"^rgba?\(\s*([0-9.]+%?)\s*[,\s]\s*([0-9.]+%?)\s*[,\s]\s*([0-9.]+%?)(?:\s*[,/]\s*([0-9.]+%?))?\s*\)$",
    re.I,
)

DEFAULT_FONT_NAME = "Microsoft YaHei"
DEFAULT_FONT_SIZE = 11.0
DEFAULT_HIGHLIGHT_BG = "FFFFF3B0"
DEFAULT_HEADER_BG = "FFF2F4F7"
DEFAULT_CODE_BG = "FFF6F8FA"
DEFAULT_QUOTE_BG = "FFF7F8FA"
DEFAULT_BORDER_COLOR = "FFD9D9D9"

EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_COLS = 16_384
MAX_LAKESHEET_DECOMPRESSED_BYTES = 64 * 1024 * 1024
MAX_WORKBOOK_CELL_BUDGET = 250_000
_ZLIB_DECOMPRESS_CHUNK_SIZE = 64 * 1024


class ExcelExportLimitError(ValueError):
    """Raised when a source document exceeds safe decompression or cell-expansion budgets."""


class CellBudget:
    """Tracks cumulative cell allocations and range expansions across a workbook."""

    def __init__(self, limit: int = MAX_WORKBOOK_CELL_BUDGET) -> None:
        if limit <= 0:
            raise ValueError("单元格预算上限必须大于 0")
        self.limit = int(limit)
        self.used = 0

    @property
    def remaining(self) -> int:
        return max(0, self.limit - self.used)

    def check(self, count: int, context: str = "单元格展开") -> None:
        if count < 0:
            return
        if self.used + count > self.limit:
            raise ExcelExportLimitError(
                f"{context}超出单文档单元格安全预算（需要 {self.used + count}，上限 {self.limit}），已终止当前文档导出"
            )

    def consume(self, count: int, context: str = "单元格展开") -> None:
        if count <= 0:
            return
        self.check(count, context)
        self.used += count


def _decompress_zlib_bounded(
    compressed: bytes,
    *,
    wbits: int = zlib.MAX_WBITS,
    max_bytes: int = MAX_LAKESHEET_DECOMPRESSED_BYTES,
) -> bytes:
    if max_bytes <= 0:
        raise ValueError("解压输出上限必须大于 0")
    decompressor = zlib.decompressobj(wbits)
    chunks: list[bytes] = []
    total = 0
    view = memoryview(compressed)
    pos = 0
    while pos < len(view):
        data = view[pos : pos + _ZLIB_DECOMPRESS_CHUNK_SIZE]
        pos += _ZLIB_DECOMPRESS_CHUNK_SIZE
        while data:
            remaining = max_bytes - total
            out = decompressor.decompress(data, remaining + 1)
            if out:
                total += len(out)
                if total > max_bytes:
                    raise ExcelExportLimitError(
                        f"语雀表格解压后体积超过安全上限（{max_bytes} 字节），已终止当前文档导出"
                    )
                chunks.append(out)
            next_data = decompressor.unconsumed_tail
            if not out and len(next_data) == len(data):
                raise zlib.error("Stalled compressed stream")
            data = next_data
            if decompressor.eof:
                break
        if decompressor.eof:
            break
    if not decompressor.eof:
        tail = decompressor.flush()
        if tail:
            total += len(tail)
            if total > max_bytes:
                raise ExcelExportLimitError(
                    f"语雀表格解压后体积超过安全上限（{max_bytes} 字节），已终止当前文档导出"
                )
            chunks.append(tail)
    if not decompressor.eof:
        raise zlib.error("Incomplete compressed stream")
    return b"".join(chunks)


def decompress_lakesheet_bytes(
    compressed: bytes,
    *,
    max_bytes: int = MAX_LAKESHEET_DECOMPRESSED_BYTES,
) -> bytes:
    """Decompress a LakeSheet zlib/raw-deflate payload with a strict output-size cap."""
    try:
        return _decompress_zlib_bounded(compressed, wbits=zlib.MAX_WBITS, max_bytes=max_bytes)
    except zlib.error:
        try:
            return _decompress_zlib_bounded(compressed, wbits=-zlib.MAX_WBITS, max_bytes=max_bytes)
        except zlib.error as exc:
            raise ValueError("语雀表格数据解压失败") from exc

NAMED_COLORS: dict[str, str] = {
    "black": "FF000000",
    "white": "FFFFFFFF",
    "red": "FFFF4D4F",
    "green": "FF52C41A",
    "blue": "FF1677FF",
    "yellow": "FFFAAD14",
    "orange": "FFFA8C16",
    "purple": "FF722ED1",
    "pink": "FFEB2F96",
    "magenta": "FFEB2F96",
    "cyan": "FF13C2C2",
    "teal": "FF008080",
    "navy": "FF000080",
    "maroon": "FF800000",
    "olive": "FF808000",
    "lime": "FFA0D911",
    "gold": "FFFAAD14",
    "volcano": "FFFA541C",
    "geekblue": "FF2F54EB",
    "gray": "FF8C8C8C",
    "grey": "FF8C8C8C",
    "darkgray": "FF595959",
    "darkgrey": "FF595959",
    "lightgray": "FFD9D9D9",
    "lightgrey": "FFD9D9D9",
    "silver": "FFC0C0C0",
    "brown": "FFA52A2A",
    "indigo": "FF4B0082",
    "violet": "FFEE82EE",
    "aqua": "FF00FFFF",
    "fuchsia": "FFFF00FF",
}

YUQUE_LABEL_PALETTE: dict[str, tuple[str, str]] = {
    # color_key -> (background_argb, text_argb)
    "default": ("FFF0F0F0", "FF262626"),
    "grey": ("FFF0F0F0", "FF262626"),
    "gray": ("FFF0F0F0", "FF262626"),
    "red": ("FFFFF1F0", "FFCF1322"),
    "volcano": ("FFFFF2E8", "FFD4380D"),
    "orange": ("FFFFF7E6", "FFD46B08"),
    "gold": ("FFFFFBE6", "FFD48806"),
    "yellow": ("FFFFFBE6", "FFAD6800"),
    "lime": ("FFFCFFE6", "FF5B8C00"),
    "green": ("FFF6FFED", "FF389E0D"),
    "cyan": ("FFE6FFFB", "FF08979C"),
    "blue": ("FFE6F4FF", "FF0958D9"),
    "geekblue": ("FFF0F5FF", "FF1D39C4"),
    "purple": ("FFF9F0FF", "FF531DAB"),
    "magenta": ("FFFFF0F6", "FFC41D7F"),
    "pink": ("FFFFF0F6", "FFC41D7F"),
}

YUQUE_ALERT_PALETTE: dict[str, tuple[str, str]] = {
    # alert_type -> (background_argb, border_argb)
    "info": ("FFE6F4FF", "FF91CAFF"),
    "tips": ("FFE6F4FF", "FF91CAFF"),
    "note": ("FFF7F8FA", "FFD9D9D9"),
    "warning": ("FFFFFBE6", "FFFFE58F"),
    "danger": ("FFFFF2F0", "FFFFCCC7"),
    "error": ("FFFFF2F0", "FFFFCCC7"),
    "success": ("FFF6FFED", "FFB7EB8F"),
}

EXCEL_BUILTIN_NUMFMTS: dict[str, int] = {
    "General": 0,
    "0": 1,
    "0.00": 2,
    "#,##0": 3,
    "#,##0.00": 4,
    "0%": 9,
    "0.00%": 10,
    "0.00E+00": 11,
    "mm-dd-yy": 14,
    "yyyy-mm-dd": 14,
    "h:mm": 20,
    "h:mm:ss": 21,
    "m/d/yy h:mm": 22,
    "@": 49,
}

BORDER_STYLE_MAP: dict[str, str] = {
    "none": "",
    "0": "",
    "1": "thin",
    "thin": "thin",
    "solid": "thin",
    "normal": "thin",
    "2": "hair",
    "hair": "hair",
    "3": "dotted",
    "dot": "dotted",
    "dotted": "dotted",
    "4": "dashed",
    "dash": "dashed",
    "dashed": "dashed",
    "5": "dashDot",
    "dashdot": "dashDot",
    "6": "dashDotDot",
    "dashdotdot": "dashDotDot",
    "7": "double",
    "double": "double",
    "8": "medium",
    "medium": "medium",
    "9": "mediumDashed",
    "mediumdashed": "mediumDashed",
    "10": "mediumDashDot",
    "mediumdashdot": "mediumDashDot",
    "11": "mediumDashDotDot",
    "mediumdashdotdot": "mediumDashDotDot",
    "12": "slantDashDot",
    "slantdashdot": "slantDashDot",
    "13": "thick",
    "thick": "thick",
}

# Yuque LakeSheet 3.x compact vStore token tables (useIndex=true)
LAKESHEET_VSTORE_STYLE_KEYS: dict[str, str] = {
    "w": "fontWeight",
    "h": "hAlign",
    "v": "vAlign",
    "s": "fontStyle",
    "u": "underline",
    "t": "strikeThrough",
    "o": "overflow",
    "b": "backColor",
    "c": "color",
    "z": "fontSize",
    "d": "border",
}

LAKESHEET_VSTORE_STYLE_TOKENS: dict[str, dict[str, Any]] = {
    "fontWeight": {
        "1": 100,
        "2": 200,
        "3": 300,
        "4": 400,
        "5": 500,
        "6": 600,
        "7": 700,
        "8": 800,
        "9": 900,
    },
    "hAlign": {"1": "left", "2": "center", "3": "right"},
    "vAlign": {"1": "top", "2": "middle", "3": "bottom"},
    "fontStyle": {"1": "normal", "2": "italic"},
    "overflow": {"1": "overflow", "2": "clip", "3": "wrap"},
    "underline": {"1": True, "2": False},
    "strikeThrough": {"1": True, "2": False},
}

LAKESHEET_VSTORE_TYPE_KEYS: dict[str, str] = {
    "n": "name",
    "d": "decimal",
    "s": "symbol",
    "f": "formatter",
    "l": "lang",
}

LAKESHEET_VSTORE_TYPE_NAMES: dict[str, str] = {
    "1": "auto",
    "2": "text",
    "3": "number",
    "4": "percentage",
    "5": "currency",
    "6": "date",
    "7": "time",
    "8": "datetime",
}

LAKESHEET_VSTORE_DATE_FORMATTERS: dict[str, str] = {
    "1": "yyyy-mm-dd",
    "2": "yyyy-mm-dd hh:mm:ss",
    "3": "hh:mm:ss",
    "4": "yyyy.mm.dd",
    "5": "mm/dd/yyyy",
    "6": "yyyy-mm",
    "7": "mm/dd",
    "8": "yyyy",
    "9": "mmmm",
    "10": "dddd",
    "11": "yyyy-mm-dd",
    "12": "yyyy-mm-dd hh:mm:ss",
    "13": "yyyy/mm/dd hh:mm:ss",
    "14": "yyyy/mm/dd h:mm AM/PM",
    "15": "hh:mm:ss",
    "16": "h:mm:ss AM/PM",
    "17": "hh:mm",
    "18": "h:mm AM/PM",
    "19": "yyyy/mm/dd",
    "20": 'yyyy"年"m"月"d"日"',
    "21": "mmm d, yyyy",
    "22": "mmmm d, yyyy h:mm AM/PM",
    "23": 'yyyy"年"m"月"',
    "24": 'm"月"d"日"',
}


def sanitize_xml_text(value: Any) -> str:
    if value is None:
        return ""
    return XML_INVALID_RE.sub("", str(value))


def xml_attr(value: Any) -> str:
    return xml_escape(sanitize_xml_text(value), {'"': "&quot;", "'": "&apos;"})


def col_index_to_letter(col_index: int) -> str:
    """Convert 0-based column index to Excel column letters (0 -> A, 25 -> Z, 26 -> AA)."""
    n = col_index + 1
    if n <= 0:
        return "A"
    letters: list[str] = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters.append(chr(ord("A") + rem))
    return "".join(reversed(letters))


def col_letter_to_index(letters: str) -> int:
    total = 0
    for ch in letters.upper():
        if "A" <= ch <= "Z":
            total = total * 26 + (ord(ch) - ord("A") + 1)
    return max(0, total - 1)


def cell_ref(row: int, col: int) -> str:
    return f"{col_index_to_letter(col)}{row + 1}"


def parse_cell_ref(ref: str) -> tuple[int, int] | None:
    match = CELL_REF_RE.match(str(ref or "").strip())
    if not match:
        return None
    col = col_letter_to_index(match.group(1))
    row = int(match.group(2)) - 1
    return (row, col) if row >= 0 and col >= 0 else None


def parse_range_ref(ref: str) -> tuple[int, int, int, int] | None:
    match = RANGE_REF_RE.match(str(ref or "").strip())
    if not match:
        single = parse_cell_ref(ref)
        if single:
            return single[0], single[1], single[0], single[1]
        return None
    c1 = col_letter_to_index(match.group(1))
    r1 = int(match.group(2)) - 1
    c2 = col_letter_to_index(match.group(3))
    r2 = int(match.group(4)) - 1
    if r1 > r2:
        r1, r2 = r2, r1
    if c1 > c2:
        c1, c2 = c2, c1
    return r1, c1, r2, c2


def _clamp_byte(value: float) -> int:
    return max(0, min(255, int(round(value))))


def _blend_alpha_over_white(r: int, g: int, b: int, alpha: float) -> tuple[int, int, int]:
    a = max(0.0, min(1.0, alpha))
    return (
        _clamp_byte(r * a + 255.0 * (1.0 - a)),
        _clamp_byte(g * a + 255.0 * (1.0 - a)),
        _clamp_byte(b * a + 255.0 * (1.0 - a)),
    )


def normalize_color_argb(value: Any) -> str | None:
    """Normalize CSS/Yuque/Luckysheet color representations into 8-hex ARGB (FFRRGGBB)."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, dict):
        for key in ("rgb", "argb", "hex", "color", "value", "fgColor", "bgColor"):
            if key in value and value[key] is not None:
                parsed = normalize_color_argb(value[key])
                if parsed:
                    return parsed
        if all(k in value for k in ("r", "g", "b")):
            try:
                r = _clamp_byte(float(value["r"]))
                g = _clamp_byte(float(value["g"]))
                b = _clamp_byte(float(value["b"]))
                a = float(value.get("a", 1.0))
                if a <= 0.0:
                    return None
                if a < 1.0:
                    r, g, b = _blend_alpha_over_white(r, g, b, a)
                return f"FF{r:02X}{g:02X}{b:02X}"
            except (TypeError, ValueError):
                return None
        return None

    text = str(value).strip()
    if not text:
        return None
    low = text.lower()
    if low in {"none", "transparent", "inherit", "initial", "unset", "auto", "currentcolor"}:
        return None
    if low in NAMED_COLORS:
        return NAMED_COLORS[low]

    if low.startswith("#"):
        hex_part = low[1:]
        if len(hex_part) == 3 and all(c in "0123456789abcdef" for c in hex_part):
            r, g, b = (int(c * 2, 16) for c in hex_part)
            return f"FF{r:02X}{g:02X}{b:02X}"
        if len(hex_part) == 4 and all(c in "0123456789abcdef" for c in hex_part):
            r, g, b, a_hex = (int(c * 2, 16) for c in hex_part)
            if a_hex == 0:
                return None
            r, g, b = _blend_alpha_over_white(r, g, b, a_hex / 255.0)
            return f"FF{r:02X}{g:02X}{b:02X}"
        if len(hex_part) == 6 and all(c in "0123456789abcdef" for c in hex_part):
            return "FF" + hex_part.upper()
        if len(hex_part) == 8 and all(c in "0123456789abcdef" for c in hex_part):
            r = int(hex_part[0:2], 16)
            g = int(hex_part[2:4], 16)
            b = int(hex_part[4:6], 16)
            a = int(hex_part[6:8], 16) / 255.0
            if a <= 0.0:
                return None
            if a < 1.0:
                r, g, b = _blend_alpha_over_white(r, g, b, a)
            return f"FF{r:02X}{g:02X}{b:02X}"
        return None

    if len(low) == 8 and all(c in "0123456789abcdef" for c in low):
        return low.upper()
    if len(low) == 6 and all(c in "0123456789abcdef" for c in low):
        return "FF" + low.upper()

    match = RGBA_RE.match(low)
    if match:
        def _parse_channel(raw: str) -> float:
            if raw.endswith("%"):
                return float(raw[:-1]) * 2.55
            return float(raw)

        try:
            r = _clamp_byte(_parse_channel(match.group(1)))
            g = _clamp_byte(_parse_channel(match.group(2)))
            b = _clamp_byte(_parse_channel(match.group(3)))
            raw_a = match.group(4)
            if raw_a is not None:
                alpha = float(raw_a[:-1]) / 100.0 if raw_a.endswith("%") else float(raw_a)
                if alpha <= 0.0:
                    return None
                if alpha < 1.0:
                    r, g, b = _blend_alpha_over_white(r, g, b, alpha)
            return f"FF{r:02X}{g:02X}{b:02X}"
        except (TypeError, ValueError):
            return None

    return None


def _parse_font_size(value: Any, *, default: float | None = None) -> float | None:
    if value is None or isinstance(value, bool):
        return default
    if isinstance(value, (int, float)):
        return max(6.0, min(72.0, float(value)))
    text = str(value).strip().lower()
    if not text:
        return default
    match = re.match(r"^([0-9]+(?:\.[0-9]+)?)\s*(pt|px|em|rem|%)?$", text)
    if not match:
        return default
    number = float(match.group(1))
    unit = match.group(2) or "pt"
    if unit == "px":
        pt = number * 0.75
    elif unit in {"em", "rem"}:
        pt = number * DEFAULT_FONT_SIZE
    elif unit == "%":
        pt = DEFAULT_FONT_SIZE * (number / 100.0)
    else:
        pt = number
    return max(6.0, min(72.0, round(pt, 1)))


def _parse_bool(value: Any) -> bool:
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value != 0
    text = str(value or "").strip().lower()
    return text in {"1", "true", "yes", "on", "bold", "italic", "underline", "line-through", "single", "double"}


def _clean_font_family(value: Any) -> str | None:
    if not value or isinstance(value, bool):
        return None
    text = str(value).strip()
    if not text:
        return None
    first = text.split(",", 1)[0].strip().strip("'\"")
    return first or None


def _parse_border_style(value: Any) -> str:
    if value is None or isinstance(value, bool):
        return "thin" if value is True else ""
    key = str(value).strip().lower()
    if key in BORDER_STYLE_MAP:
        return BORDER_STYLE_MAP[key]
    if "double" in key:
        return "double"
    if "dashed" in key:
        return "dashed"
    if "dotted" in key:
        return "dotted"
    if "thick" in key or "3px" in key or "4px" in key:
        return "thick"
    if "medium" in key or "2px" in key:
        return "medium"
    if "solid" in key or "1px" in key:
        return "thin"
    return ""


def sanitize_sheet_name(name: str, used: set[str], fallback: str = "Sheet") -> str:
    cleaned = INVALID_SHEET_NAME_RE.sub("_", sanitize_xml_text(name)).strip().strip("'")
    if not cleaned:
        cleaned = fallback
    cleaned = cleaned[:31].strip().strip("'") or fallback
    candidate = cleaned
    suffix = 2
    while candidate.lower() in used:
        tag = f" ({suffix})"
        candidate = f"{cleaned[: max(1, 31 - len(tag))]}{tag}"
        suffix += 1
    used.add(candidate.lower())
    return candidate


@dataclass(frozen=True)
class FontSpec:
    name: str = DEFAULT_FONT_NAME
    size: float = DEFAULT_FONT_SIZE
    color: str | None = None
    bold: bool = False
    italic: bool = False
    underline: str | None = None  # "single" | "double" | None
    strike: bool = False
    vert_align: str | None = None  # "superscript" | "subscript" | None

    def is_default(self) -> bool:
        return (
            self.name == DEFAULT_FONT_NAME
            and abs(self.size - DEFAULT_FONT_SIZE) < 1e-6
            and self.color is None
            and not self.bold
            and not self.italic
            and self.underline is None
            and not self.strike
            and self.vert_align is None
        )


@dataclass(frozen=True)
class BorderSide:
    style: str = ""
    color: str | None = None

    def active(self) -> bool:
        return bool(self.style)


@dataclass(frozen=True)
class BorderSpec:
    left: BorderSide = field(default_factory=BorderSide)
    right: BorderSide = field(default_factory=BorderSide)
    top: BorderSide = field(default_factory=BorderSide)
    bottom: BorderSide = field(default_factory=BorderSide)
    diagonal: BorderSide = field(default_factory=BorderSide)

    def is_empty(self) -> bool:
        return not (
            self.left.active()
            or self.right.active()
            or self.top.active()
            or self.bottom.active()
            or self.diagonal.active()
        )


@dataclass(frozen=True)
class AlignmentSpec:
    horizontal: str | None = None  # left | center | right | justify | fill
    vertical: str | None = None  # top | center | bottom
    wrap_text: bool = False
    indent: int = 0
    text_rotation: int = 0
    shrink_to_fit: bool = False

    def is_empty(self) -> bool:
        return (
            self.horizontal is None
            and self.vertical is None
            and not self.wrap_text
            and self.indent == 0
            and self.text_rotation == 0
            and not self.shrink_to_fit
        )


@dataclass(frozen=True)
class CellStyle:
    font: FontSpec = field(default_factory=FontSpec)
    fill_color: str | None = None
    border: BorderSpec = field(default_factory=BorderSpec)
    alignment: AlignmentSpec = field(default_factory=AlignmentSpec)
    num_fmt: str | None = None

    def is_default(self) -> bool:
        return (
            self.font.is_default()
            and self.fill_color is None
            and self.border.is_empty()
            and self.alignment.is_empty()
            and self.num_fmt is None
        )


@dataclass(frozen=True)
class RichTextRun:
    text: str
    font: FontSpec = field(default_factory=FontSpec)
    bg_color: str | None = None


@dataclass
class CellComment:
    text: str
    author: str = "语雀"
    visible: bool = False


@dataclass
class DataValidationSpec:
    sqref: str
    validation_type: str = "list"
    formula1: str = ""
    formula2: str = ""
    operator: str | None = None
    allow_blank: bool = True
    prompt_title: str = ""
    prompt: str = ""
    error_title: str = ""
    error: str = ""


@dataclass
class ConditionalFormatRule:
    sqref: str
    rule_type: str = "containsText"
    operator: str | None = None
    formula: str = ""
    text: str = ""
    font: FontSpec | None = None
    fill_color: str | None = None
    border: BorderSpec | None = None


@dataclass
class CellRecord:
    value: Any = None
    formula: str | None = None
    rich_runs: list[RichTextRun] | None = None
    style: CellStyle = field(default_factory=CellStyle)
    hyperlink: str | None = None
    hyperlink_tooltip: str | None = None


class XlsxWorksheet:
    def __init__(self, name: str, *, budget: CellBudget | None = None) -> None:
        self.name = name
        self.budget = budget if budget is not None else CellBudget()
        self.cells: dict[tuple[int, int], CellRecord] = {}
        self.merges: list[tuple[int, int, int, int]] = []
        self.row_heights: dict[int, float] = {}
        self.col_widths: dict[int, float] = {}
        self.hidden_rows: set[int] = set()
        self.hidden_cols: set[int] = set()
        self.comments: dict[tuple[int, int], CellComment] = {}
        self.freeze_row: int = 0
        self.freeze_col: int = 0
        self.show_grid_lines: bool = True
        self.hidden: bool = False
        self.tab_color: str | None = None
        self.auto_filter: str | None = None
        self.data_validations: list[DataValidationSpec] = []
        self.conditional_formats: list[ConditionalFormatRule] = []

    def set_cell(
        self,
        row: int,
        col: int,
        value: Any = None,
        *,
        formula: str | None = None,
        rich_runs: list[RichTextRun] | None = None,
        style: CellStyle | None = None,
        hyperlink: str | None = None,
        hyperlink_tooltip: str | None = None,
    ) -> CellRecord:
        if row < 0 or col < 0:
            raise ValueError("Cell coordinates must be non-negative")
        if row >= EXCEL_MAX_ROWS or col >= EXCEL_MAX_COLS:
            raise ExcelExportLimitError(
                f"单元格坐标 ({row + 1}, {col + 1}) 超出 Excel 上限（最大 {EXCEL_MAX_ROWS} 行 × {EXCEL_MAX_COLS} 列）"
            )
        if (row, col) not in self.cells:
            self.budget.consume(1, "工作表单元格写入")
        record = CellRecord(
            value=value,
            formula=formula,
            rich_runs=rich_runs,
            style=style or CellStyle(),
            hyperlink=hyperlink,
            hyperlink_tooltip=hyperlink_tooltip,
        )
        self.cells[(row, col)] = record
        return record

    def add_comment(self, row: int, col: int, text: str, author: str = "语雀", visible: bool = False) -> None:
        cleaned = sanitize_xml_text(text).strip()
        if not cleaned or row < 0 or col < 0:
            return
        author_clean = sanitize_xml_text(author).strip() or "语雀"
        existing = self.comments.get((row, col))
        if existing:
            if cleaned not in existing.text:
                existing.text = f"{existing.text}\n---\n{cleaned}"
            existing.visible = existing.visible or visible
        else:
            self.comments[(row, col)] = CellComment(text=cleaned, author=author_clean, visible=visible)

    def add_merge(self, r1: int, c1: int, r2: int, c2: int) -> None:
        if r1 < 0 or c1 < 0 or r2 < r1 or c2 < c1 or (r1 == r2 and c1 == c2):
            return
        if r2 >= EXCEL_MAX_ROWS or c2 >= EXCEL_MAX_COLS:
            raise ExcelExportLimitError(
                f"合并区域坐标超出 Excel 上限（最大 {EXCEL_MAX_ROWS} 行 × {EXCEL_MAX_COLS} 列）"
            )
        for er1, ec1, er2, ec2 in self.merges:
            if not (r2 < er1 or r1 > er2 or c2 < ec1 or c1 > ec2):
                return
        self.merges.append((r1, c1, r2, c2))

    def propagate_merge_styles(self) -> None:
        """Copy fill and outer borders from top-left cell across merged ranges for clean rendering."""
        for r1, c1, r2, c2 in self.merges:
            anchor = self.cells.get((r1, c1))
            if not anchor:
                continue
            style = anchor.style
            if style.fill_color is None and style.border.is_empty():
                continue
            area = (r2 - r1 + 1) * (c2 - c1 + 1) - 1
            self.budget.consume(area, "合并单元格样式展开")
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    if r == r1 and c == c1:
                        continue
                    existing = self.cells.get((r, c))
                    existing_border = existing.style.border if existing else BorderSpec()
                    new_border = BorderSpec(
                        left=style.border.left if c == c1 and not existing_border.left.active() else existing_border.left,
                        right=style.border.right if c == c2 and not existing_border.right.active() else existing_border.right,
                        top=style.border.top if r == r1 and not existing_border.top.active() else existing_border.top,
                        bottom=style.border.bottom if r == r2 and not existing_border.bottom.active() else existing_border.bottom,
                        diagonal=existing_border.diagonal,
                    )
                    fill = existing.style.fill_color if existing and existing.style.fill_color else style.fill_color
                    if existing:
                        existing.style = CellStyle(
                            font=existing.style.font,
                            fill_color=fill,
                            border=new_border,
                            alignment=existing.style.alignment,
                            num_fmt=existing.style.num_fmt,
                        )
                    else:
                        self.cells[(r, c)] = CellRecord(
                            value=None,
                            style=CellStyle(fill_color=fill, border=new_border),
                        )

    def auto_fit_missing_column_widths(self, *, min_width: float = 10.0, max_width: float = 64.0) -> None:
        widths: dict[int, float] = {}
        merge_multi_col_anchors = {
            (r1, c1) for r1, c1, _r2, c2 in self.merges if c2 > c1
        }
        for (row, col), cell in self.cells.items():
            if col in self.col_widths or (row, col) in merge_multi_col_anchors:
                continue
            text = _cell_display_text(cell)
            if not text:
                continue
            longest = 0.0
            for line in text.splitlines() or [""]:
                line_width = sum(2.0 if ord(ch) > 127 else 1.05 for ch in line)
                if line_width > longest:
                    longest = line_width
            est = min(max_width, max(min_width, longest + 3.0))
            if est > widths.get(col, 0.0):
                widths[col] = est
        for col, width in widths.items():
            self.col_widths[col] = round(width, 2)


def _cell_display_text(cell: CellRecord) -> str:
    if cell.rich_runs:
        return "".join(run.text for run in cell.rich_runs)
    if cell.value is None:
        return cell.formula or ""
    if isinstance(cell.value, bool):
        return "TRUE" if cell.value else "FALSE"
    return str(cell.value)


class _StyleRegistry:
    def __init__(self) -> None:
        self.num_fmts: dict[str, int] = {}
        self.next_num_fmt_id = 164
        self.fonts: list[FontSpec] = [FontSpec()]
        self.font_map: dict[FontSpec, int] = {self.fonts[0]: 0}
        self.fills: list[str | None] = [None, "__gray125__"]
        self.fill_map: dict[str | None, int] = {None: 0, "__gray125__": 1}
        self.borders: list[BorderSpec] = [BorderSpec()]
        self.border_map: dict[BorderSpec, int] = {self.borders[0]: 0}
        self.xfs: list[tuple[int, int, int, int, AlignmentSpec]] = [
            (0, 0, 0, 0, AlignmentSpec())
        ]
        self.xf_map: dict[tuple[int, int, int, int, AlignmentSpec], int] = {self.xfs[0]: 0}
        self.dxfs: list[tuple[FontSpec | None, str | None, BorderSpec | None]] = []
        self.dxf_map: dict[tuple[FontSpec | None, str | None, BorderSpec | None], int] = {}

    def register_num_fmt(self, fmt: str | None) -> int:
        if not fmt or fmt == "General":
            return 0
        if fmt in EXCEL_BUILTIN_NUMFMTS:
            return EXCEL_BUILTIN_NUMFMTS[fmt]
        if fmt not in self.num_fmts:
            self.num_fmts[fmt] = self.next_num_fmt_id
            self.next_num_fmt_id += 1
        return self.num_fmts[fmt]

    def register_font(self, font: FontSpec) -> int:
        idx = self.font_map.get(font)
        if idx is None:
            idx = len(self.fonts)
            self.fonts.append(font)
            self.font_map[font] = idx
        return idx

    def register_fill(self, color: str | None) -> int:
        if not color:
            return 0
        idx = self.fill_map.get(color)
        if idx is None:
            idx = len(self.fills)
            self.fills.append(color)
            self.fill_map[color] = idx
        return idx

    def register_border(self, border: BorderSpec) -> int:
        if border.is_empty():
            return 0
        idx = self.border_map.get(border)
        if idx is None:
            idx = len(self.borders)
            self.borders.append(border)
            self.border_map[border] = idx
        return idx

    def register_style(self, style: CellStyle) -> int:
        if style.is_default():
            return 0
        key = (
            self.register_num_fmt(style.num_fmt),
            self.register_font(style.font),
            self.register_fill(style.fill_color),
            self.register_border(style.border),
            style.alignment,
        )
        idx = self.xf_map.get(key)
        if idx is None:
            idx = len(self.xfs)
            self.xfs.append(key)
            self.xf_map[key] = idx
        return idx

    def register_dxf(
        self,
        font: FontSpec | None,
        fill_color: str | None,
        border: BorderSpec | None,
    ) -> int:
        key = (font, fill_color, border)
        idx = self.dxf_map.get(key)
        if idx is None:
            idx = len(self.dxfs)
            self.dxfs.append(key)
            self.dxf_map[key] = idx
        return idx

    def _font_xml(self, font: FontSpec) -> str:
        parts = ["<font>"]
        if font.bold:
            parts.append("<b/>")
        if font.italic:
            parts.append("<i/>")
        if font.strike:
            parts.append("<strike/>")
        if font.underline:
            if font.underline == "double":
                parts.append('<u val="double"/>')
            else:
                parts.append("<u/>")
        if font.vert_align in {"superscript", "subscript"}:
            parts.append(f'<vertAlign val="{font.vert_align}"/>')
        parts.append(f'<sz val="{font.size:g}"/>')
        if font.color:
            parts.append(f'<color rgb="{font.color}"/>')
        else:
            parts.append('<color rgb="FF000000"/>')
        parts.append(f'<name val="{xml_attr(font.name)}"/>')
        parts.append("</font>")
        return "".join(parts)

    def _border_side_xml(self, tag: str, side: BorderSide) -> str:
        if not side.active():
            return f"<{tag}/>"
        color_xml = f'<color rgb="{side.color}"/>' if side.color else '<color rgb="FF000000"/>'
        return f'<{tag} style="{xml_attr(side.style)}">{color_xml}</{tag}>'

    def _border_xml(self, border: BorderSpec) -> str:
        return (
            "<border>"
            f"{self._border_side_xml('left', border.left)}"
            f"{self._border_side_xml('right', border.right)}"
            f"{self._border_side_xml('top', border.top)}"
            f"{self._border_side_xml('bottom', border.bottom)}"
            f"{self._border_side_xml('diagonal', border.diagonal)}"
            "</border>"
        )

    def to_xml(self) -> str:
        parts = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        ]
        if self.num_fmts:
            parts.append(f'<numFmts count="{len(self.num_fmts)}">')
            for fmt_code, fmt_id in sorted(self.num_fmts.items(), key=lambda item: item[1]):
                parts.append(f'<numFmt numFmtId="{fmt_id}" formatCode="{xml_attr(fmt_code)}"/>')
            parts.append("</numFmts>")

        parts.append(f'<fonts count="{len(self.fonts)}">')
        for font in self.fonts:
            parts.append(self._font_xml(font))
        parts.append("</fonts>")

        parts.append(f'<fills count="{len(self.fills)}">')
        for fill in self.fills:
            if fill is None:
                parts.append('<fill><patternFill patternType="none"/></fill>')
            elif fill == "__gray125__":
                parts.append('<fill><patternFill patternType="gray125"/></fill>')
            else:
                parts.append(
                    f'<fill><patternFill patternType="solid"><fgColor rgb="{fill}"/><bgColor indexed="64"/></patternFill></fill>'
                )
        parts.append("</fills>")

        parts.append(f'<borders count="{len(self.borders)}">')
        for border in self.borders:
            parts.append(self._border_xml(border))
        parts.append("</borders>")

        parts.append('<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>')

        parts.append(f'<cellXfs count="{len(self.xfs)}">')
        for idx, (num_fmt_id, font_id, fill_id, border_id, align) in enumerate(self.xfs):
            attrs = [
                f'numFmtId="{num_fmt_id}"',
                f'fontId="{font_id}"',
                f'fillId="{fill_id}"',
                f'borderId="{border_id}"',
                'xfId="0"',
            ]
            if idx > 0:
                if num_fmt_id:
                    attrs.append('applyNumberFormat="1"')
                if font_id:
                    attrs.append('applyFont="1"')
                if fill_id:
                    attrs.append('applyFill="1"')
                if border_id:
                    attrs.append('applyBorder="1"')
                if not align.is_empty():
                    attrs.append('applyAlignment="1"')
            if align.is_empty():
                parts.append(f'<xf {" ".join(attrs)}/>')
            else:
                align_attrs = []
                if align.horizontal:
                    align_attrs.append(f'horizontal="{xml_attr(align.horizontal)}"')
                if align.vertical:
                    align_attrs.append(f'vertical="{xml_attr(align.vertical)}"')
                if align.wrap_text:
                    align_attrs.append('wrapText="1"')
                if align.indent > 0:
                    align_attrs.append(f'indent="{min(250, align.indent)}"')
                if align.text_rotation:
                    align_attrs.append(f'textRotation="{align.text_rotation}"')
                if align.shrink_to_fit:
                    align_attrs.append('shrinkToFit="1"')
                parts.append(f'<xf {" ".join(attrs)}><alignment {" ".join(align_attrs)}/></xf>')
        parts.append("</cellXfs>")

        parts.append('<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>')

        if self.dxfs:
            parts.append(f'<dxfs count="{len(self.dxfs)}">')
            for font, fill_color, border in self.dxfs:
                dxf_parts = ["<dxf>"]
                if font:
                    dxf_parts.append(self._font_xml(font))
                if fill_color:
                    dxf_parts.append(
                        f'<fill><patternFill patternType="solid"><bgColor rgb="{fill_color}"/></patternFill></fill>'
                    )
                if border and not border.is_empty():
                    dxf_parts.append(self._border_xml(border))
                dxf_parts.append("</dxf>")
                parts.append("".join(dxf_parts))
            parts.append("</dxfs>")
        else:
            parts.append('<dxfs count="0"/>')

        parts.append("</styleSheet>")
        return "".join(parts)


class _SharedStrings:
    def __init__(self) -> None:
        self.items: list[str] = []
        self.index_map: dict[str, int] = {}
        self.total_count = 0

    def add_plain(self, text: str) -> int:
        cleaned = sanitize_xml_text(text)
        preserve = ' xml:space="preserve"' if (cleaned.startswith(" ") or cleaned.endswith(" ") or "\n" in cleaned or "\t" in cleaned) else ""
        si_xml = f"<si><t{preserve}>{xml_escape(cleaned)}</t></si>"
        return self._register(si_xml)

    def add_rich(self, runs: list[RichTextRun]) -> int:
        parts = ["<si>"]
        for run in runs:
            cleaned = sanitize_xml_text(run.text)
            if not cleaned:
                continue
            rpr_parts: list[str] = []
            font = run.font
            rpr_parts.append(f'<rFont val="{xml_attr(font.name)}"/>')
            if font.bold:
                rpr_parts.append("<b/>")
            if font.italic:
                rpr_parts.append("<i/>")
            if font.strike:
                rpr_parts.append("<strike/>")
            if font.color:
                rpr_parts.append(f'<color rgb="{font.color}"/>')
            rpr_parts.append(f'<sz val="{font.size:g}"/>')
            if font.underline:
                if font.underline == "double":
                    rpr_parts.append('<u val="double"/>')
                else:
                    rpr_parts.append("<u/>")
            if font.vert_align in {"superscript", "subscript"}:
                rpr_parts.append(f'<vertAlign val="{font.vert_align}"/>')
            preserve = ' xml:space="preserve"' if (cleaned.startswith(" ") or cleaned.endswith(" ") or "\n" in cleaned or "\t" in cleaned) else ""
            parts.append(f"<r><rPr>{''.join(rpr_parts)}</rPr><t{preserve}>{xml_escape(cleaned)}</t></r>")
        parts.append("</si>")
        if len(parts) == 2:
            return self.add_plain("")
        return self._register("".join(parts))

    def _register(self, si_xml: str) -> int:
        self.total_count += 1
        idx = self.index_map.get(si_xml)
        if idx is None:
            idx = len(self.items)
            self.items.append(si_xml)
            self.index_map[si_xml] = idx
        return idx

    def to_xml(self) -> str:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            f'count="{self.total_count}" uniqueCount="{len(self.items)}">'
            f'{"".join(self.items)}'
            "</sst>"
        )


def _build_comments_xml(comments: dict[tuple[int, int], CellComment]) -> str:
    authors: list[str] = []
    author_map: dict[str, int] = {}
    for comment in comments.values():
        name = sanitize_xml_text(comment.author).strip() or "语雀"
        if name not in author_map:
            author_map[name] = len(authors)
            authors.append(name)

    parts = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        "<authors>",
    ]
    for author in authors:
        parts.append(f"<author>{xml_escape(author)}</author>")
    parts.append("</authors><commentList>")
    for (row, col), comment in sorted(comments.items()):
        ref = cell_ref(row, col)
        author_name = sanitize_xml_text(comment.author).strip() or "语雀"
        author_id = author_map[author_name]
        text = sanitize_xml_text(comment.text)
        preserve = ' xml:space="preserve"' if (text.startswith(" ") or text.endswith(" ") or "\n" in text) else ""
        parts.append(
            f'<comment ref="{ref}" authorId="{author_id}">'
            f"<text><r><rPr><rFont val=\"{xml_attr(DEFAULT_FONT_NAME)}\"/><sz val=\"9\"/></rPr>"
            f"<t{preserve}>{xml_escape(text)}</t></r></text>"
            "</comment>"
        )
    parts.append("</commentList></comments>")
    return "".join(parts)


def _build_vml_drawing_xml(comments: dict[tuple[int, int], CellComment]) -> str:
    parts = [
        '<xml xmlns:v="urn:schemas-microsoft-com:vml" '
        'xmlns:o="urn:schemas-microsoft-com:office:office" '
        'xmlns:x="urn:schemas-microsoft-com:office:excel">',
        '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>',
        '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">'
        '<v:stroke joinstyle="miter"/>'
        '<v:path gradientshapeok="t" o:connecttype="rect"/>'
        "</v:shapetype>",
    ]
    for idx, ((row, col), comment) in enumerate(sorted(comments.items()), start=1025):
        vis = "visible" if comment.visible else "hidden"
        vis_tag = "<x:Visible/>" if comment.visible else ""
        c_start = col + 1
        r_start = max(0, row)
        c_end = c_start + 3
        r_end = r_start + 4
        anchor = f"{c_start}, 15, {r_start}, 10, {c_end}, 31, {r_end}, 9"
        parts.append(
            f'<v:shape id="_x0000_s{idx}" type="#_x0000_t202" '
            f'style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:160pt;height:72pt;z-index:{idx - 1024};visibility:{vis}" '
            'fillcolor="#ffffe1" o:insetmode="auto">'
            '<v:fill color2="#ffffe1"/>'
            '<v:shadow on="t" color="black" obscured="t"/>'
            '<v:path o:connecttype="none"/>'
            '<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"/></v:textbox>'
            '<x:ClientData ObjectType="Note">'
            "<x:MoveWithCells/>"
            "<x:SizeWithCells/>"
            f"<x:Anchor>{anchor}</x:Anchor>"
            "<x:AutoFill>False</x:AutoFill>"
            f"<x:Row>{row}</x:Row>"
            f"<x:Column>{col}</x:Column>"
            f"{vis_tag}"
            "</x:ClientData>"
            "</v:shape>"
        )
    parts.append("</xml>")
    return "".join(parts)


class XlsxWorkbook:
    def __init__(self, title: str = "语雀文档", *, max_cells: int = MAX_WORKBOOK_CELL_BUDGET) -> None:
        self.title = sanitize_xml_text(title) or "语雀文档"
        self.budget = CellBudget(max_cells)
        self.sheets: list[XlsxWorksheet] = []
        self._used_sheet_names: set[str] = set()
        self.custom_properties: dict[str, str] = {}

    def add_sheet(self, name: str, fallback: str | None = None) -> XlsxWorksheet:
        safe = sanitize_sheet_name(name, self._used_sheet_names, fallback or f"Sheet{len(self.sheets) + 1}")
        ws = XlsxWorksheet(safe, budget=self.budget)
        self.sheets.append(ws)
        return ws

    def set_custom_property(self, name: str, value: str) -> None:
        clean_name = sanitize_xml_text(name).strip()
        if clean_name:
            self.custom_properties[clean_name] = sanitize_xml_text(value)

    def to_bytes(self) -> bytes:
        if not self.sheets:
            self.add_sheet("Sheet1")

        styles = _StyleRegistry()
        shared = _SharedStrings()

        sheet_xmls: list[tuple[int, str, str | None, str | None, str | None]] = []
        for sheet_index, ws in enumerate(self.sheets, start=1):
            ws.propagate_merge_styles()
            ws.auto_fit_missing_column_widths()
            sheet_xml, rels_xml, comments_xml, vml_xml = self._serialize_sheet(ws, sheet_index, styles, shared)
            sheet_xmls.append((sheet_index, sheet_xml, rels_xml, comments_xml, vml_xml))

        content_types = self._build_content_types(sheet_xmls)
        root_rels = self._build_root_rels()
        workbook_xml = self._build_workbook_xml()
        workbook_rels = self._build_workbook_rels()
        core_xml = self._build_core_xml()
        app_xml = self._build_app_xml()
        custom_xml = self._build_custom_xml() if self.custom_properties else None

        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", content_types.encode("utf-8"))
            zf.writestr("_rels/.rels", root_rels.encode("utf-8"))
            zf.writestr("docProps/core.xml", core_xml.encode("utf-8"))
            zf.writestr("docProps/app.xml", app_xml.encode("utf-8"))
            if custom_xml:
                zf.writestr("docProps/custom.xml", custom_xml.encode("utf-8"))
            zf.writestr("xl/workbook.xml", workbook_xml.encode("utf-8"))
            zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels.encode("utf-8"))
            zf.writestr("xl/styles.xml", styles.to_xml().encode("utf-8"))
            zf.writestr("xl/sharedStrings.xml", shared.to_xml().encode("utf-8"))
            for sheet_index, sheet_xml, rels_xml, comments_xml, vml_xml in sheet_xmls:
                zf.writestr(f"xl/worksheets/sheet{sheet_index}.xml", sheet_xml.encode("utf-8"))
                if rels_xml:
                    zf.writestr(f"xl/worksheets/_rels/sheet{sheet_index}.xml.rels", rels_xml.encode("utf-8"))
                if comments_xml:
                    zf.writestr(f"xl/comments{sheet_index}.xml", comments_xml.encode("utf-8"))
                if vml_xml:
                    zf.writestr(f"xl/drawings/vmlDrawing{sheet_index}.vml", vml_xml.encode("utf-8"))
        return buffer.getvalue()

    def save(self, path: Path) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(self.to_bytes())

    def _serialize_sheet(
        self,
        ws: XlsxWorksheet,
        sheet_index: int,
        styles: _StyleRegistry,
        shared: _SharedStrings,
    ) -> tuple[str, str | None, str | None, str | None]:
        all_rows = set(r for r, _ in ws.cells) | set(ws.row_heights) | set(ws.hidden_rows)
        all_cols = set(c for _, c in ws.cells) | set(ws.col_widths) | set(ws.hidden_cols)
        for r1, c1, r2, c2 in ws.merges:
            all_rows.update((r1, r2))
            all_cols.update((c1, c2))
        for r, c in ws.comments:
            all_rows.add(r)
            all_cols.add(c)

        max_row = max(all_rows) if all_rows else 0
        max_col = max(all_cols) if all_cols else 0
        dimension = f"A1:{cell_ref(max_row, max_col)}" if (max_row > 0 or max_col > 0) else "A1"

        parts = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
        ]
        if ws.tab_color:
            parts.append(f'<sheetPr><tabColor rgb="{ws.tab_color}"/></sheetPr>')
        parts.append(f'<dimension ref="{dimension}"/>')

        grid_attr = ' showGridLines="0"' if not ws.show_grid_lines else ""
        if ws.freeze_row > 0 or ws.freeze_col > 0:
            pane_attrs = []
            if ws.freeze_col > 0:
                pane_attrs.append(f'xSplit="{ws.freeze_col}"')
            if ws.freeze_row > 0:
                pane_attrs.append(f'ySplit="{ws.freeze_row}"')
            top_left = cell_ref(ws.freeze_row, ws.freeze_col)
            if ws.freeze_row > 0 and ws.freeze_col > 0:
                active_pane = "bottomRight"
            elif ws.freeze_row > 0:
                active_pane = "bottomLeft"
            else:
                active_pane = "topRight"
            pane_attrs.append(f'topLeftCell="{top_left}"')
            pane_attrs.append(f'activePane="{active_pane}"')
            pane_attrs.append('state="frozen"')
            parts.append(
                f'<sheetViews><sheetView workbookViewId="0"{grid_attr}>'
                f'<pane {" ".join(pane_attrs)}/>'
                f'<selection pane="{active_pane}" activeCell="{top_left}" sqref="{top_left}"/>'
                "</sheetView></sheetViews>"
            )
        else:
            parts.append(f'<sheetViews><sheetView workbookViewId="0"{grid_attr}/></sheetViews>')

        parts.append('<sheetFormatPr defaultRowHeight="20"/>')

        col_indices = sorted(set(ws.col_widths) | set(ws.hidden_cols))
        if col_indices:
            parts.append("<cols>")
            for col in col_indices:
                width = ws.col_widths.get(col, 14.0)
                hidden_attr = ' hidden="1"' if col in ws.hidden_cols else ""
                parts.append(
                    f'<col min="{col + 1}" max="{col + 1}" width="{width:g}" customWidth="1"{hidden_attr}/>'
                )
            parts.append("</cols>")

        rows_by_index: dict[int, list[tuple[int, CellRecord]]] = {}
        for (r, c), record in ws.cells.items():
            rows_by_index.setdefault(r, []).append((c, record))
        row_keys = sorted(set(rows_by_index) | set(ws.row_heights) | set(ws.hidden_rows))

        hyperlinks: list[tuple[str, str, str | None]] = []
        parts.append("<sheetData>")
        for row_idx in row_keys:
            row_attrs = [f'r="{row_idx + 1}"']
            if row_idx in ws.row_heights:
                row_attrs.append(f'ht="{ws.row_heights[row_idx]:g}"')
                row_attrs.append('customHeight="1"')
            if row_idx in ws.hidden_rows:
                row_attrs.append('hidden="1"')
            cell_entries = sorted(rows_by_index.get(row_idx, []), key=lambda item: item[0])
            if not cell_entries:
                parts.append(f'<row {" ".join(row_attrs)}/>')
                continue
            parts.append(f'<row {" ".join(row_attrs)}>')
            for col_idx, cell in cell_entries:
                ref = cell_ref(row_idx, col_idx)
                style_id = styles.register_style(cell.style)
                s_attr = f' s="{style_id}"' if style_id else ""
                if cell.hyperlink:
                    hyperlinks.append((ref, cell.hyperlink, cell.hyperlink_tooltip))

                if cell.formula:
                    formula_text = sanitize_xml_text(cell.formula).lstrip("=")
                    cached_xml = ""
                    t_attr = ""
                    if isinstance(cell.value, bool):
                        t_attr = ' t="b"'
                        cached_xml = f"<v>{1 if cell.value else 0}</v>"
                    elif isinstance(cell.value, (int, float)) and not math.isnan(cell.value) and not math.isinf(cell.value):
                        cached_xml = f"<v>{cell.value}</v>"
                    elif isinstance(cell.value, str) and cell.value != "":
                        t_attr = ' t="str"'
                        cached_xml = f"<v>{xml_escape(sanitize_xml_text(cell.value))}</v>"
                    parts.append(f'<c r="{ref}"{s_attr}{t_attr}><f>{xml_escape(formula_text)}</f>{cached_xml}</c>')
                elif cell.rich_runs:
                    ss_idx = shared.add_rich(cell.rich_runs)
                    parts.append(f'<c r="{ref}"{s_attr} t="s"><v>{ss_idx}</v></c>')
                elif cell.value is None:
                    if s_attr:
                        parts.append(f'<c r="{ref}"{s_attr}/>')
                elif isinstance(cell.value, bool):
                    parts.append(f'<c r="{ref}"{s_attr} t="b"><v>{1 if cell.value else 0}</v></c>')
                elif isinstance(cell.value, (int, float)) and not math.isnan(cell.value) and not math.isinf(cell.value):
                    parts.append(f'<c r="{ref}"{s_attr}><v>{cell.value}</v></c>')
                else:
                    ss_idx = shared.add_plain(str(cell.value))
                    parts.append(f'<c r="{ref}"{s_attr} t="s"><v>{ss_idx}</v></c>')
            parts.append("</row>")
        parts.append("</sheetData>")

        if ws.auto_filter:
            parts.append(f'<autoFilter ref="{xml_attr(ws.auto_filter)}"/>')

        if ws.merges:
            parts.append(f'<mergeCells count="{len(ws.merges)}">')
            for r1, c1, r2, c2 in ws.merges:
                parts.append(f'<mergeCell ref="{cell_ref(r1, c1)}:{cell_ref(r2, c2)}"/>')
            parts.append("</mergeCells>")

        if ws.conditional_formats:
            priority = 1
            for cf in ws.conditional_formats:
                dxf_id = styles.register_dxf(cf.font, cf.fill_color, cf.border)
                rule_attrs = [f'type="{xml_attr(cf.rule_type)}"', f'dxfId="{dxf_id}"', f'priority="{priority}"']
                if cf.operator:
                    rule_attrs.append(f'operator="{xml_attr(cf.operator)}"')
                if cf.text:
                    rule_attrs.append(f'text="{xml_attr(cf.text)}"')
                formula_xml = f"<formula>{xml_escape(sanitize_xml_text(cf.formula))}</formula>" if cf.formula else ""
                parts.append(
                    f'<conditionalFormatting sqref="{xml_attr(cf.sqref)}">'
                    f'<cfRule {" ".join(rule_attrs)}>{formula_xml}</cfRule>'
                    "</conditionalFormatting>"
                )
                priority += 1

        if ws.data_validations:
            parts.append(f'<dataValidations count="{len(ws.data_validations)}">')
            for dv in ws.data_validations:
                dv_attrs = [
                    f'type="{xml_attr(dv.validation_type)}"',
                    f'allowBlank="{"1" if dv.allow_blank else "0"}"',
                    f'sqref="{xml_attr(dv.sqref)}"',
                ]
                if dv.operator:
                    dv_attrs.append(f'operator="{xml_attr(dv.operator)}"')
                if dv.prompt_title or dv.prompt:
                    dv_attrs.append('showInputMessage="1"')
                    if dv.prompt_title:
                        dv_attrs.append(f'promptTitle="{xml_attr(dv.prompt_title)}"')
                    if dv.prompt:
                        dv_attrs.append(f'prompt="{xml_attr(dv.prompt)}"')
                if dv.error_title or dv.error:
                    dv_attrs.append('showErrorMessage="1"')
                    if dv.error_title:
                        dv_attrs.append(f'errorTitle="{xml_attr(dv.error_title)}"')
                    if dv.error:
                        dv_attrs.append(f'error="{xml_attr(dv.error)}"')
                inner = []
                if dv.formula1:
                    inner.append(f"<formula1>{xml_escape(sanitize_xml_text(dv.formula1))}</formula1>")
                if dv.formula2:
                    inner.append(f"<formula2>{xml_escape(sanitize_xml_text(dv.formula2))}</formula2>")
                parts.append(f'<dataValidation {" ".join(dv_attrs)}>{"".join(inner)}</dataValidation>')
            parts.append("</dataValidations>")

        rels: list[str] = []
        rel_seq = 1
        if hyperlinks:
            parts.append("<hyperlinks>")
            for ref, target, tooltip in hyperlinks:
                rid = f"rId{rel_seq}"
                rel_seq += 1
                rels.append(
                    f'<Relationship Id="{rid}" '
                    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
                    f'Target="{xml_attr(target)}" TargetMode="External"/>'
                )
                tip_attr = f' tooltip="{xml_attr(tooltip)}"' if tooltip else ""
                parts.append(f'<hyperlink ref="{ref}" r:id="{rid}"{tip_attr}/>')
            parts.append("</hyperlinks>")

        comments_xml: str | None = None
        vml_xml: str | None = None
        if ws.comments:
            vml_rid = f"rId{rel_seq}"
            rel_seq += 1
            cmt_rid = f"rId{rel_seq}"
            rel_seq += 1
            rels.append(
                f'<Relationship Id="{vml_rid}" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" '
                f'Target="../drawings/vmlDrawing{sheet_index}.vml"/>'
            )
            rels.append(
                f'<Relationship Id="{cmt_rid}" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" '
                f'Target="../comments{sheet_index}.xml"/>'
            )
            parts.append(f'<legacyDrawing r:id="{vml_rid}"/>')
            comments_xml = _build_comments_xml(ws.comments)
            vml_xml = _build_vml_drawing_xml(ws.comments)

        parts.append("</worksheet>")
        rels_xml = None
        if rels:
            rels_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'{"".join(rels)}'
                "</Relationships>"
            )
        return "".join(parts), rels_xml, comments_xml, vml_xml

    def _build_content_types(
        self,
        sheet_xmls: list[tuple[int, str, str | None, str | None, str | None]],
    ) -> str:
        parts = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
            '<Default Extension="xml" ContentType="application/xml"/>',
        ]
        if any(vml_xml for _, _, _, _, vml_xml in sheet_xmls):
            parts.append('<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>')
        parts.extend(
            [
                '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
                '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
                '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
                '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
                '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
            ]
        )
        if self.custom_properties:
            parts.append(
                '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>'
            )
        for sheet_index, _, _, comments_xml, _ in sheet_xmls:
            parts.append(
                f'<Override PartName="/xl/worksheets/sheet{sheet_index}.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            )
            if comments_xml:
                parts.append(
                    f'<Override PartName="/xl/comments{sheet_index}.xml" '
                    'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>'
                )
        parts.append("</Types>")
        return "".join(parts)

    def _build_root_rels(self) -> str:
        rels = [
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>',
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>',
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>',
        ]
        if self.custom_properties:
            rels.append(
                '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>'
            )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'{"".join(rels)}'
            "</Relationships>"
        )

    def _build_workbook_xml(self) -> str:
        first_visible = next((idx for idx, ws in enumerate(self.sheets) if not ws.hidden), None)
        force_show_first = first_visible is None and bool(self.sheets)
        active_tab = 0 if force_show_first else (first_visible or 0)
        sheet_tags = []
        for index, ws in enumerate(self.sheets, start=1):
            is_hidden = ws.hidden and not (force_show_first and index == 1)
            state_attr = ' state="hidden"' if is_hidden else ""
            sheet_tags.append(
                f'<sheet name="{xml_attr(ws.name)}" sheetId="{index}"{state_attr} r:id="rId{index}"/>'
            )
        sheets_xml = "".join(sheet_tags)
        book_views = f'<bookViews><workbookView activeTab="{active_tab}"/></bookViews>' if active_tab > 0 else ""
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f"{book_views}"
            f"<sheets>{sheets_xml}</sheets>"
            "</workbook>"
        )

    def _build_workbook_rels(self) -> str:
        rels = [
            f'<Relationship Id="rId{index}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{index}.xml"/>'
            for index in range(1, len(self.sheets) + 1)
        ]
        style_id = len(self.sheets) + 1
        ss_id = len(self.sheets) + 2
        rels.append(
            f'<Relationship Id="rId{style_id}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
            'Target="styles.xml"/>'
        )
        rels.append(
            f'<Relationship Id="rId{ss_id}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" '
            'Target="sharedStrings.xml"/>'
        )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'{"".join(rels)}'
            "</Relationships>"
        )

    def _build_core_xml(self) -> str:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/" '
            'xmlns:dcterms="http://purl.org/dc/terms/" '
            'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
            f"<dc:title>{xml_escape(self.title)}</dc:title>"
            "<dc:creator>Wandao Yuque Exporter</dc:creator>"
            "</cp:coreProperties>"
        )

    def _build_app_xml(self) -> str:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
            "<Application>Wandao</Application>"
            "</Properties>"
        )

    def _build_custom_xml(self) -> str:
        props = []
        for pid, (name, value) in enumerate(self.custom_properties.items(), start=2):
            props.append(
                f'<property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="{pid}" name="{xml_attr(name)}">'
                f"<vt:lpwstr>{xml_escape(value)}</vt:lpwstr>"
                "</property>"
            )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            f'{"".join(props)}'
            "</Properties>"
        )


def read_xlsx_custom_properties(path: Path) -> dict[str, str]:
    """Read custom document properties from an exported .xlsx file for incremental export tracking."""
    props: dict[str, str] = {}
    try:
        with zipfile.ZipFile(path, "r") as zf:
            if "docProps/custom.xml" not in zf.namelist():
                return props
            root = ET.fromstring(zf.read("docProps/custom.xml"))
    except Exception:
        return props
    for elem in root:
        name = elem.attrib.get("name")
        if not name:
            continue
        for child in elem:
            if child.text is not None:
                props[name] = child.text
                break
    return props


# ---------------------------------------------------------------------------
# LakeSheet -> Excel (.xlsx) conversion
# ---------------------------------------------------------------------------


def decode_lakesheet_payload(
    content: Any,
    *,
    max_decompressed_bytes: int = MAX_LAKESHEET_DECOMPRESSED_BYTES,
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Decode Yuque's compressed LakeSheet envelope into (sheets, top_level_context)."""
    if not isinstance(content, str) or not content:
        raise ValueError("语雀表格内容为空，无法导出")
    try:
        envelope = json.loads(content)
    except json.JSONDecodeError as exc:
        raise ValueError(f"语雀表格内容不是有效 JSON：{exc.msg}") from exc
    if not isinstance(envelope, dict) or not isinstance(envelope.get("sheet"), str):
        raise ValueError("语雀表格内容缺少可解码的 sheet 数据")

    try:
        compressed = envelope["sheet"].encode("latin-1")
    except UnicodeEncodeError as exc:
        raise ValueError("语雀表格二进制编码异常，无法解压") from exc
    decoded = decompress_lakesheet_bytes(compressed, max_bytes=max_decompressed_bytes)
    try:
        payload = json.loads(decoded.decode("utf-8"))
    except (UnicodeDecodeError, json.JSONDecodeError) as exc:
        raise ValueError("语雀表格解压后的数据格式无效") from exc

    context: dict[str, Any] = {k: v for k, v in envelope.items() if k != "sheet"}
    if isinstance(payload, list):
        sheets = [item for item in payload if isinstance(item, dict)]
    elif isinstance(payload, dict):
        context.update(payload)
        candidates = payload.get("sheets") or payload.get("data") or payload.get("sheet")
        sheets = [item for item in candidates if isinstance(item, dict)] if isinstance(candidates, list) else []
    else:
        sheets = []
    return sheets, context


def _parse_h_align(raw: Any, *, key_name: str = "") -> str | None:
    if raw is None or isinstance(raw, bool):
        return None
    if isinstance(raw, (int, float)):
        code = int(raw)
        if key_name == "ht":
            return {0: "center", 1: "left", 2: "right", 3: "justify"}.get(code)
        return {0: "left", 1: "center", 2: "right", 3: "justify"}.get(code)
    text = str(raw).strip().lower()
    return {
        "left": "left",
        "start": "left",
        "center": "center",
        "middle": "center",
        "right": "right",
        "end": "right",
        "justify": "justify",
        "fill": "fill",
    }.get(text)


def _parse_v_align(raw: Any, *, key_name: str = "") -> str | None:
    if raw is None or isinstance(raw, bool):
        return None
    if isinstance(raw, (int, float)):
        code = int(raw)
        if key_name == "vt":
            return {0: "center", 1: "top", 2: "bottom"}.get(code)
        return {0: "top", 1: "center", 2: "bottom"}.get(code)
    text = str(raw).strip().lower()
    return {
        "top": "top",
        "center": "center",
        "middle": "center",
        "bottom": "bottom",
    }.get(text)


def _extract_border_side(raw: Any) -> BorderSide:
    if not raw:
        return BorderSide()
    if isinstance(raw, str):
        parts = raw.strip().split()
        style = _parse_border_style(raw) or "thin"
        color = None
        for token in parts:
            parsed = normalize_color_argb(token)
            if parsed:
                color = parsed
        return BorderSide(style=style, color=color or DEFAULT_BORDER_COLOR)
    if isinstance(raw, dict):
        style = _parse_border_style(
            raw.get("style") or raw.get("lineStyle") or raw.get("s") or raw.get("type") or raw.get("borderStyle")
        )
        color = normalize_color_argb(raw.get("color") or raw.get("c") or raw.get("borderColor"))
        if not style and color:
            style = "thin"
        return BorderSide(style=style, color=color)
    if isinstance(raw, (int, float)):
        style = _parse_border_style(int(raw))
        return BorderSide(style=style)
    return BorderSide()


def _extract_border_spec(style_dict: dict[str, Any], base: BorderSpec | None = None) -> BorderSpec:
    current = base or BorderSpec()
    left, right, top, bottom, diagonal = (
        current.left,
        current.right,
        current.top,
        current.bottom,
        current.diagonal,
    )
    bd = style_dict.get("bd") or style_dict.get("border") or style_dict.get("borders")
    if isinstance(bd, dict):
        if "l" in bd or "left" in bd:
            left = _extract_border_side(bd.get("l") if "l" in bd else bd.get("left"))
        if "r" in bd or "right" in bd:
            right = _extract_border_side(bd.get("r") if "r" in bd else bd.get("right"))
        if "t" in bd or "top" in bd:
            top = _extract_border_side(bd.get("t") if "t" in bd else bd.get("top"))
        if "b" in bd or "bottom" in bd:
            bottom = _extract_border_side(bd.get("b") if "b" in bd else bd.get("bottom"))
        if "d" in bd or "diagonal" in bd:
            diagonal = _extract_border_side(bd.get("d") if "d" in bd else bd.get("diagonal"))
    elif isinstance(bd, str):
        side = _extract_border_side(bd)
        if side.active():
            left = right = top = bottom = side

    for attr_name, target in (
        ("borderLeft", "left"),
        ("borderRight", "right"),
        ("borderTop", "top"),
        ("borderBottom", "bottom"),
        ("border-left", "left"),
        ("border-right", "right"),
        ("border-top", "top"),
        ("border-bottom", "bottom"),
    ):
        if attr_name in style_dict and style_dict[attr_name]:
            side = _extract_border_side(style_dict[attr_name])
            if target == "left":
                left = side
            elif target == "right":
                right = side
            elif target == "top":
                top = side
            elif target == "bottom":
                bottom = side
    return BorderSpec(left=left, right=right, top=top, bottom=bottom, diagonal=diagonal)


def _extract_font_spec(style_dict: dict[str, Any], base: FontSpec | None = None) -> FontSpec:
    cur = base or FontSpec()
    font_sub = style_dict.get("font") if isinstance(style_dict.get("font"), dict) else {}
    merged = {**font_sub, **style_dict}

    name = cur.name
    for key in ("ff", "fontFamily", "fontName", "font-family", "name"):
        if key in merged and merged[key] not in (None, ""):
            cleaned = _clean_font_family(merged[key])
            if cleaned:
                name = cleaned
                break

    size = cur.size
    for key in ("fs", "fontSize", "font-size", "size", "sz"):
        if key in merged and merged[key] not in (None, ""):
            parsed_sz = _parse_font_size(merged[key])
            if parsed_sz is not None:
                size = parsed_sz
                break

    color = cur.color
    for key in ("fc", "color", "foreColor", "textColor", "fontColor"):
        if key in merged and merged[key] not in (None, ""):
            parsed_color = normalize_color_argb(merged[key])
            if parsed_color:
                color = parsed_color
                break

    bold = cur.bold
    for key in ("bl", "b", "bold"):
        if key in merged and merged[key] is not None:
            bold = _parse_bool(merged[key])
            break
    if "fontWeight" in merged or "font-weight" in merged:
        fw = str(merged.get("fontWeight") or merged.get("font-weight") or "").strip().lower()
        if fw in {"bold", "bolder"} or (fw.isdigit() and int(fw) >= 600):
            bold = True
        elif fw in {"normal", "lighter"} or (fw.isdigit() and int(fw) < 600):
            bold = False

    italic = cur.italic
    for key in ("it", "i", "italic"):
        if key in merged and merged[key] is not None:
            italic = _parse_bool(merged[key])
            break
    if "fontStyle" in merged or "font-style" in merged:
        fs_val = str(merged.get("fontStyle") or merged.get("font-style") or "").strip().lower()
        if fs_val in {"italic", "oblique"}:
            italic = True
        elif fs_val == "normal":
            italic = False

    underline = cur.underline
    for key in ("un", "u", "underline"):
        if key in merged and merged[key] is not None:
            raw_u = merged[key]
            if isinstance(raw_u, str) and raw_u.strip().lower() == "double":
                underline = "double"
            elif _parse_bool(raw_u):
                underline = "single"
            else:
                underline = None
            break

    strike = cur.strike
    for key in ("cl", "st", "strike", "strikethrough", "lineThrough", "strikeThrough"):
        if key in merged and merged[key] is not None:
            strike = _parse_bool(merged[key])
            break
    if "s" in style_dict and isinstance(style_dict["s"], bool):
        strike = style_dict["s"]

    td = str(merged.get("textDecoration") or merged.get("text-decoration") or "").strip().lower()
    if td:
        if "underline" in td:
            underline = "single"
        if "line-through" in td:
            strike = True
        if td == "none":
            underline = None
            strike = False

    vert_align = cur.vert_align
    va_raw = merged.get("vertAlign") or merged.get("verticalAlignText")
    if isinstance(va_raw, str) and va_raw.lower() in {"superscript", "subscript"}:
        vert_align = va_raw.lower()
    elif merged.get("sup") or merged.get("superscript"):
        vert_align = "superscript"
    elif merged.get("sub") or merged.get("subscript"):
        vert_align = "subscript"

    return FontSpec(
        name=name,
        size=size,
        color=color,
        bold=bold,
        italic=italic,
        underline=underline,
        strike=strike,
        vert_align=vert_align,
    )


def _extract_cell_style(style_dict: dict[str, Any], base: CellStyle | None = None) -> CellStyle:
    cur = base or CellStyle()
    font = _extract_font_spec(style_dict, cur.font)

    fill_color = cur.fill_color
    for key in ("bg", "background", "backgroundColor", "background-color", "backColor", "fill", "fillColor", "highlight"):
        if key in style_dict and style_dict[key] not in (None, ""):
            raw_bg = style_dict[key]
            if isinstance(raw_bg, bool) and raw_bg:
                fill_color = DEFAULT_HIGHLIGHT_BG
                break
            parsed_bg = normalize_color_argb(raw_bg)
            if parsed_bg:
                fill_color = parsed_bg
                break

    border = _extract_border_spec(style_dict, cur.border)

    h_align = cur.alignment.horizontal
    for key in ("ht", "ha", "hAlign", "horizontal", "textAlign", "text-align", "align"):
        if key in style_dict and style_dict[key] is not None:
            parsed_h = _parse_h_align(style_dict[key], key_name=key)
            if parsed_h:
                h_align = parsed_h
                break

    v_align = cur.alignment.vertical
    for key in ("vt", "va", "vAlign", "vertical", "verticalAlign", "vertical-align"):
        if key in style_dict and style_dict[key] is not None:
            parsed_v = _parse_v_align(style_dict[key], key_name=key)
            if parsed_v:
                v_align = parsed_v
                break

    wrap_text = cur.alignment.wrap_text
    for key in ("tb", "wrap", "wordWrap", "wrapText", "textWrap", "overflow"):
        if key in style_dict and style_dict[key] is not None:
            raw_wrap = style_dict[key]
            if key == "tb" and isinstance(raw_wrap, (int, float)):
                wrap_text = int(raw_wrap) == 2
            elif key == "overflow":
                wrap_text = str(raw_wrap).strip().lower() == "wrap"
            elif isinstance(raw_wrap, str):
                wrap_text = raw_wrap.strip().lower() in {"wrap", "true", "1", "yes", "break-word"}
            else:
                wrap_text = bool(raw_wrap)
            break

    indent = cur.alignment.indent
    for key in ("ti", "indent"):
        if key in style_dict and style_dict[key] is not None:
            try:
                indent = max(0, int(style_dict[key]))
            except (TypeError, ValueError):
                pass
            break

    rotation = cur.alignment.text_rotation
    for key in ("tr", "textRotation", "rotate", "rotation"):
        if key in style_dict and style_dict[key] is not None:
            try:
                rot = int(style_dict[key])
                if -90 <= rot < 0:
                    rotation = 90 + abs(rot)
                elif 0 <= rot <= 180 or rot == 255:
                    rotation = rot
            except (TypeError, ValueError):
                pass
            break

    shrink = cur.alignment.shrink_to_fit
    if "shrinkToFit" in style_dict and style_dict["shrinkToFit"] is not None:
        shrink = _parse_bool(style_dict["shrinkToFit"])

    num_fmt = cur.num_fmt
    ct = style_dict.get("ct") if isinstance(style_dict.get("ct"), dict) else {}
    for candidate in (
        ct.get("fa"),
        style_dict.get("nf"),
        style_dict.get("numFmt"),
        style_dict.get("numberFormat"),
        style_dict.get("format") if isinstance(style_dict.get("format"), str) else None,
    ):
        if isinstance(candidate, str) and candidate.strip():
            num_fmt = candidate.strip()
            break

    return CellStyle(
        font=font,
        fill_color=fill_color,
        border=border,
        alignment=AlignmentSpec(
            horizontal=h_align,
            vertical=v_align,
            wrap_text=wrap_text,
            indent=indent,
            text_rotation=rotation,
            shrink_to_fit=shrink,
        ),
        num_fmt=num_fmt,
    )


def _split_lakesheet_vstore_tokens(encoded: str) -> list[str]:
    """Split underscore-delimited Yuque vStore tokens while keeping JSON objects (e.g. d{...}) intact."""
    tokens: list[str] = []
    buf: list[str] = []
    brace_depth = 0
    in_string = False
    escaped = False
    for ch in encoded:
        if in_string:
            buf.append(ch)
            if escaped:
                escaped = False
            elif ch == "\\":
                escaped = True
            elif ch == '"':
                in_string = False
            continue
        if ch == '"' and brace_depth > 0:
            in_string = True
            buf.append(ch)
            continue
        if ch == "{":
            brace_depth += 1
            buf.append(ch)
            continue
        if ch == "}" and brace_depth > 0:
            brace_depth -= 1
            buf.append(ch)
            continue
        if ch == "_" and brace_depth == 0:
            if buf:
                tokens.append("".join(buf))
                buf.clear()
            continue
        buf.append(ch)
    if buf:
        tokens.append("".join(buf))
    return tokens


def _decode_lakesheet_vstore_style(
    style_ref: Any,
    vstore: dict[str, Any] | None,
    cache: dict[int, dict[str, Any]],
) -> dict[str, Any]:
    """Decode a Yuque LakeSheet 3.x vStore style reference (int index) into a standard style dict."""
    if not isinstance(vstore, dict) or style_ref is None or isinstance(style_ref, bool):
        return {}
    if isinstance(style_ref, dict):
        return style_ref
    try:
        idx = int(style_ref)
    except (TypeError, ValueError):
        return {}
    if idx in cache:
        return cache[idx]
    style_table = vstore.get("style")
    if not isinstance(style_table, list) or not (0 <= idx < len(style_table)):
        return {}
    raw = style_table[idx]
    if isinstance(raw, dict):
        cache[idx] = raw
        return raw
    if not isinstance(raw, str) or not raw:
        cache[idx] = {}
        return {}

    decoded: dict[str, Any] = {}
    for token in _split_lakesheet_vstore_tokens(raw):
        if len(token) < 2:
            continue
        prefix = token[0]
        val_part = token[1:]
        prop = LAKESHEET_VSTORE_STYLE_KEYS.get(prefix)
        if not prop:
            continue
        if prop in LAKESHEET_VSTORE_STYLE_TOKENS:
            mapped = LAKESHEET_VSTORE_STYLE_TOKENS[prop].get(val_part)
            if mapped is not None:
                decoded[prop] = mapped
        elif prop == "fontSize":
            try:
                decoded[prop] = int(val_part)
            except ValueError:
                pass
        elif prop == "border":
            try:
                parsed_border = json.loads(val_part)
                if isinstance(parsed_border, dict):
                    decoded[prop] = parsed_border
            except json.JSONDecodeError:
                pass
        else:
            lookup = vstore.get(f"style_{prop}")
            if isinstance(lookup, list):
                try:
                    sub_idx = int(val_part)
                    if 0 <= sub_idx < len(lookup):
                        decoded[prop] = lookup[sub_idx]
                except ValueError:
                    pass
    cache[idx] = decoded
    return decoded


def _decode_lakesheet_vstore_type(
    type_ref: Any,
    vstore: dict[str, Any] | None,
    cache: dict[int, dict[str, Any]],
) -> dict[str, Any]:
    """Decode a Yuque LakeSheet 3.x vStore cell type reference (int index) into a type dict."""
    if not isinstance(vstore, dict) or type_ref is None or isinstance(type_ref, bool):
        return {}
    if isinstance(type_ref, dict):
        return type_ref
    try:
        idx = int(type_ref)
    except (TypeError, ValueError):
        return {}
    if idx in cache:
        return cache[idx]
    type_table = vstore.get("type")
    if not isinstance(type_table, list) or not (0 <= idx < len(type_table)):
        return {}
    raw = type_table[idx]
    if isinstance(raw, dict):
        cache[idx] = raw
        return raw
    if not isinstance(raw, str) or not raw:
        cache[idx] = {}
        return {}

    decoded: dict[str, Any] = {}
    for token in _split_lakesheet_vstore_tokens(raw):
        if len(token) < 2:
            continue
        prefix = token[0]
        val_part = token[1:]
        prop = LAKESHEET_VSTORE_TYPE_KEYS.get(prefix)
        if not prop:
            continue
        if prop == "name":
            mapped = LAKESHEET_VSTORE_TYPE_NAMES.get(val_part)
            if mapped:
                decoded[prop] = mapped
        elif prop == "decimal":
            try:
                decoded[prop] = max(0, min(10, int(val_part)))
            except ValueError:
                pass
        elif prop == "formatter":
            mapped_fmt = LAKESHEET_VSTORE_DATE_FORMATTERS.get(val_part)
            if mapped_fmt:
                decoded[prop] = mapped_fmt
        elif prop == "symbol":
            decoded[prop] = val_part
        elif prop == "lang":
            decoded[prop] = "sheet-cn" if val_part == "1" else "sheet-en"
        else:
            lookup = vstore.get(f"type_{prop}")
            if isinstance(lookup, list):
                try:
                    sub_idx = int(val_part)
                    if 0 <= sub_idx < len(lookup):
                        decoded[prop] = lookup[sub_idx]
                except ValueError:
                    pass
    cache[idx] = decoded
    return decoded


def _lakesheet_type_to_num_fmt(type_dict: dict[str, Any]) -> str | None:
    if not isinstance(type_dict, dict):
        return None
    name = str(type_dict.get("name") or "").strip().lower()
    if not name or name == "auto":
        return None
    if name == "text":
        return "@"
    decimal = type_dict.get("decimal")
    dec_suffix = f".{'0' * max(0, min(10, int(decimal)))}" if isinstance(decimal, int) and decimal > 0 else ""
    if name == "number":
        return f"#,##0{dec_suffix}"
    if name == "percentage":
        return f"0{dec_suffix}%"
    if name == "currency":
        symbol = str(type_dict.get("symbol") or "¥").replace('"', "")
        return f'"{symbol}"#,##0{dec_suffix or ".00"}'
    if name in {"date", "time", "datetime"}:
        fmt = str(type_dict.get("formatter") or "").strip()
        if fmt:
            return fmt
        return {"date": "yyyy-mm-dd", "time": "hh:mm:ss", "datetime": "yyyy-mm-dd hh:mm:ss"}[name]
    return None


def _lookup_named_style(style_ref: Any, style_maps: list[Any]) -> dict[str, Any]:
    if isinstance(style_ref, dict):
        return style_ref
    if style_ref is None or isinstance(style_ref, bool):
        return {}
    for container in style_maps:
        if isinstance(container, dict):
            for candidate_key in (style_ref, str(style_ref)):
                found = container.get(candidate_key)
                if isinstance(found, dict):
                    return found
        elif isinstance(container, list):
            try:
                idx = int(style_ref)
                if 0 <= idx < len(container) and isinstance(container[idx], dict):
                    return container[idx]
            except (TypeError, ValueError):
                continue
    return {}


def _parse_lakesheet_offset_rich_runs(
    raw_ranges: list[Any],
    plain_text: str,
    base_font: FontSpec,
    *,
    vstore: dict[str, Any] | None = None,
    vstore_style_cache: dict[int, dict[str, Any]] | None = None,
) -> tuple[list[RichTextRun] | None, list[str]]:
    """Slice plain_text using Yuque LakeSheet inclusive [start, end] rich-text style intervals."""
    if not plain_text or not raw_ranges:
        return None, []
    text_len = len(plain_text)
    cache = vstore_style_cache if vstore_style_cache is not None else {}
    spans: list[tuple[int, int, dict[str, Any]]] = []
    links: list[str] = []

    for item in raw_ranges:
        if not isinstance(item, dict):
            continue
        raw_start = item.get("t") if "t" in item else item.get("start")
        raw_end = item.get("e") if "e" in item else item.get("end")
        if raw_start is None or raw_end is None:
            continue
        try:
            start = max(0, int(raw_start))
            # Yuque LakeSheet range endpoints (t..e / start..end) are inclusive character indices.
            end = min(text_len, int(raw_end) + 1)
        except (TypeError, ValueError):
            continue
        if start >= end:
            continue

        style_dict: dict[str, Any] = {}
        if isinstance(item.get("style"), dict):
            style_dict.update(item["style"])
        if "s" in item and item["s"] is not None:
            if isinstance(item["s"], dict):
                style_dict.update(item["s"])
            else:
                style_dict.update(_decode_lakesheet_vstore_style(item["s"], vstore, cache))
        raw_link = item.get("l") or item.get("link")
        if isinstance(raw_link, str) and raw_link.strip():
            links.append(raw_link.strip())
        elif isinstance(raw_link, dict):
            u = str(raw_link.get("url") or raw_link.get("href") or "").strip()
            if u:
                links.append(u)
        if style_dict:
            spans.append((start, end, style_dict))

    if not spans:
        return None, links

    boundaries = sorted({0, text_len, *(s for s, _, _ in spans), *(e for _, e, _ in spans)})
    runs: list[RichTextRun] = []
    has_distinct_style = False
    for left, right in zip(boundaries, boundaries[1:]):
        if left >= right:
            continue
        seg_text = plain_text[left:right]
        seg_font = base_font
        seg_bg: str | None = None
        for s_start, s_end, s_dict in spans:
            if s_start <= left and right <= s_end:
                seg_font = _extract_font_spec(s_dict, seg_font)
                for bg_key in ("backColor", "bg", "background", "backgroundColor", "highlight", "fill"):
                    if s_dict.get(bg_key):
                        parsed_bg = normalize_color_argb(s_dict[bg_key])
                        if parsed_bg:
                            seg_bg = parsed_bg
                            break
                        if s_dict[bg_key] is True:
                            seg_bg = DEFAULT_HIGHLIGHT_BG
                            break
        if seg_font != base_font or seg_bg:
            has_distinct_style = True
        if runs and runs[-1].font == seg_font and runs[-1].bg_color == seg_bg:
            runs[-1] = RichTextRun(text=runs[-1].text + seg_text, font=seg_font, bg_color=seg_bg)
        else:
            runs.append(RichTextRun(text=seg_text, font=seg_font, bg_color=seg_bg))

    if not runs or (not has_distinct_style and len(runs) == 1):
        return None, links
    return runs, links


def _parse_rich_runs_from_cell(
    cell: dict[str, Any],
    base_font: FontSpec,
    *,
    plain_text: str | None = None,
    vstore: dict[str, Any] | None = None,
    vstore_style_cache: dict[int, dict[str, Any]] | None = None,
) -> tuple[list[RichTextRun] | None, list[str]]:
    # Yuque LakeSheet 3.x offset-based rich text: cell["r"] = [{"t": start, "e": end, "s": style_idx, "l": link}]
    if isinstance(plain_text, str) and plain_text:
        if isinstance(cell.get("r"), list) and cell["r"]:
            offset_runs, links = _parse_lakesheet_offset_rich_runs(
                cell["r"], plain_text, base_font, vstore=vstore, vstore_style_cache=vstore_style_cache
            )
            if offset_runs or links:
                return offset_runs, links
        if (
            isinstance(cell.get("richText"), list)
            and cell["richText"]
            and isinstance(cell["richText"][0], dict)
            and ("start" in cell["richText"][0] or "t" in cell["richText"][0])
            and "text" not in cell["richText"][0]
            and "v" not in cell["richText"][0]
        ):
            offset_runs, links = _parse_lakesheet_offset_rich_runs(
                cell["richText"], plain_text, base_font, vstore=vstore, vstore_style_cache=vstore_style_cache
            )
            if offset_runs or links:
                return offset_runs, links

    raw_runs = None
    ct = cell.get("ct")
    if isinstance(ct, dict) and isinstance(ct.get("s"), list) and ct["s"]:
        raw_runs = ct["s"]
    elif isinstance(cell.get("runs"), list) and cell["runs"]:
        raw_runs = cell["runs"]
    elif isinstance(cell.get("richText"), list) and cell["richText"]:
        raw_runs = cell["richText"]
    elif isinstance(cell.get("v"), dict):
        v_obj = cell["v"]
        for key in ("runs", "richText", "segments", "s"):
            if isinstance(v_obj.get(key), list) and v_obj[key]:
                raw_runs = v_obj[key]
                break
    elif isinstance(cell.get("v"), list) and cell["v"]:
        raw_runs = cell["v"]

    if not raw_runs:
        return None, []

    runs: list[RichTextRun] = []
    has_distinct_style = False
    for item in raw_runs:
        if isinstance(item, str):
            runs.append(RichTextRun(text=item, font=base_font))
            continue
        if not isinstance(item, dict):
            runs.append(RichTextRun(text=str(item), font=base_font))
            continue
        text = ""
        for key in ("v", "text", "t", "value", "plainText", "content"):
            if item.get(key) is not None:
                text = str(item[key])
                break
        if not text:
            continue
        style_src = dict(item)
        if isinstance(item.get("style"), dict):
            style_src.update(item["style"])
        if isinstance(item.get("s"), dict):
            style_src.update(item["s"])
        font = _extract_font_spec(style_src, base_font)
        bg_color = None
        for bg_key in ("bg", "background", "backgroundColor", "backColor", "highlight", "fill"):
            if style_src.get(bg_key):
                bg_color = normalize_color_argb(style_src[bg_key])
                if not bg_color and style_src[bg_key] is True:
                    bg_color = DEFAULT_HIGHLIGHT_BG
                break
        if font != base_font or bg_color:
            has_distinct_style = True
        runs.append(RichTextRun(text=text, font=font, bg_color=bg_color))

    if not runs:
        return None, []
    if not has_distinct_style and len(runs) == 1:
        return None, []
    return runs, []


def _extract_cell_raw_value(
    cell: Any,
    select_options: dict[str, Any] | None = None,
) -> tuple[Any, str | None, str | None, str | None]:
    """Return (python_value, formula, inline_link_url, inline_select_bg) from a LakeSheet cell."""
    if not isinstance(cell, dict):
        return cell, None, None, None

    formula = None
    for key in ("f", "formula"):
        if isinstance(cell.get(key), str) and cell[key].strip():
            formula = cell[key].strip()
            break

    val = cell.get("v")
    if val is None and "value" in cell:
        val = cell["value"]

    inline_link: str | None = None
    inline_bg: str | None = None

    if isinstance(val, dict):
        if not formula and isinstance(val.get("formula"), str) and val["formula"].strip():
            formula = val["formula"].strip()
            val = val.get("value")
        elif val.get("class") == "link":
            inline_link = str(val.get("url") or val.get("href") or "").strip() or None
            val = str(val.get("text") or val.get("title") or inline_link or "")
        elif val.get("class") == "select":
            selected = val.get("value")
            selected_list = [str(x) for x in selected if x is not None and str(x)] if isinstance(selected, list) else (
                [str(selected)] if selected not in (None, "") else []
            )
            options = val.get("options")
            if not options and val.get("optionId") and isinstance(select_options, dict):
                opt_entry = select_options.get(str(val["optionId"]))
                if isinstance(opt_entry, dict):
                    options = opt_entry.get("options")
            if isinstance(options, list) and selected_list:
                opt_colors = {
                    str(opt.get("value") or opt.get("text") or ""): opt.get("color")
                    for opt in options
                    if isinstance(opt, dict)
                }
                for sel in selected_list:
                    c_raw = opt_colors.get(sel)
                    if c_raw:
                        palette = YUQUE_LABEL_PALETTE.get(str(c_raw).strip().lower())
                        inline_bg = palette[0] if palette else normalize_color_argb(c_raw)
                        if inline_bg:
                            break
            val = ", ".join(selected_list) if selected_list else ""
        else:
            for key in ("text", "plainText", "value", "content", "label", "name"):
                if val.get(key) is not None:
                    val = val[key]
                    break
            else:
                if isinstance(val.get("runs"), list):
                    val = "".join(
                        str(item.get("text") or item.get("v") or "")
                        for item in val["runs"]
                        if isinstance(item, dict)
                    )
                else:
                    val = json.dumps(val, ensure_ascii=False, separators=(",", ":"))
    elif isinstance(val, list):
        val = "".join(
            str(item.get("text") or item.get("v") or "") if isinstance(item, dict) else str(item)
            for item in val
        )

    if val is None and isinstance(cell.get("m"), str):
        val = cell["m"]
    return val, formula, inline_link, inline_bg


def _format_comment_entry(raw: Any) -> tuple[str, str, bool] | None:
    if raw is None:
        return None
    if isinstance(raw, str):
        text = raw.strip()
        return (text, "语雀", False) if text else None
    if isinstance(raw, list):
        pieces: list[str] = []
        author = "语雀"
        visible = False
        for item in raw:
            parsed = _format_comment_entry(item)
            if parsed:
                t, a, v = parsed
                pieces.append(f"{a}：{t}" if a and a != "语雀" else t)
                if author == "语雀" and a:
                    author = a
                visible = visible or v
        if not pieces:
            return None
        return ("\n".join(pieces), author, visible)
    if not isinstance(raw, dict):
        return None
    text = ""
    for key in ("value", "text", "content", "body", "note", "comment", "message", "description"):
        if raw.get(key) not in (None, ""):
            text = str(raw[key]).strip()
            break
    if not text:
        return None
    author = ""
    for key in ("author", "user", "userName", "creator", "nick", "name"):
        val = raw.get(key)
        if isinstance(val, dict):
            author = str(val.get("name") or val.get("login") or "").strip()
        elif val:
            author = str(val).strip()
        if author:
            break
    created_at = str(raw.get("time") or raw.get("created_at") or raw.get("createdAt") or "").strip()
    if created_at and created_at not in text:
        text = f"[{created_at}] {text}"
    visible = _parse_bool(raw.get("isshow") or raw.get("visible") or raw.get("show"))
    return (text, author or "语雀", visible)


def _extract_tags_or_marks(cell: dict[str, Any]) -> tuple[list[str], str | None, str | None]:
    """Extract Yuque labels/tags/marks/checkboxes from a sheet cell."""
    texts: list[str] = []
    bg_argb: str | None = None
    fg_argb: str | None = None

    if "checked" in cell or "checkbox" in cell:
        checked = cell.get("checked") if "checked" in cell else cell.get("checkbox")
        if isinstance(checked, dict):
            checked = checked.get("checked") or checked.get("value")
        texts.append("☑" if _parse_bool(checked) else "☐")

    for key in ("tags", "labels", "marks", "badges"):
        items = cell.get(key)
        if isinstance(items, list):
            for item in items:
                if isinstance(item, str) and item.strip():
                    texts.append(f"[{item.strip()}]")
                elif isinstance(item, dict):
                    lbl = str(item.get("label") or item.get("text") or item.get("name") or item.get("value") or "").strip()
                    if lbl:
                        texts.append(f"[{lbl}]")
                    c_val = item.get("color") or item.get("bg") or item.get("backgroundColor")
                    if c_val and not bg_argb:
                        palette = YUQUE_LABEL_PALETTE.get(str(c_val).strip().lower())
                        if palette:
                            bg_argb, fg_argb = palette
                        else:
                            bg_argb = normalize_color_argb(c_val)
    for key in ("label", "tag", "mark", "badge", "flag"):
        item = cell.get(key)
        if isinstance(item, str) and item.strip():
            texts.append(f"[{item.strip()}]")
        elif isinstance(item, dict):
            lbl = str(item.get("label") or item.get("text") or item.get("name") or item.get("value") or "").strip()
            if lbl:
                texts.append(f"[{lbl}]")
            c_val = item.get("color") or item.get("bg") or item.get("backgroundColor")
            if c_val and not bg_argb:
                palette = YUQUE_LABEL_PALETTE.get(str(c_val).strip().lower())
                if palette:
                    bg_argb, fg_argb = palette
                else:
                    bg_argb = normalize_color_argb(c_val)
    return texts, bg_argb, fg_argb


def _extract_coord_key(raw_key: Any) -> tuple[int, int] | None:
    text = str(raw_key or "").strip()
    if not text:
        return None
    if "_" in text or "," in text or ":" in text:
        sep = "_" if "_" in text else ("," if "," in text else ":")
        parts = text.split(sep, 1)
        try:
            r, c = int(parts[0]), int(parts[1])
            if r >= 0 and c >= 0:
                return r, c
        except ValueError:
            pass
    return parse_cell_ref(text)


def _apply_lakesheet_border_info(ws: XlsxWorksheet, border_info: Any) -> None:
    if not isinstance(border_info, list):
        return
    for item in border_info:
        if not isinstance(item, dict):
            continue
        range_type = str(item.get("rangeType") or "").lower()
        if range_type == "cell" and isinstance(item.get("value"), dict):
            val = item["value"]
            try:
                r = int(val.get("row_index"))
                c = int(val.get("col_index"))
            except (TypeError, ValueError):
                continue
            if r < 0 or c < 0:
                continue
            if r >= EXCEL_MAX_ROWS or c >= EXCEL_MAX_COLS:
                raise ExcelExportLimitError(
                    f"边框单元格坐标 ({r + 1}, {c + 1}) 超出 Excel 上限（最大 {EXCEL_MAX_ROWS} 行 × {EXCEL_MAX_COLS} 列）"
                )
            border = _extract_border_spec({"bd": val})
            if not border.is_empty():
                existing = ws.cells.get((r, c))
                if existing:
                    existing.style = CellStyle(
                        font=existing.style.font,
                        fill_color=existing.style.fill_color,
                        border=border,
                        alignment=existing.style.alignment,
                        num_fmt=existing.style.num_fmt,
                    )
                else:
                    ws.budget.consume(1, "LakeSheet 单元格边框")
                    ws.cells[(r, c)] = CellRecord(value=None, style=CellStyle(border=border))
        elif range_type == "range":
            border_type = str(item.get("borderType") or "border-all").lower()
            side = BorderSide(
                style=_parse_border_style(item.get("style")) or "thin",
                color=normalize_color_argb(item.get("color")) or DEFAULT_BORDER_COLOR,
            )
            ranges = item.get("range") if isinstance(item.get("range"), list) else []
            for rng in ranges:
                if not isinstance(rng, dict):
                    continue
                row_pair = rng.get("row")
                col_pair = rng.get("column")
                if not (isinstance(row_pair, list) and len(row_pair) == 2 and isinstance(col_pair, list) and len(col_pair) == 2):
                    continue
                try:
                    r1, r2 = int(row_pair[0]), int(row_pair[1])
                    c1, c2 = int(col_pair[0]), int(col_pair[1])
                except (TypeError, ValueError):
                    continue
                if r1 > r2:
                    r1, r2 = r2, r1
                if c1 > c2:
                    c1, c2 = c2, c1
                if r1 < 0 or c1 < 0:
                    continue
                if r2 >= EXCEL_MAX_ROWS or c2 >= EXCEL_MAX_COLS:
                    raise ExcelExportLimitError(
                        f"LakeSheet 边框范围超出 Excel 上限（最大 {EXCEL_MAX_ROWS} 行 × {EXCEL_MAX_COLS} 列）"
                    )
                area = (r2 - r1 + 1) * (c2 - c1 + 1)
                ws.budget.consume(area, "LakeSheet 边框范围展开")
                for r in range(r1, r2 + 1):
                    for c in range(c1, c2 + 1):
                        existing = ws.cells.get((r, c))
                        cur_b = existing.style.border if existing else BorderSpec()
                        left, right, top, bottom = cur_b.left, cur_b.right, cur_b.top, cur_b.bottom
                        if border_type in {"border-all", "border-left"} or (border_type == "border-outside" and c == c1):
                            left = side
                        if border_type in {"border-all", "border-right"} or (border_type == "border-outside" and c == c2):
                            right = side
                        if border_type in {"border-all", "border-top"} or (border_type == "border-outside" and r == r1):
                            top = side
                        if border_type in {"border-all", "border-bottom"} or (border_type == "border-outside" and r == r2):
                            bottom = side
                        if border_type == "border-none":
                            left = right = top = bottom = BorderSide()
                        new_b = BorderSpec(left=left, right=right, top=top, bottom=bottom, diagonal=cur_b.diagonal)
                        if existing:
                            existing.style = CellStyle(
                                font=existing.style.font,
                                fill_color=existing.style.fill_color,
                                border=new_b,
                                alignment=existing.style.alignment,
                                num_fmt=existing.style.num_fmt,
                            )
                        else:
                            ws.cells[(r, c)] = CellRecord(value=None, style=CellStyle(border=new_b))


def _apply_lakesheet_merges(ws: XlsxWorksheet, sheet: dict[str, Any]) -> None:
    config = sheet.get("config") if isinstance(sheet.get("config"), dict) else {}
    sources = [
        sheet.get("mergeCells"),
        sheet.get("merges"),
        sheet.get("merge"),
        sheet.get("spans"),
        config.get("merge"),
    ]
    for source in sources:
        if isinstance(source, dict):
            entries = list(source.values())
        elif isinstance(source, list):
            entries = source
        else:
            continue
        for entry in entries:
            if isinstance(entry, str):
                parsed = parse_range_ref(entry)
                if parsed:
                    ws.add_merge(*parsed)
            elif isinstance(entry, dict):
                try:
                    if "r" in entry and "c" in entry:
                        r1 = int(entry["r"])
                        c1 = int(entry["c"])
                        rs = int(entry.get("rs") or entry.get("rowCount") or entry.get("rowspan") or 1)
                        cs = int(entry.get("cs") or entry.get("colCount") or entry.get("colspan") or 1)
                        ws.add_merge(r1, c1, r1 + max(1, rs) - 1, c1 + max(1, cs) - 1)
                    elif "row" in entry and "col" in entry:
                        r1 = int(entry["row"])
                        c1 = int(entry["col"])
                        rs = int(entry.get("rowCount") or entry.get("rowspan") or entry.get("rs") or 1)
                        cs = int(entry.get("colCount") or entry.get("colspan") or entry.get("cs") or 1)
                        ws.add_merge(r1, c1, r1 + max(1, rs) - 1, c1 + max(1, cs) - 1)
                    elif "s" in entry and "e" in entry and isinstance(entry["s"], dict) and isinstance(entry["e"], dict):
                        ws.add_merge(
                            int(entry["s"].get("r", 0)),
                            int(entry["s"].get("c", 0)),
                            int(entry["e"].get("r", 0)),
                            int(entry["e"].get("c", 0)),
                        )
                except (TypeError, ValueError):
                    continue


def _apply_lakesheet_dimensions_and_view(ws: XlsxWorksheet, sheet: dict[str, Any]) -> tuple[dict[int, dict[str, Any]], dict[int, dict[str, Any]]]:
    """Populate row heights, col widths, hidden rows/cols, freeze panes, gridlines, tab color, and return row/col style overrides."""
    config = sheet.get("config") if isinstance(sheet.get("config"), dict) else {}
    row_styles: dict[int, dict[str, Any]] = {}
    col_styles: dict[int, dict[str, Any]] = {}

    ws.tab_color = normalize_color_argb(sheet.get("tabColor") or sheet.get("color"))
    ws.hidden = _parse_bool(sheet.get("hidden"))
    if "showGridLines" in sheet:
        ws.show_grid_lines = _parse_bool(sheet["showGridLines"])
    elif "gridLines" in sheet:
        ws.show_grid_lines = _parse_bool(sheet["gridLines"])
    elif "hideGridLines" in sheet:
        ws.show_grid_lines = not _parse_bool(sheet["hideGridLines"])

    for key in ("frozenRowCount", "frozenRow", "freezeRow", "freezeRowCount"):
        if sheet.get(key) not in (None, ""):
            try:
                ws.freeze_row = max(0, int(sheet[key]))
            except (TypeError, ValueError):
                pass
    for key in ("frozenColCount", "frozenCol", "freezeCol", "freezeColCount"):
        if sheet.get(key) not in (None, ""):
            try:
                ws.freeze_col = max(0, int(sheet[key]))
            except (TypeError, ValueError):
                pass
    frozen = sheet.get("frozen") or sheet.get("freeze")
    if isinstance(frozen, dict):
        if isinstance(frozen.get("range"), dict):
            rng = frozen["range"]
            if rng.get("row_focus") is not None:
                ws.freeze_row = max(ws.freeze_row, int(rng["row_focus"]) + 1)
            if rng.get("column_focus") is not None:
                ws.freeze_col = max(ws.freeze_col, int(rng["column_focus"]) + 1)
        if frozen.get("row") is not None:
            ws.freeze_row = max(ws.freeze_row, int(frozen["row"]))
        if frozen.get("col") is not None or frozen.get("column") is not None:
            ws.freeze_col = max(ws.freeze_col, int(frozen.get("col") or frozen.get("column") or 0))
    elif isinstance(frozen, str):
        parsed = parse_cell_ref(frozen)
        if parsed:
            ws.freeze_row, ws.freeze_col = parsed

    for raw_map in (sheet.get("rows"), sheet.get("rowHeights"), config.get("rowlen")):
        if isinstance(raw_map, dict):
            for k, v in raw_map.items():
                try:
                    idx = int(str(k))
                except ValueError:
                    continue
                if idx < 0:
                    continue
                if isinstance(v, (int, float)):
                    ws.row_heights[idx] = max(12.0, round(float(v) * 0.75, 2))
                elif isinstance(v, dict):
                    h = v.get("size") or v.get("height") or v.get("h") or v.get("len")
                    if isinstance(h, (int, float)) and h > 0:
                        ws.row_heights[idx] = max(12.0, round(float(h) * 0.75, 2))
                    if _parse_bool(v.get("hidden") or v.get("visible") is False):
                        ws.hidden_rows.add(idx)
                    if isinstance(v.get("style"), dict):
                        row_styles[idx] = v["style"]
        elif isinstance(raw_map, list):
            for idx, v in enumerate(raw_map):
                if isinstance(v, dict):
                    h = v.get("size") or v.get("height") or v.get("h")
                    if isinstance(h, (int, float)) and h > 0:
                        ws.row_heights[idx] = max(12.0, round(float(h) * 0.75, 2))
                    if v.get("hidden") is True or v.get("visible") is False:
                        ws.hidden_rows.add(idx)
                    if isinstance(v.get("style"), dict):
                        row_styles[idx] = v["style"]

    if isinstance(config.get("rowhidden"), dict):
        for k, v in config["rowhidden"].items():
            if _parse_bool(v):
                try:
                    ws.hidden_rows.add(int(str(k)))
                except ValueError:
                    pass

    for raw_map in (sheet.get("columns"), sheet.get("cols"), sheet.get("colWidths"), sheet.get("columnWidths"), config.get("columnlen")):
        if isinstance(raw_map, dict):
            for k, v in raw_map.items():
                try:
                    idx = int(str(k))
                except ValueError:
                    continue
                if idx < 0:
                    continue
                if isinstance(v, (int, float)) and v > 0:
                    ws.col_widths[idx] = max(4.0, round(float(v) / 7.5, 2))
                elif isinstance(v, dict):
                    w = v.get("size") or v.get("width") or v.get("w") or v.get("len")
                    if isinstance(w, (int, float)) and w > 0:
                        ws.col_widths[idx] = max(4.0, round(float(w) / 7.5, 2))
                    if v.get("hidden") is True or v.get("visible") is False:
                        ws.hidden_cols.add(idx)
                    if isinstance(v.get("style"), dict):
                        col_styles[idx] = v["style"]
        elif isinstance(raw_map, list):
            for idx, v in enumerate(raw_map):
                if isinstance(v, dict):
                    w = v.get("size") or v.get("width") or v.get("w")
                    if isinstance(w, (int, float)) and w > 0:
                        ws.col_widths[idx] = max(4.0, round(float(w) / 7.5, 2))
                    if v.get("hidden") is True or v.get("visible") is False:
                        ws.hidden_cols.add(idx)
                    if isinstance(v.get("style"), dict):
                        col_styles[idx] = v["style"]

    if isinstance(config.get("colhidden"), dict):
        for k, v in config["colhidden"].items():
            if _parse_bool(v):
                try:
                    ws.hidden_cols.add(int(str(k)))
                except ValueError:
                    pass

    af = sheet.get("autoFilter") or sheet.get("filter") or sheet.get("filter_select")
    if isinstance(af, str) and parse_range_ref(af):
        ws.auto_filter = af.strip()
    elif isinstance(af, dict):
        if isinstance(af.get("range"), str) and parse_range_ref(af["range"]):
            ws.auto_filter = af["range"].strip()
        elif isinstance(af.get("row"), list) and isinstance(af.get("column"), list) and len(af["row"]) == 2 and len(af["column"]) == 2:
            ws.auto_filter = f"{cell_ref(int(af['row'][0]), int(af['column'][0]))}:{cell_ref(int(af['row'][1]), int(af['column'][1]))}"

    dvs = sheet.get("dataValidations") or sheet.get("validations") or sheet.get("dataVerification")
    if isinstance(dvs, dict):
        for raw_key, item in dvs.items():
            if not isinstance(item, dict):
                continue
            coord = _extract_coord_key(raw_key)
            sqref = str(item.get("sqref") or item.get("range") or (cell_ref(*coord) if coord else "")).strip()
            if not sqref:
                continue
            dv_type = str(item.get("type") or "list").strip()
            if dv_type in {"dropdown", "select", "list"}:
                dv_type = "list"
            val1 = item.get("formula1") or item.get("value1") or item.get("options") or ""
            if isinstance(val1, list):
                val1 = '"' + ",".join(str(x).replace('"', '""') for x in val1) + '"'
            elif dv_type == "list" and isinstance(val1, str) and val1 and not val1.startswith(("=", '"')):
                val1 = '"' + val1.replace('"', '""') + '"'
            ws.data_validations.append(
                DataValidationSpec(
                    sqref=sqref,
                    validation_type=dv_type,
                    formula1=str(val1),
                    formula2=str(item.get("formula2") or item.get("value2") or ""),
                    prompt_title=str(item.get("promptTitle") or ""),
                    prompt=str(item.get("prompt") or item.get("hintText") or ""),
                )
            )
    elif isinstance(dvs, list):
        for item in dvs:
            if not isinstance(item, dict):
                continue
            sqref = str(item.get("sqref") or item.get("range") or "").strip()
            if not sqref:
                continue
            dv_type = str(item.get("type") or "list").strip()
            if dv_type in {"dropdown", "select", "list"}:
                dv_type = "list"
            val1 = item.get("formula1") or item.get("value1") or item.get("options") or ""
            if isinstance(val1, list):
                val1 = '"' + ",".join(str(x).replace('"', '""') for x in val1) + '"'
            elif dv_type == "list" and isinstance(val1, str) and val1 and not val1.startswith(("=", '"')):
                val1 = '"' + val1.replace('"', '""') + '"'
            ws.data_validations.append(
                DataValidationSpec(
                    sqref=sqref,
                    validation_type=dv_type,
                    formula1=str(val1),
                    formula2=str(item.get("formula2") or item.get("value2") or ""),
                    prompt_title=str(item.get("promptTitle") or ""),
                    prompt=str(item.get("prompt") or item.get("hintText") or ""),
                )
            )

    cfs = sheet.get("conditionalFormats") or sheet.get("conditionalFormatting") or sheet.get("luckysheet_conditionformat_save")
    if isinstance(cfs, list):
        for item in cfs:
            if not isinstance(item, dict):
                continue
            sqref = str(item.get("sqref") or item.get("range") or "").strip()
            if not sqref:
                continue
            fmt = item.get("format") if isinstance(item.get("format"), dict) else item
            cf_font = _extract_font_spec(fmt) if any(k in fmt for k in ("fc", "color", "textColor", "bold", "bl", "italic", "it")) else None
            cf_fill = normalize_color_argb(fmt.get("bg") or fmt.get("backgroundColor") or fmt.get("cellColor") or fmt.get("fill"))
            cf_border = _extract_border_spec(fmt)
            ws.conditional_formats.append(
                ConditionalFormatRule(
                    sqref=sqref,
                    rule_type=str(item.get("type") or "containsText"),
                    operator=str(item.get("operator")) if item.get("operator") else None,
                    formula=str(item.get("formula") or ""),
                    text=str(item.get("text") or ""),
                    font=cf_font,
                    fill_color=cf_fill,
                    border=cf_border if not cf_border.is_empty() else None,
                )
            )

    return row_styles, col_styles


def _iter_lakesheet_raw_cells(sheet: dict[str, Any]):
    yielded = False
    raw_data = sheet.get("data")
    if isinstance(raw_data, dict):
        for raw_row, row_cells in raw_data.items():
            try:
                r = int(str(raw_row))
            except ValueError:
                continue
            if r < 0 or not isinstance(row_cells, dict):
                continue
            for raw_col, cell in row_cells.items():
                try:
                    c = int(str(raw_col))
                except ValueError:
                    continue
                if c >= 0 and cell is not None:
                    yielded = True
                    yield (r, c, cell)
    elif isinstance(raw_data, list):
        for r, row_cells in enumerate(raw_data):
            if not isinstance(row_cells, list):
                continue
            for c, cell in enumerate(row_cells):
                if cell is not None:
                    yielded = True
                    yield (r, c, cell)

    if not yielded and isinstance(sheet.get("celldata"), list):
        for entry in sheet["celldata"]:
            if not isinstance(entry, dict):
                continue
            try:
                r = int(entry["r"])
                c = int(entry["c"])
            except (KeyError, TypeError, ValueError):
                continue
            if r >= 0 and c >= 0 and entry.get("v") is not None:
                yield (r, c, entry["v"])


def _populate_lakesheet_sheet(
    ws: XlsxWorksheet,
    sheet: dict[str, Any],
    global_context: dict[str, Any],
) -> None:
    row_styles, col_styles = _apply_lakesheet_dimensions_and_view(ws, sheet)
    vstore = sheet.get("vStore") if isinstance(sheet.get("vStore"), dict) else None
    vstore_style_cache: dict[int, dict[str, Any]] = {}
    vstore_type_cache: dict[int, dict[str, Any]] = {}
    resolved_vstore_cell_style_cache: dict[tuple[Any, Any], CellStyle] = {}
    select_options = global_context.get("selectOptions") if isinstance(global_context.get("selectOptions"), dict) else None
    style_maps = [
        sheet.get("styles"),
        sheet.get("styleMap"),
        sheet.get("namedStyles"),
        global_context.get("styles"),
        global_context.get("namedStyles"),
    ]
    default_style = _extract_cell_style(sheet.get("defaultStyle") or {})

    sheet_hyperlinks: dict[tuple[int, int], tuple[str, str | None]] = {}
    for hl_source in (sheet.get("hyperlinks"), sheet.get("links")):
        if isinstance(hl_source, dict):
            for k, v in hl_source.items():
                coord = _extract_coord_key(k)
                if not coord:
                    continue
                if isinstance(v, str) and v.strip():
                    sheet_hyperlinks[coord] = (v.strip(), None)
                elif isinstance(v, dict):
                    url = str(v.get("linkAddress") or v.get("url") or v.get("href") or "").strip()
                    tip = str(v.get("linkTooltip") or v.get("tooltip") or v.get("title") or "").strip() or None
                    if url:
                        sheet_hyperlinks[coord] = (url, tip)

    for cmt_source in (sheet.get("comments"), sheet.get("notes"), sheet.get("annotations")):
        if isinstance(cmt_source, dict):
            for k, v in cmt_source.items():
                coord = _extract_coord_key(k)
                parsed = _format_comment_entry(v)
                if coord and parsed:
                    ws.add_comment(coord[0], coord[1], parsed[0], parsed[1], parsed[2])
        elif isinstance(cmt_source, list):
            for item in cmt_source:
                if not isinstance(item, dict):
                    continue
                r = item.get("r") if "r" in item else item.get("row")
                c = item.get("c") if "c" in item else item.get("col")
                coord = None
                if r is not None and c is not None:
                    try:
                        coord = (int(r), int(c))
                    except (TypeError, ValueError):
                        coord = None
                elif item.get("ref") or item.get("cell"):
                    coord = _extract_coord_key(item.get("ref") or item.get("cell"))
                parsed = _format_comment_entry(item)
                if coord and parsed:
                    ws.add_comment(coord[0], coord[1], parsed[0], parsed[1], parsed[2])

    # Top-level envelope notes keyed by sheet index -> {"row:col": note}
    top_notes = global_context.get("notes")
    if isinstance(top_notes, dict) and sheet.get("index") is not None:
        sheet_notes = top_notes.get(str(sheet["index"])) or top_notes.get(sheet["index"])
        if isinstance(sheet_notes, dict):
            for k, v in sheet_notes.items():
                coord = _extract_coord_key(k)
                parsed = _format_comment_entry(v)
                if coord and parsed:
                    ws.add_comment(coord[0], coord[1], parsed[0], parsed[1], parsed[2])

    vstore_simple_keys = frozenset({"s", "t", "v", "r", "n"})
    max_scanned_cells = max(ws.budget.limit * 4, 4096)
    scanned_cells = 0
    for r, c, cell in _iter_lakesheet_raw_cells(sheet):
        scanned_cells += 1
        if scanned_cells > max_scanned_cells:
            raise ExcelExportLimitError(
                f"LakeSheet 原始单元格数量超过安全上限（{max_scanned_cells}），已终止当前文档导出"
            )
        has_row_or_col_style = (c in col_styles) or (r in row_styles)
        if not isinstance(cell, dict):
            base_style = default_style
            if c in col_styles:
                base_style = _extract_cell_style(col_styles[c], base_style)
            if r in row_styles:
                base_style = _extract_cell_style(row_styles[r], base_style)
            ws.set_cell(r, c, cell, style=base_style)
            continue

        s_ref = cell.get("s")
        t_ref = cell.get("t")
        if (
            vstore is not None
            and not has_row_or_col_style
            and cell.keys() <= vstore_simple_keys
            and not isinstance(s_ref, (dict, bool))
            and not isinstance(t_ref, (dict, bool))
        ):
            cache_key = (s_ref, t_ref)
            cached_style = resolved_vstore_cell_style_cache.get(cache_key)
            if cached_style is None:
                v_style_dict = dict(_decode_lakesheet_vstore_style(s_ref, vstore, vstore_style_cache))
                if t_ref is not None:
                    type_dict = _decode_lakesheet_vstore_type(t_ref, vstore, vstore_type_cache)
                    num_fmt = _lakesheet_type_to_num_fmt(type_dict)
                    if num_fmt and "numFmt" not in v_style_dict:
                        v_style_dict["numFmt"] = num_fmt
                cached_style = _extract_cell_style(v_style_dict, default_style) if v_style_dict else default_style
                resolved_vstore_cell_style_cache[cache_key] = cached_style
            cell_style = cached_style
        else:
            base_style = default_style
            if c in col_styles:
                base_style = _extract_cell_style(col_styles[c], base_style)
            if r in row_styles:
                base_style = _extract_cell_style(row_styles[r], base_style)

            merged_style_dict: dict[str, Any] = {}
            for ref_key in ("styleId", "s", "style"):
                if ref_key in cell and cell[ref_key] is not None and not isinstance(cell[ref_key], bool):
                    if ref_key == "s" and vstore is not None and not isinstance(cell[ref_key], dict):
                        merged_style_dict.update(_decode_lakesheet_vstore_style(cell[ref_key], vstore, vstore_style_cache))
                    merged_style_dict.update(_lookup_named_style(cell[ref_key], style_maps))
            if "t" in cell and vstore is not None and not isinstance(cell["t"], (dict, bool)):
                type_dict = _decode_lakesheet_vstore_type(cell["t"], vstore, vstore_type_cache)
                num_fmt = _lakesheet_type_to_num_fmt(type_dict)
                if num_fmt and "numFmt" not in merged_style_dict:
                    merged_style_dict["numFmt"] = num_fmt
            if isinstance(cell.get("type"), dict):
                num_fmt = _lakesheet_type_to_num_fmt(cell["type"])
                if num_fmt and "numFmt" not in merged_style_dict:
                    merged_style_dict["numFmt"] = num_fmt
            for k, v_item in cell.items():
                if k in {"v", "r", "n"}:
                    continue
                if k == "s" and not isinstance(v_item, bool):
                    continue
                if k == "t" and vstore is not None:
                    continue
                merged_style_dict[k] = v_item
            cell_style = _extract_cell_style(merged_style_dict, base_style)

        value, formula, inline_link, inline_select_bg = _extract_cell_raw_value(cell, select_options=select_options)
        plain_text = value if isinstance(value, str) else None
        rich_runs, rich_links = _parse_rich_runs_from_cell(
            cell,
            cell_style.font,
            plain_text=plain_text,
            vstore=vstore,
            vstore_style_cache=vstore_style_cache,
        )

        tag_texts, tag_bg, tag_fg = _extract_tags_or_marks(cell)
        if not tag_bg and inline_select_bg:
            tag_bg = inline_select_bg
        if tag_texts:
            prefix = " ".join(tag_texts)
            if rich_runs:
                rich_runs = [
                    RichTextRun(
                        text=prefix + (" " if any(run.text for run in rich_runs) else ""),
                        font=FontSpec(
                            name=cell_style.font.name,
                            size=cell_style.font.size,
                            color=tag_fg or cell_style.font.color,
                            bold=True,
                        ),
                    ),
                    *rich_runs,
                ]
            elif value is None or str(value) == "":
                value = prefix
            else:
                value = f"{prefix} {value}"
        if tag_bg and not cell_style.fill_color:
            cell_style = CellStyle(
                font=FontSpec(
                    name=cell_style.font.name,
                    size=cell_style.font.size,
                    color=cell_style.font.color or tag_fg,
                    bold=cell_style.font.bold,
                    italic=cell_style.font.italic,
                    underline=cell_style.font.underline,
                    strike=cell_style.font.strike,
                    vert_align=cell_style.font.vert_align,
                ),
                fill_color=tag_bg,
                border=cell_style.border,
                alignment=cell_style.alignment,
                num_fmt=cell_style.num_fmt,
            )

        if rich_runs:
            run_bgs = [(run.text, run.bg_color) for run in rich_runs if run.bg_color]
            if run_bgs:
                if not cell_style.fill_color:
                    cell_style = CellStyle(
                        font=cell_style.font,
                        fill_color=run_bgs[0][1],
                        border=cell_style.border,
                        alignment=cell_style.alignment,
                        num_fmt=cell_style.num_fmt,
                    )
                unique_bgs = {bg for _, bg in run_bgs}
                if len(unique_bgs) > 1 or len(run_bgs) < len(rich_runs):
                    summary = "; ".join(f"「{txt.strip()}」(#{bg[2:]})" for txt, bg in run_bgs if txt.strip())
                    if summary:
                        ws.add_comment(r, c, f"高亮标记：{summary}", author="语雀标记")

        hyperlink = inline_link
        hyperlink_tooltip = None
        if not hyperlink:
            for link_key in ("link", "hyperlink", "href", "url"):
                raw_link = cell.get(link_key)
                if isinstance(raw_link, str) and raw_link.strip():
                    hyperlink = raw_link.strip()
                    break
                if isinstance(raw_link, dict):
                    hyperlink = str(raw_link.get("url") or raw_link.get("href") or raw_link.get("linkAddress") or "").strip() or None
                    hyperlink_tooltip = str(raw_link.get("tooltip") or raw_link.get("title") or "").strip() or None
                    if hyperlink:
                        break
        if not hyperlink and rich_links:
            hyperlink = rich_links[0]
        if not hyperlink and (r, c) in sheet_hyperlinks:
            hyperlink, hyperlink_tooltip = sheet_hyperlinks[(r, c)]

        for cmt_key in ("n", "ps", "comment", "comments", "note", "notes", "annotation", "annotations"):
            if cell.get(cmt_key) is not None:
                parsed_cmt = _format_comment_entry(cell[cmt_key])
                if parsed_cmt:
                    ws.add_comment(r, c, parsed_cmt[0], parsed_cmt[1], parsed_cmt[2])

        is_empty_content = (
            (value is None or value == "")
            and formula is None
            and not rich_runs
            and not hyperlink
            and (r, c) not in ws.comments
        )
        if is_empty_content:
            has_visible_fill = bool(cell_style.fill_color and cell_style.fill_color != "FFFFFFFF")
            has_visible_border = not cell_style.border.is_empty()
            if not has_visible_fill and not has_visible_border:
                continue
            ws.set_cell(r, c, None, style=cell_style)
            continue

        display_text = "".join(run.text for run in rich_runs) if rich_runs else (str(value) if value is not None else "")
        if "\n" in display_text and not cell_style.alignment.wrap_text:
            cell_style = CellStyle(
                font=cell_style.font,
                fill_color=cell_style.fill_color,
                border=cell_style.border,
                alignment=AlignmentSpec(
                    horizontal=cell_style.alignment.horizontal,
                    vertical=cell_style.alignment.vertical or "center",
                    wrap_text=True,
                    indent=cell_style.alignment.indent,
                    text_rotation=cell_style.alignment.text_rotation,
                    shrink_to_fit=cell_style.alignment.shrink_to_fit,
                ),
                num_fmt=cell_style.num_fmt,
            )

        ws.set_cell(
            r,
            c,
            value,
            formula=formula,
            rich_runs=rich_runs,
            style=cell_style,
            hyperlink=hyperlink,
            hyperlink_tooltip=hyperlink_tooltip,
        )

    _apply_lakesheet_merges(ws, sheet)
    config = sheet.get("config") if isinstance(sheet.get("config"), dict) else {}
    _apply_lakesheet_border_info(ws, config.get("borderInfo") or sheet.get("borderInfo"))


def _append_comments_summary_sheet(wb: XlsxWorkbook, comments: list[dict[str, Any]]) -> None:
    normalized = [item for item in comments if isinstance(item, dict)]
    if not normalized:
        return
    ws = wb.add_sheet("批注与标注")
    ws.freeze_row = 1
    headers = ["序号", "类型", "定位/摘录", "批注与标注内容", "作者", "时间"]
    header_style = CellStyle(
        font=FontSpec(bold=True, color="FF1F2329"),
        fill_color="FFE6F4FF",
        border=BorderSpec(
            left=BorderSide("thin", DEFAULT_BORDER_COLOR),
            right=BorderSide("thin", DEFAULT_BORDER_COLOR),
            top=BorderSide("thin", DEFAULT_BORDER_COLOR),
            bottom=BorderSide("thin", DEFAULT_BORDER_COLOR),
        ),
        alignment=AlignmentSpec(horizontal="center", vertical="center", wrap_text=True),
    )
    body_border = BorderSpec(
        left=BorderSide("thin", DEFAULT_BORDER_COLOR),
        right=BorderSide("thin", DEFAULT_BORDER_COLOR),
        top=BorderSide("thin", DEFAULT_BORDER_COLOR),
        bottom=BorderSide("thin", DEFAULT_BORDER_COLOR),
    )
    for col, title in enumerate(headers):
        ws.set_cell(0, col, title, style=header_style)
    ws.row_heights[0] = 24.0

    for idx, item in enumerate(normalized, start=1):
        kind = str(item.get("kind") or ("划词标注" if item.get("quote") or item.get("selection") else "文档批注"))
        quote = str(item.get("quote") or item.get("selection") or item.get("anchor") or "").strip()
        body = str(item.get("body") or item.get("content") or item.get("text") or item.get("value") or "").strip()
        user = item.get("user")
        if isinstance(user, dict):
            author = str(user.get("name") or user.get("login") or "").strip()
        else:
            author = str(item.get("author") or user or "").strip()
        created = str(item.get("created_at") or item.get("createdAt") or item.get("time") or "").strip()

        row_style = CellStyle(
            border=body_border,
            alignment=AlignmentSpec(vertical="top", wrap_text=True),
        )
        ws.set_cell(idx, 0, idx, style=CellStyle(border=body_border, alignment=AlignmentSpec(horizontal="center", vertical="top")))
        ws.set_cell(idx, 1, kind, style=row_style)
        ws.set_cell(idx, 2, quote, style=row_style)
        ws.set_cell(idx, 3, body, style=row_style)
        ws.set_cell(idx, 4, author, style=row_style)
        ws.set_cell(idx, 5, created, style=row_style)

    ws.col_widths.update({0: 8.0, 1: 14.0, 2: 32.0, 3: 48.0, 4: 16.0, 5: 22.0})


def lakesheet_content_to_xlsx_bytes(
    content: Any,
    title: str,
    *,
    doc_id: str = "",
    source_url: str = "",
    include_source: bool = False,
    comments: list[dict[str, Any]] | None = None,
    max_decompressed_bytes: int = MAX_LAKESHEET_DECOMPRESSED_BYTES,
    max_cells: int = MAX_WORKBOOK_CELL_BUDGET,
) -> bytes:
    """Convert Yuque LakeSheet content directly to a styled .xlsx workbook."""
    sheets, global_context = decode_lakesheet_payload(
        content,
        max_decompressed_bytes=max_decompressed_bytes,
    )
    wb = XlsxWorkbook(title=title or "语雀表格", max_cells=max_cells)
    if include_source:
        if doc_id:
            wb.set_custom_property("yuque_doc_id", str(doc_id))
        if source_url:
            wb.set_custom_property("yuque_source_url", str(source_url))
        wb.set_custom_property("yuque_doc_format", "lakesheet")

    if not sheets:
        ws = wb.add_sheet("Sheet1")
        ws.set_cell(0, 0, "（空表格）", style=CellStyle(font=FontSpec(italic=True, color="FF8C8C8C")))
    else:
        def _sheet_sort_key(item: tuple[int, dict[str, Any]]) -> tuple[int, int]:
            pos, sh = item
            raw_idx = sh.get("index")
            if isinstance(raw_idx, (int, float)) and not isinstance(raw_idx, bool):
                return (int(raw_idx), pos)
            if isinstance(raw_idx, str) and raw_idx.strip().lstrip("-").isdigit():
                return (int(raw_idx.strip()), pos)
            return (10**9, pos)

        ordered_sheets = [sh for _, sh in sorted(enumerate(sheets), key=_sheet_sort_key)]
        for index, sheet in enumerate(ordered_sheets, start=1):
            name = str(sheet.get("name") or f"Sheet{index}").strip() or f"Sheet{index}"
            ws = wb.add_sheet(name, fallback=f"Sheet{index}")
            _populate_lakesheet_sheet(ws, sheet, global_context)

    if comments:
        _append_comments_summary_sheet(wb, comments)

    if include_source and (source_url or doc_id):
        info_ws = wb.add_sheet("来源信息")
        label_style = CellStyle(font=FontSpec(bold=True, color="FF595959"), fill_color=DEFAULT_HEADER_BG)
        info_ws.set_cell(0, 0, "文档标题", style=label_style)
        info_ws.set_cell(0, 1, title or "未命名")
        if source_url:
            info_ws.set_cell(1, 0, "来源链接", style=label_style)
            info_ws.set_cell(
                1,
                1,
                source_url,
                style=CellStyle(font=FontSpec(color="FF1677FF", underline="single")),
                hyperlink=source_url,
            )
        if doc_id:
            info_ws.set_cell(2, 0, "语雀文档ID", style=label_style)
            info_ws.set_cell(2, 1, str(doc_id))
        info_ws.col_widths.update({0: 16.0, 1: 60.0})

    return wb.to_bytes()


# ---------------------------------------------------------------------------
# Lake HTML document -> Excel (.xlsx) conversion
# ---------------------------------------------------------------------------


@dataclass
class _HtmlNode:
    tag: str
    attrs: dict[str, str] = field(default_factory=dict)
    children: list[_HtmlNode | str] = field(default_factory=list)


VOID_HTML_TAGS = {"br", "hr", "img", "input", "meta", "link", "col", "area", "base", "embed", "param", "source", "track", "wbr"}


class _LakeHtmlTreeBuilder(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.root = _HtmlNode("body")
        self.stack: list[_HtmlNode] = [self.root]

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        tag_low = tag.lower()
        node = _HtmlNode(tag_low, {k.lower(): (v or "") for k, v in attrs})
        self.stack[-1].children.append(node)
        if tag_low not in VOID_HTML_TAGS:
            self.stack.append(node)

    def handle_startendtag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        tag_low = tag.lower()
        node = _HtmlNode(tag_low, {k.lower(): (v or "") for k, v in attrs})
        self.stack[-1].children.append(node)

    def handle_endtag(self, tag: str) -> None:
        tag_low = tag.lower()
        for idx in range(len(self.stack) - 1, 0, -1):
            if self.stack[idx].tag == tag_low:
                del self.stack[idx:]
                break

    def handle_data(self, data: str) -> None:
        if data:
            self.stack[-1].children.append(data)


def _parse_css_style(style_attr: str) -> dict[str, str]:
    styles: dict[str, str] = {}
    if not style_attr:
        return styles
    for decl in style_attr.split(";"):
        if ":" not in decl:
            continue
        key, value = decl.split(":", 1)
        k = key.strip().lower()
        v = value.strip()
        if k and v:
            styles[k] = v
    return styles


def _decode_yuque_card_value(value: str) -> dict[str, Any]:
    if not value:
        return {}
    raw = str(value)
    try:
        if raw.startswith("data:"):
            body = raw[5:]
            comma = body.find(",")
            has_media_type = comma >= 0 and (
                comma == 0 or bool(re.match(r"^[a-z0-9!#$%&'*+.^_`|~-]+/[a-z0-9!#$%&'*+.^_`|~-]+", body[:comma], re.I))
            )
            if has_media_type:
                meta = body[:comma]
                payload = body[comma + 1 :]
                if meta.lower().endswith(";base64"):
                    raw = base64.b64decode(payload).decode("utf-8", errors="replace")
                else:
                    raw = urllib.parse.unquote(payload)
            else:
                raw = urllib.parse.unquote(body)
        elif raw.startswith("%"):
            raw = urllib.parse.unquote(raw)
        data = json.loads(raw) if raw else {}
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _http_upgrade(url: str) -> str:
    value = str(url or "").strip()
    return "https://" + value[7:] if value.startswith("http://") else value


def _resolve_resource_href(url: str, resource_map: dict[str, str] | None) -> str:
    raw = str(url or "").strip()
    upgraded = _http_upgrade(raw)
    if not resource_map:
        return upgraded
    if upgraded in resource_map:
        return resource_map[upgraded]
    if raw in resource_map:
        return resource_map[raw]
    return upgraded


def _html_node_plain_text(node: _HtmlNode | str) -> str:
    if isinstance(node, str):
        return node
    if node.tag == "br":
        return "\n"
    return "".join(_html_node_plain_text(child) for child in node.children)


def _apply_html_inline_style(
    node: _HtmlNode,
    font: FontSpec,
    bg_color: str | None,
) -> tuple[FontSpec, str | None, str | None]:
    """Return (new_font, new_bg_color, annotation_tag) for an HTML inline element."""
    tag = node.tag
    css = _parse_css_style(node.attrs.get("style", ""))
    classes = set(node.attrs.get("class", "").lower().split())

    name = font.name
    size = font.size
    color = font.color
    bold = font.bold
    italic = font.italic
    underline = font.underline
    strike = font.strike
    vert_align = font.vert_align
    new_bg = bg_color
    annotation: str | None = None

    if tag in {"strong", "b"}:
        bold = True
    elif tag in {"em", "i"}:
        italic = True
    elif tag in {"u", "ins"}:
        underline = "single"
    elif tag in {"del", "s", "strike"}:
        strike = True
    elif tag == "sup":
        vert_align = "superscript"
    elif tag == "sub":
        vert_align = "subscript"
    elif tag == "code":
        name = "Consolas"
        color = color or "FFC7254E"
        new_bg = new_bg or DEFAULT_CODE_BG
    elif tag == "mark":
        new_bg = new_bg or DEFAULT_HIGHLIGHT_BG
        annotation = "高亮标注"
    elif tag == "a":
        color = color or "FF1677FF"
        underline = underline or "single"

    if tag == "font":
        if node.attrs.get("color"):
            parsed_c = normalize_color_argb(node.attrs["color"])
            if parsed_c:
                color = parsed_c
        if node.attrs.get("face"):
            cleaned_f = _clean_font_family(node.attrs["face"])
            if cleaned_f:
                name = cleaned_f

    if "color" in css:
        parsed_c = normalize_color_argb(css["color"])
        if parsed_c:
            color = parsed_c
    if "font-family" in css:
        cleaned_f = _clean_font_family(css["font-family"])
        if cleaned_f:
            name = cleaned_f
    if "font-size" in css:
        parsed_sz = _parse_font_size(css["font-size"])
        if parsed_sz is not None:
            size = parsed_sz
    if "font-weight" in css:
        fw = css["font-weight"].lower()
        if fw in {"bold", "bolder"} or (fw.isdigit() and int(fw) >= 600):
            bold = True
        elif fw in {"normal", "lighter"} or (fw.isdigit() and int(fw) < 600):
            bold = False
    if "font-style" in css:
        fs_val = css["font-style"].lower()
        if fs_val in {"italic", "oblique"}:
            italic = True
        elif fs_val == "normal":
            italic = False
    if "text-decoration" in css or "text-decoration-line" in css:
        td = (css.get("text-decoration") or css.get("text-decoration-line") or "").lower()
        if "underline" in td:
            underline = "single"
        if "line-through" in td:
            strike = True
        if td == "none":
            underline = None
            strike = False

    bg_raw = css.get("background-color") or css.get("background") or node.attrs.get("bgcolor")
    if bg_raw:
        bg_parsed = normalize_color_argb(bg_raw)
        if not bg_parsed:
            for token in bg_raw.split():
                bg_parsed = normalize_color_argb(token)
                if bg_parsed:
                    break
        if bg_parsed:
            new_bg = bg_parsed

    if any("highlight" in cls or "mark" in cls for cls in classes) or node.attrs.get("data-highlight"):
        new_bg = new_bg or DEFAULT_HIGHLIGHT_BG
        annotation = annotation or "标记高亮"

    return (
        FontSpec(
            name=name,
            size=size,
            color=color,
            bold=bold,
            italic=italic,
            underline=underline,
            strike=strike,
            vert_align=vert_align,
        ),
        new_bg,
        annotation,
    )


@dataclass
class _InlineCollectResult:
    runs: list[RichTextRun] = field(default_factory=list)
    first_link: str | None = None
    comment_ids: list[str] = field(default_factory=list)
    inline_notes: list[str] = field(default_factory=list)


def _collect_html_inline(
    node: _HtmlNode | str,
    base_font: FontSpec,
    base_bg: str | None,
    result: _InlineCollectResult,
    resource_map: dict[str, str] | None = None,
) -> None:
    if isinstance(node, str):
        text = node.replace("\u00a0", " ")
        text = re.sub(r"[ \t\r\n]+", " ", text)
        if text:
            result.runs.append(RichTextRun(text=text, font=base_font, bg_color=base_bg))
        return

    tag = node.tag
    if tag in {"meta", "style", "script"}:
        return
    if tag == "br":
        result.runs.append(RichTextRun(text="\n", font=base_font, bg_color=base_bg))
        return
    if tag == "img":
        src = _resolve_resource_href(node.attrs.get("src") or node.attrs.get("data-src") or "", resource_map)
        alt = node.attrs.get("alt") or "图片"
        label = f"[图片: {alt}]"
        if src and not result.first_link:
            result.first_link = src
        img_font = (
            FontSpec(name=base_font.name, size=base_font.size, color="FF1677FF", underline="single")
            if src
            else FontSpec(name=base_font.name, size=base_font.size, color=base_font.color or "FF8C8C8C")
        )
        result.runs.append(
            RichTextRun(
                text=label,
                font=img_font,
                bg_color=base_bg,
            )
        )
        return
    if tag == "input" and node.attrs.get("type", "").lower() == "checkbox":
        checked = "checked" in node.attrs and node.attrs.get("checked", "").lower() not in {"false", "0"}
        result.runs.append(RichTextRun(text="☑ " if checked else "☐ ", font=base_font, bg_color=base_bg))
        return

    if tag in {"card", "lake-card"}:
        name = (node.attrs.get("name") or node.attrs.get("type") or "card").lower()
        data = _decode_yuque_card_value(node.attrs.get("value") or node.attrs.get("data-card-value") or "")
        if name == "label":
            label_text = str(data.get("label") or data.get("text") or data.get("name") or "标签").strip()
            color_key = str(data.get("color") or "default").strip().lower()
            bg_c, fg_c = YUQUE_LABEL_PALETTE.get(color_key, (normalize_color_argb(color_key) or "FFF0F0F0", "FF262626"))
            result.runs.append(
                RichTextRun(
                    text=f"【{label_text}】",
                    font=FontSpec(name=base_font.name, size=base_font.size, color=fg_c, bold=True),
                    bg_color=bg_c,
                )
            )
            result.inline_notes.append(f"状态标签：{label_text}（配色 #{bg_c[2:]}/#{fg_c[2:]}）")
            return
        if name == "checkbox":
            checked = _parse_bool(data.get("checked") or data.get("value"))
            result.runs.append(RichTextRun(text="☑ " if checked else "☐ ", font=base_font, bg_color=base_bg))
            return
        if name == "math" and data.get("code"):
            result.runs.append(
                RichTextRun(
                    text=f"${str(data['code']).strip()}$",
                    font=FontSpec(name="Consolas", size=base_font.size, color=base_font.color or "FF1F2329"),
                    bg_color=base_bg,
                )
            )
            return
        if name == "image":
            raw_url = data.get("url") or data.get("src") or ""
            url = _resolve_resource_href(raw_url, resource_map)
            img_title = str(data.get("title") or data.get("name") or "图片")
            if url and not result.first_link:
                result.first_link = url
            img_font = (
                FontSpec(name=base_font.name, size=base_font.size, color="FF1677FF", underline="single")
                if url
                else FontSpec(name=base_font.name, size=base_font.size, color=base_font.color or "FF8C8C8C")
            )
            result.runs.append(
                RichTextRun(
                    text=f"[图片: {img_title}]",
                    font=img_font,
                    bg_color=base_bg,
                )
            )
            return
        if name in {"codeblock", "diagram"} and data.get("code"):
            result.runs.append(
                RichTextRun(
                    text=str(data["code"]),
                    font=FontSpec(name="Consolas", size=max(9.0, base_font.size - 1.0), color="FF24292F"),
                    bg_color=DEFAULT_CODE_BG,
                )
            )
            return
        raw_url = data.get("url") or data.get("src") or data.get("href") or data.get("downloadUrl") or data.get("download_url") or ""
        if raw_url:
            url = _resolve_resource_href(raw_url, resource_map)
            res_title = str(data.get("filename") or data.get("file_name") or data.get("name") or data.get("title") or name)
            if url and not result.first_link:
                result.first_link = url
            res_font = (
                FontSpec(name=base_font.name, size=base_font.size, color="FF1677FF", underline="single")
                if url
                else FontSpec(name=base_font.name, size=base_font.size, color=base_font.color or "FF8C8C8C")
            )
            result.runs.append(
                RichTextRun(
                    text=f"[{res_title}]",
                    font=res_font,
                    bg_color=base_bg,
                )
            )
            return
        fallback_text = str(data.get("text") or data.get("title") or data.get("name") or f"[{name}]")
        result.runs.append(RichTextRun(text=fallback_text, font=base_font, bg_color=base_bg))
        return

    for attr_name in ("data-comment-id", "data-comment-ids", "data-annotation-id", "comment-id"):
        cid_raw = node.attrs.get(attr_name, "").strip()
        if cid_raw:
            for cid in re.split(r"[,\s]+", cid_raw):
                if cid and cid not in result.comment_ids:
                    result.comment_ids.append(cid)

    next_font, next_bg, annotation = _apply_html_inline_style(node, base_font, base_bg)
    if tag == "a":
        href = _resolve_resource_href(node.attrs.get("href", ""), resource_map)
        if href and not result.first_link:
            result.first_link = href

    before_len = len(result.runs)
    for child in node.children:
        _collect_html_inline(child, next_font, next_bg, result, resource_map)

    if annotation:
        snippet = "".join(r.text for r in result.runs[before_len:]).strip()
        if snippet:
            color_tag = f"(#{next_bg[2:]})" if next_bg else ""
            result.inline_notes.append(f"{annotation}{color_tag}：「{snippet}」")


def _trim_runs(runs: list[RichTextRun]) -> list[RichTextRun]:
    merged: list[RichTextRun] = []
    for run in runs:
        if not run.text:
            continue
        if merged and merged[-1].font == run.font and merged[-1].bg_color == run.bg_color:
            merged[-1] = RichTextRun(text=merged[-1].text + run.text, font=run.font, bg_color=run.bg_color)
        else:
            merged.append(run)
    while merged and not merged[0].text.strip():
        if "\n" in merged[0].text:
            break
        merged.pop(0)
    while merged and not merged[-1].text.strip():
        if "\n" in merged[-1].text:
            break
        merged.pop()
    if merged:
        merged[0] = RichTextRun(text=merged[0].text.lstrip(" "), font=merged[0].font, bg_color=merged[0].bg_color)
        merged[-1] = RichTextRun(text=merged[-1].text.rstrip(" "), font=merged[-1].font, bg_color=merged[-1].bg_color)
    return [r for r in merged if r.text]


def _extract_block_alignment(node: _HtmlNode, default_h: str | None = None, default_v: str | None = None) -> tuple[str | None, str | None, int]:
    css = _parse_css_style(node.attrs.get("style", ""))
    h_align = _parse_h_align(css.get("text-align") or node.attrs.get("align")) or default_h
    v_align = _parse_v_align(css.get("vertical-align") or node.attrs.get("valign")) or default_v
    indent = 0
    pad_left = css.get("padding-left") or css.get("margin-left") or css.get("text-indent")
    if pad_left:
        m = re.match(r"^([0-9]+(?:\.[0-9]+)?)\s*(px|em|rem|pt)?$", pad_left.lower())
        if m:
            val = float(m.group(1))
            unit = m.group(2) or "px"
            px = val * 16.0 if unit in {"em", "rem"} else (val * 1.33 if unit == "pt" else val)
            indent = max(0, min(15, int(round(px / 24.0))))
    data_indent = node.attrs.get("data-indent")
    if data_indent and data_indent.isdigit():
        indent = max(indent, int(data_indent))
    return h_align, v_align, indent


def _estimate_row_height(text: str, font_size: float = DEFAULT_FONT_SIZE, col_span_chars: float = 80.0) -> float:
    if not text:
        return max(20.0, font_size + 10.0)
    lines = 0
    for para in text.splitlines() or [""]:
        width = sum(2.0 if ord(ch) > 127 else 1.0 for ch in para)
        lines += max(1, int(math.ceil(width / max(12.0, col_span_chars))))
    return min(400.0, max(20.0, lines * (font_size * 1.45) + 8.0))


def _apply_runs_to_cell(
    ws: XlsxWorksheet,
    row: int,
    col: int,
    collected: _InlineCollectResult,
    base_style: CellStyle,
    comments_by_id: dict[str, dict[str, Any]],
    matched_comment_ids: set[str],
) -> str:
    runs = _trim_runs(collected.runs)
    plain = "".join(r.text for r in runs)
    fill_color = base_style.fill_color

    run_bgs = [(r.text.strip(), r.bg_color) for r in runs if r.bg_color and r.text.strip()]
    if run_bgs and not fill_color:
        fill_color = run_bgs[0][1]

    unique_fonts = {r.font for r in runs}
    cell_font = base_style.font
    rich_runs: list[RichTextRun] | None = None
    cell_value: Any = plain
    if len(unique_fonts) == 1 and runs:
        cell_font = runs[0].font
    elif len(runs) > 1:
        rich_runs = runs
        cell_value = None

    style = CellStyle(
        font=cell_font,
        fill_color=fill_color,
        border=base_style.border,
        alignment=AlignmentSpec(
            horizontal=base_style.alignment.horizontal,
            vertical=base_style.alignment.vertical or "center",
            wrap_text=True,
            indent=base_style.alignment.indent,
            text_rotation=base_style.alignment.text_rotation,
            shrink_to_fit=base_style.alignment.shrink_to_fit,
        ),
        num_fmt=base_style.num_fmt,
    )
    ws.set_cell(
        row,
        col,
        cell_value,
        rich_runs=rich_runs,
        style=style,
        hyperlink=collected.first_link,
    )

    for note in collected.inline_notes:
        ws.add_comment(row, col, note, author="语雀标记")
    if len({bg for _, bg in run_bgs}) > 1:
        summary = "；".join(f"「{txt}」(#{bg[2:]})" for txt, bg in run_bgs)
        ws.add_comment(row, col, f"多色背景标记：{summary}", author="语雀标记")

    for cid in collected.comment_ids:
        cmt = comments_by_id.get(cid)
        if cmt:
            matched_comment_ids.add(cid)
            parsed = _format_comment_entry(cmt)
            if parsed:
                ws.add_comment(row, col, parsed[0], parsed[1], parsed[2])
    return plain


def lake_html_to_xlsx_bytes(
    content: str,
    title: str,
    *,
    doc_id: str = "",
    source_url: str = "",
    include_source: bool = True,
    comments: list[dict[str, Any]] | None = None,
    resource_map: dict[str, str] | None = None,
    max_cells: int = MAX_WORKBOOK_CELL_BUDGET,
) -> bytes:
    """Convert a Yuque Lake HTML document into a rich-styled .xlsx workbook."""
    builder = _LakeHtmlTreeBuilder()
    builder.feed(content or "")
    builder.close()

    wb = XlsxWorkbook(title=title or "语雀文档", max_cells=max_cells)
    if include_source:
        if doc_id:
            wb.set_custom_property("yuque_doc_id", str(doc_id))
        if source_url:
            wb.set_custom_property("yuque_source_url", str(source_url))
        wb.set_custom_property("yuque_doc_format", "lake")

    ws = wb.add_sheet(title or "文档内容", fallback="文档内容")
    comments_list = [c for c in (comments or []) if isinstance(c, dict)]
    comments_by_id: dict[str, dict[str, Any]] = {}
    for cmt in comments_list:
        for id_key in ("id", "comment_id", "commentId", "anchor_id", "selection_id"):
            if cmt.get(id_key) not in (None, ""):
                comments_by_id[str(cmt[id_key])] = cmt
    matched_comment_ids: set[str] = set()

    max_table_cols = _find_max_table_cols(builder.root)
    doc_span_cols = max(1, min(12, max_table_cols))
    reserved_table_span = 0

    current_row = 0
    title_text = str(title or "未命名").strip() or "未命名"
    title_style = CellStyle(
        font=FontSpec(size=16.0, bold=True, color="FF1F2329"),
        fill_color="FFF0F5FF",
        border=BorderSpec(bottom=BorderSide("medium", "FF1677FF")),
        alignment=AlignmentSpec(horizontal="left", vertical="center", wrap_text=True),
    )
    ws.set_cell(current_row, 0, title_text, style=title_style)
    if doc_span_cols > 1:
        ws.add_merge(current_row, 0, current_row, doc_span_cols - 1)
    ws.row_heights[current_row] = 32.0
    current_row += 2

    thin_border = BorderSpec(
        left=BorderSide("thin", DEFAULT_BORDER_COLOR),
        right=BorderSide("thin", DEFAULT_BORDER_COLOR),
        top=BorderSide("thin", DEFAULT_BORDER_COLOR),
        bottom=BorderSide("thin", DEFAULT_BORDER_COLOR),
    )

    def write_full_width_node(
        node: _HtmlNode,
        base_font: FontSpec,
        base_bg: str | None = None,
        border: BorderSpec | None = None,
        extra_indent: int = 0,
        prefix_runs: list[RichTextRun] | None = None,
    ) -> None:
        nonlocal current_row
        h_align, v_align, indent = _extract_block_alignment(node)
        css = _parse_css_style(node.attrs.get("style", ""))
        block_font, block_bg, _ = _apply_html_inline_style(node, base_font, base_bg)
        block_border = _extract_border_spec(css, border or BorderSpec())

        collected = _InlineCollectResult()
        if prefix_runs:
            collected.runs.extend(prefix_runs)
        for child in node.children:
            _collect_html_inline(child, block_font, block_bg, collected, resource_map)
        if not _trim_runs(collected.runs):
            return

        style = CellStyle(
            font=block_font,
            fill_color=block_bg,
            border=block_border,
            alignment=AlignmentSpec(
                horizontal=h_align or "left",
                vertical=v_align or "center",
                wrap_text=True,
                indent=indent + extra_indent,
            ),
        )
        plain = _apply_runs_to_cell(ws, current_row, 0, collected, style, comments_by_id, matched_comment_ids)
        if doc_span_cols > 1:
            ws.add_merge(current_row, 0, current_row, doc_span_cols - 1)
        ws.row_heights[current_row] = _estimate_row_height(plain, block_font.size, col_span_chars=max(50.0, doc_span_cols * 18.0))
        current_row += 1

    def write_table(table_node: _HtmlNode) -> None:
        nonlocal current_row, reserved_table_span
        tr_nodes: list[_HtmlNode] = []

        def collect_trs(n: _HtmlNode) -> None:
            for ch in n.children:
                if not isinstance(ch, _HtmlNode):
                    continue
                if ch.tag == "tr":
                    tr_nodes.append(ch)
                elif ch.tag in {"thead", "tbody", "tfoot"}:
                    collect_trs(ch)

        collect_trs(table_node)
        if not tr_nodes:
            return

        occupied: set[tuple[int, int]] = set()
        start_row = current_row
        max_row_written = start_row

        for row_offset, tr in enumerate(tr_nodes):
            r = start_row + row_offset
            tr_css = _parse_css_style(tr.attrs.get("style", ""))
            tr_bg = normalize_color_argb(tr_css.get("background-color") or tr_css.get("background") or tr.attrs.get("bgcolor"))
            col_cursor = 0
            max_line_height = 22.0

            for cell_node in tr.children:
                if not isinstance(cell_node, _HtmlNode) or cell_node.tag not in {"td", "th"}:
                    continue
                while (r, col_cursor) in occupied:
                    col_cursor += 1
                try:
                    rowspan = max(1, int(cell_node.attrs.get("rowspan") or "1"))
                except ValueError:
                    rowspan = 1
                try:
                    colspan = max(1, int(cell_node.attrs.get("colspan") or "1"))
                except ValueError:
                    colspan = 1

                end_row = r + rowspan - 1
                end_col = col_cursor + colspan - 1
                if end_row >= EXCEL_MAX_ROWS or end_col >= EXCEL_MAX_COLS:
                    raise ExcelExportLimitError(
                        f"HTML 表格单元格范围超出 Excel 上限（最大 {EXCEL_MAX_ROWS} 行 × {EXCEL_MAX_COLS} 列）"
                    )
                span_cells = rowspan * colspan
                wb.budget.check(reserved_table_span + span_cells, "HTML 表格合并单元格占位")
                reserved_table_span += span_cells - 1
                if rowspan > 1:
                    for rr in range(r + 1, r + rowspan):
                        for cc in range(col_cursor, col_cursor + colspan):
                            occupied.add((rr, cc))
                if rowspan > 1 or colspan > 1:
                    ws.add_merge(r, col_cursor, end_row, end_col)

                is_th = cell_node.tag == "th"
                cell_css = _parse_css_style(cell_node.attrs.get("style", ""))
                base_font = FontSpec(bold=is_th)
                cell_font, cell_bg, _ = _apply_html_inline_style(cell_node, base_font, tr_bg)
                if is_th and not cell_bg:
                    cell_bg = DEFAULT_HEADER_BG
                h_align, v_align, indent = _extract_block_alignment(
                    cell_node,
                    default_h="center" if is_th else "left",
                    default_v="center",
                )
                cell_border = _extract_border_spec(cell_css, thin_border)

                collected = _InlineCollectResult()
                block_children = [ch for ch in cell_node.children if isinstance(ch, _HtmlNode) and ch.tag in {"p", "div", "li", "h1", "h2", "h3", "h4", "h5", "h6"}]
                if block_children:
                    first_block = True
                    for ch in cell_node.children:
                        if isinstance(ch, _HtmlNode) and ch.tag in {"p", "div", "li", "h1", "h2", "h3", "h4", "h5", "h6"}:
                            if not first_block and collected.runs:
                                collected.runs.append(RichTextRun(text="\n", font=cell_font, bg_color=cell_bg))
                            first_block = False
                            sub_font, sub_bg, _ = _apply_html_inline_style(ch, cell_font, cell_bg)
                            for grand in ch.children:
                                _collect_html_inline(grand, sub_font, sub_bg, collected, resource_map)
                        else:
                            _collect_html_inline(ch, cell_font, cell_bg, collected, resource_map)
                else:
                    for ch in cell_node.children:
                        _collect_html_inline(ch, cell_font, cell_bg, collected, resource_map)

                cell_style = CellStyle(
                    font=cell_font,
                    fill_color=cell_bg,
                    border=cell_border,
                    alignment=AlignmentSpec(horizontal=h_align, vertical=v_align, wrap_text=True, indent=indent),
                )
                plain = _apply_runs_to_cell(ws, r, col_cursor, collected, cell_style, comments_by_id, matched_comment_ids)
                est_h = _estimate_row_height(plain, cell_font.size, col_span_chars=max(16.0, colspan * 18.0))
                if rowspan == 1 and est_h > max_line_height:
                    max_line_height = est_h
                max_row_written = max(max_row_written, r + rowspan - 1)
                col_cursor += colspan

            ws.row_heights[r] = max(ws.row_heights.get(r, 0.0), max_line_height)

        current_row = max_row_written + 2

    def walk_block(node: _HtmlNode, list_depth: int = 0) -> None:
        nonlocal current_row
        tag = node.tag
        if tag in {"meta", "style", "script"}:
            return
        if re.fullmatch(r"h[1-6]", tag):
            level = int(tag[1])
            sizes = {1: 15.0, 2: 13.5, 3: 12.5, 4: 11.5, 5: 11.0, 6: 10.5}
            write_full_width_node(node, FontSpec(size=sizes[level], bold=True, color="FF1F2329"))
            return
        if tag == "p":
            write_full_width_node(node, FontSpec(), extra_indent=list_depth)
            return
        if tag == "hr":
            ws.set_cell(current_row, 0, "", style=CellStyle(border=BorderSpec(bottom=BorderSide("thin", DEFAULT_BORDER_COLOR))))
            if doc_span_cols > 1:
                ws.add_merge(current_row, 0, current_row, doc_span_cols - 1)
            ws.row_heights[current_row] = 10.0
            current_row += 1
            return
        if tag == "table":
            write_table(node)
            return
        if tag == "pre":
            code_text = _html_node_plain_text(node).rstrip("\n")
            if code_text:
                code_style = CellStyle(
                    font=FontSpec(name="Consolas", size=10.0, color="FF24292F"),
                    fill_color=DEFAULT_CODE_BG,
                    border=thin_border,
                    alignment=AlignmentSpec(horizontal="left", vertical="top", wrap_text=True),
                )
                ws.set_cell(current_row, 0, code_text, style=code_style)
                if doc_span_cols > 1:
                    ws.add_merge(current_row, 0, current_row, doc_span_cols - 1)
                ws.row_heights[current_row] = _estimate_row_height(code_text, 10.0, col_span_chars=max(60.0, doc_span_cols * 20.0))
                current_row += 1
            return
        if tag == "blockquote" or "lake-alert" in node.attrs.get("class", "").lower():
            classes = node.attrs.get("class", "").lower()
            alert_type = "note"
            for candidate in ("warning", "danger", "error", "success", "info", "tips"):
                if candidate in classes:
                    alert_type = candidate
                    break
            bg_c, bd_c = YUQUE_ALERT_PALETTE.get(alert_type, (DEFAULT_QUOTE_BG, DEFAULT_BORDER_COLOR))
            css = _parse_css_style(node.attrs.get("style", ""))
            bg_c = normalize_color_argb(css.get("background-color") or css.get("background")) or bg_c
            alert_border = BorderSpec(
                left=BorderSide("thick", bd_c),
                right=BorderSide("thin", bd_c),
                top=BorderSide("thin", bd_c),
                bottom=BorderSide("thin", bd_c),
            )
            write_full_width_node(node, FontSpec(color="FF262626"), base_bg=bg_c, border=alert_border)
            return
        if tag in {"ul", "ol"}:
            order_idx = 0
            for ch in node.children:
                if not isinstance(ch, _HtmlNode):
                    continue
                if ch.tag == "li":
                    order_idx += 1
                    is_task = "task" in ch.attrs.get("class", "").lower() or ch.attrs.get("data-checked") is not None
                    if is_task:
                        checked = _parse_bool(ch.attrs.get("data-checked"))
                        bullet = "☑ " if checked else "☐ "
                    elif tag == "ol":
                        bullet = f"{order_idx}. "
                    else:
                        bullet = "• "
                    nested_lists = [c for c in ch.children if isinstance(c, _HtmlNode) and c.tag in {"ul", "ol"}]
                    inline_only = _HtmlNode("li", ch.attrs, [c for c in ch.children if not (isinstance(c, _HtmlNode) and c.tag in {"ul", "ol"})])
                    write_full_width_node(
                        inline_only,
                        FontSpec(),
                        extra_indent=list_depth,
                        prefix_runs=[RichTextRun(text=bullet, font=FontSpec(bold=True, color="FF595959"))],
                    )
                    for nested in nested_lists:
                        walk_block(nested, list_depth + 1)
                elif ch.tag in {"ul", "ol"}:
                    walk_block(ch, list_depth + 1)
            return
        if tag in {"card", "lake-card"}:
            name = (node.attrs.get("name") or node.attrs.get("type") or "card").lower()
            data = _decode_yuque_card_value(node.attrs.get("value") or node.attrs.get("data-card-value") or "")
            if name in {"codeblock", "diagram"} and data.get("code"):
                code_text = str(data["code"])
                lang = str(data.get("mode") or data.get("type") or "").strip()
                header = f"[{lang}]\n{code_text}" if lang else code_text
                code_style = CellStyle(
                    font=FontSpec(name="Consolas", size=10.0, color="FF24292F"),
                    fill_color=DEFAULT_CODE_BG,
                    border=thin_border,
                    alignment=AlignmentSpec(horizontal="left", vertical="top", wrap_text=True),
                )
                ws.set_cell(current_row, 0, header, style=code_style)
                if doc_span_cols > 1:
                    ws.add_merge(current_row, 0, current_row, doc_span_cols - 1)
                ws.row_heights[current_row] = _estimate_row_height(header, 10.0, col_span_chars=max(60.0, doc_span_cols * 20.0))
                current_row += 1
                return
            if name in {"alert", "callout", "quote"}:
                alert_type = str(data.get("type") or "info").lower()
                bg_c, bd_c = YUQUE_ALERT_PALETTE.get(alert_type, (DEFAULT_QUOTE_BG, DEFAULT_BORDER_COLOR))
                body_text = str(data.get("text") or data.get("content") or data.get("title") or "").strip()
                if body_text:
                    ws.set_cell(
                        current_row,
                        0,
                        body_text,
                        style=CellStyle(
                            font=FontSpec(color="FF262626"),
                            fill_color=bg_c,
                            border=BorderSpec(
                                left=BorderSide("thick", bd_c),
                                right=BorderSide("thin", bd_c),
                                top=BorderSide("thin", bd_c),
                                bottom=BorderSide("thin", bd_c),
                            ),
                            alignment=AlignmentSpec(horizontal="left", vertical="center", wrap_text=True),
                        ),
                    )
                    if doc_span_cols > 1:
                        ws.add_merge(current_row, 0, current_row, doc_span_cols - 1)
                    ws.row_heights[current_row] = _estimate_row_height(body_text, DEFAULT_FONT_SIZE)
                    current_row += 1
                return
            write_full_width_node(_HtmlNode("p", {}, [node]), FontSpec())
            return

        has_block_children = any(
            isinstance(ch, _HtmlNode)
            and ch.tag in {"p", "div", "section", "article", "table", "ul", "ol", "pre", "blockquote", "hr", "h1", "h2", "h3", "h4", "h5", "h6", "card", "lake-card"}
            for ch in node.children
        )
        if has_block_children:
            for ch in node.children:
                if isinstance(ch, _HtmlNode):
                    walk_block(ch, list_depth)
                elif ch.strip():
                    write_full_width_node(_HtmlNode("p", {}, [ch]), FontSpec(), extra_indent=list_depth)
        else:
            write_full_width_node(node, FontSpec(), extra_indent=list_depth)

    for child in builder.root.children:
        if isinstance(child, _HtmlNode):
            walk_block(child)
        elif child.strip():
            write_full_width_node(_HtmlNode("p", {}, [child]), FontSpec())

    if include_source and (source_url or doc_id):
        current_row += 1
        meta_font = FontSpec(size=9.5, color="FF8C8C8C")
        if source_url:
            ws.set_cell(
                current_row,
                0,
                f"来源: {source_url}",
                style=CellStyle(font=FontSpec(size=9.5, color="FF1677FF", underline="single")),
                hyperlink=source_url,
            )
            if doc_span_cols > 1:
                ws.add_merge(current_row, 0, current_row, doc_span_cols - 1)
            current_row += 1
        if doc_id:
            ws.set_cell(current_row, 0, f"语雀文档ID: {doc_id}", style=CellStyle(font=meta_font))
            if doc_span_cols > 1:
                ws.add_merge(current_row, 0, current_row, doc_span_cols - 1)
            current_row += 1

    if doc_span_cols == 1:
        ws.col_widths.setdefault(0, 72.0)
    else:
        for col in range(doc_span_cols):
            ws.col_widths.setdefault(col, 20.0)

    if comments_list:
        _append_comments_summary_sheet(wb, comments_list)

    return wb.to_bytes()


def _find_max_table_cols(node: _HtmlNode) -> int:
    max_cols = 0
    if node.tag == "tr":
        total = 0
        for ch in node.children:
            if isinstance(ch, _HtmlNode) and ch.tag in {"td", "th"}:
                try:
                    total += max(1, int(ch.attrs.get("colspan") or "1"))
                except ValueError:
                    total += 1
        return total
    for ch in node.children:
        if isinstance(ch, _HtmlNode):
            sub = _find_max_table_cols(ch)
            if sub > max_cols:
                max_cols = sub
    return max_cols
