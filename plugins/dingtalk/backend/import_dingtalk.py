#!/usr/bin/env python3
"""Import local documents into a DingTalk folder without losing Markdown images.

The browser is deliberately the only place that sees DingTalk cookies, access
tokens, and short-lived OSS URLs.  Python streams local file bytes to a small
page helper through CDP; the helper uploads them, replaces opaque image
placeholders in Markdown, and starts the DingTalk import request.
"""

from __future__ import annotations

import argparse
import base64
import csv
import hashlib
import html
import io
import json
import math
import mimetypes
import os
import re
import sys
import time
import urllib.parse
import zipfile
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Any, Iterable
from xml.sax.saxutils import escape as xml_escape


# The export implementation already owns the isolated DingTalk browser profile
# and the safe connection/login behavior.  This script is also executable as a
# standalone file, so make its sibling module importable when the host does not
# add the backend directory to sys.path.
_BACKEND_DIR = Path(__file__).resolve().parent
if str(_BACKEND_DIR) not in sys.path:
    sys.path.insert(0, str(_BACKEND_DIR))

from export_dingtalk import (  # noqa: E402
    DEFAULT_PORT,
    ENTRY_URL,
    SUPPORTED_HOSTS,
    alternate_dingtalk_url,
    auth_path_from_args,
    connect_dingtalk_browser,
    default_auth_path,
    default_profile_path,
    ensure_dingtalk_login_page,
    format_cdp_error,
    is_dingtalk_auth_error,
    open_dingtalk_target,
    parse_dingtalk_url,
    safe_path_segment,
    save_auth_summary,
)
from wandao_core.browser import (  # noqa: E402
    CDPClient,
    ExportError,
    ExportStopped,
    check_stopped,
    default_data_dir,
    emit,
    throttle_request,
)
from wandao_core.checkpoint import add_checkpoint_args, open_checkpoint_from_args  # noqa: E402
from wandao_core.report import finalize_report  # noqa: E402


PLUGIN_ID = "dingtalk-import"
IMPORT_HELPER_VERSION = 3
MAX_DOCUMENT_BYTES = 50 * 1024 * 1024
MAX_IMAGE_BYTES = 25 * 1024 * 1024
CDP_CHUNK_BYTES = 384 * 1024
DEFAULT_REQUEST_DELAY = 0.3
DEFAULT_REQUEST_JITTER = 0.2
EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_COLS = 16_384
MAX_DELIMITED_CELLS = 250_000

# Values are DingTalk's documentType enum observed in the web importer.  Do
# not guess unsupported types: for example, PDF is a cloud-file capability and
# not an online-document import capability.  DingTalk natively converts xls and
# xlsx to online spreadsheets (documentType=1); csv/tsv are converted locally
# into standard OOXML .xlsx before upload so they use the same verified path.
ONLINE_DOCUMENT_TYPES: dict[str, int] = {
    "doc": 0,
    "docx": 0,
    "txt": 0,
    "md": 0,
    "mark": 0,
    "markdown": 0,
    "xls": 1,
    "xlsx": 1,
    "csv": 1,
    "tsv": 1,
    "xmind": 6,
}

DOCUMENT_TYPE_NAMES: dict[int, str] = {
    0: "文档",
    1: "表格",
    6: "思维导图",
}

KNOWN_CONTENT_TYPES: dict[str, str] = {
    "md": "text/markdown",
    "mark": "text/markdown",
    "markdown": "text/markdown",
    "txt": "text/plain",
    "doc": "application/msword",
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "xls": "application/vnd.ms-excel",
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "csv": "text/csv",
    "tsv": "text/tab-separated-values",
}

MARKDOWN_SUFFIXES = {"md", "mark", "markdown"}
SPREADSHEET_SUFFIXES = {"xls", "xlsx", "csv", "tsv"}
DELIMITED_TABLE_DELIMITERS: dict[str, str] = {
    "csv": ",",
    "tsv": "\t",
}
IMAGE_SUFFIXES = {
    ".apng", ".avif", ".bmp", ".gif", ".ico", ".jpeg", ".jpg", ".png", ".svg", ".tif", ".tiff", ".webp",
}
IGNORED_DIRECTORY_NAMES = {".git", ".wandao", "__pycache__", ".ds_store"}
_XML_INVALID_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
_INVALID_SHEET_NAME_RE = re.compile(r"[\[\]:*?/\\]")
_SAFE_EXCEL_NUMBER_RE = re.compile(r"^-?(?:0|[1-9]\d*)(?:\.\d+)?$")


@dataclass(frozen=True)
class LocalDocument:
    path: Path
    relative_path: Path
    title: str
    suffix: str
    document_type: int
    folders: tuple[str, ...]


@dataclass(frozen=True)
class LocalResource:
    resource_id: str
    path: Path
    relative_path: Path
    content_type: str
    size: int


@dataclass
class PreparedDocument:
    document: LocalDocument
    data: bytes
    upload_name: str = ""
    upload_suffix: str = ""
    upload_content_type: str = ""
    converted_from: str = ""
    resources: list[LocalResource] = field(default_factory=list)
    image_reference_count: int = 0
    image_warnings: list[dict[str, str]] = field(default_factory=list)

    def __post_init__(self) -> None:
        if not self.upload_suffix:
            self.upload_suffix = self.document.suffix
        if not self.upload_name:
            self.upload_name = self.document.path.name
        if not self.upload_content_type:
            self.upload_content_type = _file_content_type(self.document.path, self.upload_suffix)


@dataclass
class ImportPlan:
    source_root: Path
    root_folder_name: str
    documents: list[LocalDocument]
    prepared_documents: dict[str, PreparedDocument]
    folders: list[tuple[str, ...]]
    referenced_resources: dict[str, LocalResource]
    skipped_files: list[dict[str, str]]
    folder_conflicts: list[dict[str, str]] = field(default_factory=list)


def _json(value: Any) -> str:
    return json.dumps(value, ensure_ascii=False, separators=(",", ":"))


def _safe_error(value: Any) -> str:
    """Return an API error string while dropping accidental signed URL text."""
    text = str(value or "未知错误").strip()
    text = re.sub(r"https?://[^\s'\"]+", "[临时链接已隐藏]", text)
    return text[:500]


def _is_within(path: Path, root: Path) -> bool:
    try:
        path.resolve().relative_to(root.resolve())
    except ValueError:
        return False
    return True


def _source_path(args: argparse.Namespace) -> tuple[Path, bool]:
    """Resolve the source and whether it is a directory import."""
    source_file = str(getattr(args, "source_file", "") or "").strip()
    source_dir = str(getattr(args, "source_dir", "") or "").strip()
    if source_file:
        path = Path(source_file).expanduser().resolve()
        if not path.is_file():
            raise ExportError(f"待导入文件不存在：{path}")
        if source_dir:
            root = Path(source_dir).expanduser().resolve()
            if not root.is_dir():
                raise ExportError(f"本地待导入目录不存在：{root}")
            if not _is_within(path, root):
                raise ExportError("单篇测试文件必须位于本地待导入目录中。")
            return path, False
        return path, False
    if not source_dir:
        raise ExportError("请填写本地待导入目录，或选择单篇测试文件。")
    path = Path(source_dir).expanduser().resolve()
    if not path.is_dir():
        raise ExportError(f"本地待导入目录不存在：{path}")
    return path, True


def _source_root(args: argparse.Namespace, source: Path, is_directory: bool) -> Path:
    if is_directory:
        return source
    source_dir = str(getattr(args, "source_dir", "") or "").strip()
    if source_dir:
        root = Path(source_dir).expanduser().resolve()
        if root.is_dir() and _is_within(source, root):
            return root
    return source.parent


def _relative_key(path: Path) -> str:
    return path.as_posix()


def _document_type_for(path: Path) -> int | None:
    return ONLINE_DOCUMENT_TYPES.get(path.suffix.lower().lstrip("."))


def _document_type_name(document_type: int) -> str:
    return DOCUMENT_TYPE_NAMES.get(document_type, "文档")


def _file_content_type(path: Path, suffix: str) -> str:
    normalized = str(suffix or "").lower().lstrip(".")
    if normalized in KNOWN_CONTENT_TYPES:
        return KNOWN_CONTENT_TYPES[normalized]
    guessed, _encoding = mimetypes.guess_type(str(path))
    return guessed or "application/octet-stream"


def _walk_files(source: Path, is_directory: bool) -> Iterable[Path]:
    if not is_directory:
        yield source
        return
    for candidate in sorted(source.rglob("*"), key=lambda item: item.as_posix().casefold()):
        if not candidate.is_file():
            continue
        relative_parts = candidate.relative_to(source).parts
        if any(part.casefold() in IGNORED_DIRECTORY_NAMES for part in relative_parts[:-1]):
            continue
        yield candidate


_EXPORT_NUMBER_PREFIX_RE = re.compile(r"^(?!(?:19|20)\d{2}-)\d{2,3}-\s*")
_MARKDOWN_H1_RE = re.compile(r"^\s*#\s+(.+?)\s*#*\s*$")


def strip_export_number_prefix(value: str) -> str:
    text = str(value or "").strip()
    stripped = _EXPORT_NUMBER_PREFIX_RE.sub("", text).strip()
    return stripped or text


def _title_from_markdown(path: Path) -> str:
    try:
        markdown = _read_markdown(path)
    except Exception:  # noqa: BLE001 - fallback to filename when unreadable.
        return ""
    lines = markdown.splitlines()
    index = 0
    if lines and lines[0].strip() == "---":
        index = 1
        while index < len(lines) and lines[index].strip() != "---":
            index += 1
        index = index + 1 if index < len(lines) else 0
    in_fence = False
    for line in lines[index:]:
        stripped = line.strip()
        if stripped.startswith("```") or stripped.startswith("~~~"):
            in_fence = not in_fence
            continue
        if in_fence:
            continue
        match = _MARKDOWN_H1_RE.match(line)
        if match:
            candidate = safe_path_segment(match.group(1), "")
            if candidate:
                return candidate
    return ""


def _make_document(path: Path, source_root: Path, *, keep_number_prefix: bool = False) -> LocalDocument | None:
    document_type = _document_type_for(path)
    if document_type is None:
        return None
    relative_path = path.relative_to(source_root)
    suffix = path.suffix.lower().lstrip(".")
    if keep_number_prefix:
        title = safe_path_segment(path.stem, "未命名文档")
        folders = tuple(safe_path_segment(part, "未命名目录") for part in relative_path.parts[:-1])
    else:
        markdown_title = _title_from_markdown(path) if suffix in MARKDOWN_SUFFIXES else ""
        title = markdown_title or safe_path_segment(strip_export_number_prefix(path.stem), "未命名文档")
        folders = tuple(
            safe_path_segment(strip_export_number_prefix(part), "未命名目录")
            for part in relative_path.parts[:-1]
        )
    return LocalDocument(
        path=path,
        relative_path=relative_path,
        title=title,
        suffix=suffix,
        document_type=document_type,
        folders=folders,
    )


def _resolve_folder_paths(
    documents: Iterable[LocalDocument],
    *,
    keep_number_prefix: bool,
) -> tuple[dict[tuple[str, ...], tuple[str, ...]], list[dict[str, str]]]:
    """Map every source folder tuple to a unique target folder tuple without silent merges."""
    children_by_parent: dict[tuple[str, ...], set[str]] = {}
    for document in documents:
        source_parts = document.relative_path.parts[:-1]
        for depth in range(len(source_parts)):
            parent = source_parts[:depth]
            children_by_parent.setdefault(parent, set()).add(source_parts[depth])

    source_to_target: dict[tuple[str, ...], tuple[str, ...]] = {(): ()}
    conflicts: list[dict[str, str]] = []

    for parent in sorted(children_by_parent, key=lambda item: (len(item), tuple(part.casefold() for part in item))):
        raw_children = sorted(children_by_parent[parent], key=lambda item: (item.casefold(), item))
        preserved_names = {raw: safe_path_segment(raw, "未命名目录") for raw in raw_children}
        stripped_names = {
            raw: (preserved_names[raw] if keep_number_prefix else safe_path_segment(strip_export_number_prefix(raw), "未命名目录"))
            for raw in raw_children
        }
        keep_original: set[str] = set(raw_children) if keep_number_prefix else set()

        while True:
            buckets: dict[str, list[str]] = {}
            for raw in raw_children:
                candidate = preserved_names[raw] if raw in keep_original else stripped_names[raw]
                buckets.setdefault(candidate.casefold(), []).append(raw)
            changed = False
            for group in buckets.values():
                if len(group) > 1:
                    for raw in group:
                        if raw not in keep_original:
                            keep_original.add(raw)
                            changed = True
            if not changed:
                break

        parent_target = source_to_target[parent]
        used_casefold: set[str] = set()
        for raw in raw_children:
            base_name = preserved_names[raw] if raw in keep_original else stripped_names[raw]
            final_name = base_name
            disambiguated = False
            if final_name.casefold() in used_casefold:
                disambiguated = True
                suffix_index = 2
                while True:
                    tag = f" ({suffix_index})"
                    candidate = f"{base_name[: max(1, 90 - len(tag))]}{tag}"
                    if candidate.casefold() not in used_casefold:
                        final_name = candidate
                        break
                    suffix_index += 1
            used_casefold.add(final_name.casefold())
            source_path = (*parent, raw)
            target_path = (*parent_target, final_name)
            source_to_target[source_path] = target_path
            if disambiguated or (not keep_number_prefix and raw in keep_original and final_name != stripped_names[raw]):
                conflicts.append({
                    "sourcePath": "/".join(source_path),
                    "targetPath": "/".join(target_path),
                    "reason": "同级目录重名，已保留原目录名或自动消歧以避免合并",
                })

    return source_to_target, conflicts


def _read_text_file(path: Path, label: str = "文本") -> str:
    raw = path.read_bytes()
    for encoding in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise ExportError(f"{label}不是 UTF-8 或 GB18030 文本：{path}")


def _read_markdown(path: Path) -> str:
    return _read_text_file(path, label="Markdown")


def _sanitize_xml_text(value: Any) -> str:
    if value is None:
        return ""
    return _XML_INVALID_RE.sub("", str(value))


def _xml_attr(value: Any) -> str:
    return xml_escape(_sanitize_xml_text(value), {'"': "&quot;", "'": "&apos;"})


def _sanitize_sheet_name(name: str, fallback: str = "Sheet1") -> str:
    cleaned = _INVALID_SHEET_NAME_RE.sub("_", _sanitize_xml_text(name)).strip().strip("'")
    cleaned = cleaned[:31].strip().strip("'")
    return cleaned or fallback


def _col_index_to_letter(col_index: int) -> str:
    n = col_index + 1
    if n <= 0:
        return "A"
    letters: list[str] = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters.append(chr(ord("A") + rem))
    return "".join(reversed(letters))


def _is_safe_excel_number(text: str) -> bool:
    stripped = text.strip()
    if stripped != text or not _SAFE_EXCEL_NUMBER_RE.match(stripped):
        return False
    digits = stripped.lstrip("-").replace(".", "")
    if len(digits) > 15:
        return False
    try:
        return math.isfinite(float(stripped))
    except ValueError:
        return False


def _display_width(text: str) -> int:
    width = 0
    for line in text.splitlines() or [""]:
        line_width = sum(2 if ord(ch) > 127 else 1 for ch in line)
        if line_width > width:
            width = line_width
    return width


def delimited_table_to_xlsx_bytes(
    text: str,
    *,
    delimiter: str = ",",
    sheet_name: str = "Sheet1",
    max_cells: int = MAX_DELIMITED_CELLS,
) -> bytes:
    """Convert CSV/TSV text into a standard OOXML .xlsx workbook using stdlib only."""
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter)
    rows: list[list[str]] = []
    max_cols = 0
    total_cells = 0
    for row in reader:
        if len(rows) >= EXCEL_MAX_ROWS:
            raise ExportError(f"表格行数超过 Excel 上限（{EXCEL_MAX_ROWS} 行）")
        if len(row) > EXCEL_MAX_COLS:
            raise ExportError(f"表格列数超过 Excel 上限（{EXCEL_MAX_COLS} 列）")
        cleaned_row = [_sanitize_xml_text(cell) for cell in row]
        total_cells += len(cleaned_row)
        if total_cells > max_cells:
            raise ExportError(f"表格单元格数量超过单文件安全上限（{max_cells} 格）")
        rows.append(cleaned_row)
        if len(cleaned_row) > max_cols:
            max_cols = len(cleaned_row)

    shared_strings: list[str] = []
    shared_index: dict[str, int] = {}

    def intern_string(value: str) -> int:
        existing = shared_index.get(value)
        if existing is not None:
            return existing
        index = len(shared_strings)
        shared_strings.append(value)
        shared_index[value] = index
        return index

    col_widths: dict[int, float] = {}
    row_xml_parts: list[str] = []
    for row_idx, row in enumerate(rows):
        excel_row = row_idx + 1
        style_id = 1 if row_idx == 0 else 0
        cell_parts: list[str] = []
        for col_idx, raw_value in enumerate(row):
            if raw_value == "":
                continue
            width = min(48.0, max(8.0, float(_display_width(raw_value)) + 2.5))
            if width > col_widths.get(col_idx, 0.0):
                col_widths[col_idx] = width
            ref = f"{_col_index_to_letter(col_idx)}{excel_row}"
            if row_idx > 0 and _is_safe_excel_number(raw_value):
                cell_parts.append(f'<c r="{ref}" s="{style_id}"><v>{raw_value}</v></c>')
            else:
                sst_idx = intern_string(raw_value)
                cell_parts.append(f'<c r="{ref}" t="s" s="{style_id}"><v>{sst_idx}</v></c>')
        if cell_parts:
            row_xml_parts.append(f'<row r="{excel_row}">{"".join(cell_parts)}</row>')

    cols_xml = ""
    if col_widths:
        col_defs = [
            f'<col min="{idx + 1}" max="{idx + 1}" width="{width:.2f}" customWidth="1"/>'
            for idx, width in sorted(col_widths.items())
        ]
        cols_xml = f"<cols>{''.join(col_defs)}</cols>"

    dimension = (
        f"A1:{_col_index_to_letter(max(0, max_cols - 1))}{max(1, len(rows))}"
        if rows and max_cols > 0
        else "A1"
    )
    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<dimension ref="{dimension}"/>'
        '<sheetViews><sheetView workbookViewId="0"/></sheetViews>'
        '<sheetFormatPr defaultRowHeight="20"/>'
        f"{cols_xml}"
        f'<sheetData>{"".join(row_xml_parts)}</sheetData>'
        "</worksheet>"
    )

    sst_items: list[str] = []
    for item in shared_strings:
        preserve = ' xml:space="preserve"' if (item.startswith(" ") or item.endswith(" ") or "\n" in item or "\t" in item) else ""
        sst_items.append(f"<si><t{preserve}>{xml_escape(item)}</t></si>")
    shared_strings_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        f'count="{len(shared_strings)}" uniqueCount="{len(shared_strings)}">'
        f'{"".join(sst_items)}'
        "</sst>"
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2">'
        '<font><sz val="11"/><name val="Microsoft YaHei"/></font>'
        '<font><b/><sz val="11"/><name val="Microsoft YaHei"/></font>'
        "</fonts>"
        '<fills count="3">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF2F4F7"/><bgColor indexed="64"/></patternFill></fill>'
        "</fills>"
        '<borders count="2">'
        "<border><left/><right/><top/><bottom/><diagonal/></border>"
        '<border>'
        '<left style="thin"><color rgb="FFD9D9D9"/></left>'
        '<right style="thin"><color rgb="FFD9D9D9"/></right>'
        '<top style="thin"><color rgb="FFD9D9D9"/></top>'
        '<bottom style="thin"><color rgb="FFD9D9D9"/></bottom>'
        "<diagonal/>"
        "</border>"
        "</borders>"
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">'
        '<alignment vertical="center" wrapText="1"/>'
        "</xf>"
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
        '<alignment vertical="center" wrapText="1"/>'
        "</xf>"
        "</cellXfs>"
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        "</styleSheet>"
    )

    safe_sheet = _xml_attr(_sanitize_sheet_name(sheet_name))
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets><sheet name="{safe_sheet}" sheetId="1" r:id="rId1"/></sheets>'
        "</workbook>"
    )
    workbook_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
        "</Relationships>"
    )
    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        "</Types>"
    )

    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, mode="w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", content_types_xml.encode("utf-8"))
        archive.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
        archive.writestr("xl/workbook.xml", workbook_xml.encode("utf-8"))
        archive.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml.encode("utf-8"))
        archive.writestr("xl/styles.xml", styles_xml.encode("utf-8"))
        archive.writestr("xl/sharedStrings.xml", shared_strings_xml.encode("utf-8"))
        archive.writestr("xl/worksheets/sheet1.xml", sheet_xml.encode("utf-8"))
    return buffer.getvalue()


def _validate_spreadsheet_bytes(data: bytes, suffix: str, relative_path: Path) -> None:
    if not data:
        raise ExportError(f"表格文件为空，无法导入：{relative_path}")
    if suffix != "xlsx":
        return
    try:
        with zipfile.ZipFile(io.BytesIO(data), mode="r") as archive:
            names = {name.lower() for name in archive.namelist()}
    except zipfile.BadZipFile as exc:
        raise ExportError(f"无效的 Excel (.xlsx) 文件，无法作为钉钉表格导入：{relative_path}") from exc
    if "[content_types].xml" not in names or "xl/workbook.xml" not in names:
        raise ExportError(f"Excel (.xlsx) 文件缺少工作簿结构，无法作为钉钉表格导入：{relative_path}")


def _normalize_reference_id(value: str) -> str:
    return re.sub(r"\s+", " ", html.unescape(value or "").strip()).casefold()


_MD_INLINE_IMAGE = re.compile(
    r"(?P<prefix>!\[[^\]\r\n]*\]\(\s*)(?P<target><[^>\r\n]+>|[^)\s]+)(?P<suffix>(?:\s+(?:\"[^\"]*\"|'[^']*'|\([^)]*\)))?\s*\))"
)
_HTML_IMAGE_SRC = re.compile(
    r"(?P<prefix><img\b[^>]*?\bsrc\s*=\s*)(?P<quote>[\"'])(?P<target>.*?)(?P=quote)", re.IGNORECASE
)
_MD_IMAGE_REFERENCE = re.compile(r"!\[[^\]\r\n]*\]\[(?P<label>[^\]\r\n]*)\]")
_MD_REFERENCE_DEFINITION = re.compile(
    r"^(?P<prefix>\s*\[(?P<label>[^\]\r\n]+)\]:\s*)(?P<target><[^>\r\n]+>|\S+)(?P<suffix>.*)$",
    re.MULTILINE,
)


def _resolve_local_image(target: str, document_path: Path, source_root: Path) -> tuple[Path | None, str | None]:
    value = html.unescape(target or "").strip()
    if value.startswith("<") and value.endswith(">"):
        value = value[1:-1].strip()
    parsed = urllib.parse.urlsplit(value)
    if parsed.scheme or parsed.netloc or value.startswith("//") or value.startswith("#"):
        return None, None
    if not parsed.path:
        return None, None
    local_path = urllib.parse.unquote(parsed.path).replace("/", os.sep).replace("\\", os.sep)
    candidate = (document_path.parent / local_path).resolve()
    if not _is_within(candidate, source_root):
        return None, "图片引用位于本次导入目录外，已保留原链接"
    if not candidate.is_file():
        return None, "本地图片不存在，已保留原链接"
    if candidate.suffix.lower() not in IMAGE_SUFFIXES:
        return None, "本地引用不是受支持的图片格式，已保留原链接"
    return candidate, None


def _resource_for_path(path: Path, source_root: Path, cache: dict[str, LocalResource]) -> LocalResource:
    # ``Path.resolve()`` is important here on macOS: temporary directories
    # may be presented as /var/... while resolved image paths are under the
    # equivalent /private/var/... location.  Normalize both operands before
    # calculating the relative path so local Markdown images remain importable.
    resolved_path = path.resolve()
    resolved_root = source_root.resolve()
    raw = resolved_path.read_bytes()
    digest = hashlib.sha256(raw).hexdigest()
    resource_id = f"image-{digest[:40]}"
    if resource_id not in cache:
        cache[resource_id] = LocalResource(
            resource_id=resource_id,
            path=resolved_path,
            relative_path=resolved_path.relative_to(resolved_root),
            content_type=_file_content_type(resolved_path, resolved_path.suffix.lower().lstrip(".")),
            size=len(raw),
        )
    return cache[resource_id]


def rewrite_markdown_images(
    markdown: str,
    *,
    document_path: Path,
    source_root: Path,
    resource_cache: dict[str, LocalResource],
) -> tuple[str, list[LocalResource], int, list[dict[str, str]]]:
    """Replace safely-resolved local image URLs with browser-only placeholders."""
    resources: dict[str, LocalResource] = {}
    warnings: list[dict[str, str]] = []
    reference_count = 0

    def replacement(target: str) -> str:
        nonlocal reference_count
        local_path, warning = _resolve_local_image(target, document_path, source_root)
        if warning:
            warnings.append({"source": target, "error": warning})
            return target
        if not local_path:
            return target
        if local_path.stat().st_size > MAX_IMAGE_BYTES:
            warnings.append({"source": target, "error": f"图片超过 {MAX_IMAGE_BYTES // 1024 // 1024} MB 限制，已保留原链接"})
            return target
        resource = _resource_for_path(local_path, source_root, resource_cache)
        resources[resource.resource_id] = resource
        reference_count += 1
        return f"wandao-resource://{resource.resource_id}"

    def inline_replacer(match: re.Match[str]) -> str:
        target = match.group("target")
        updated = replacement(target)
        return f"{match.group('prefix')}{updated}{match.group('suffix')}"

    def html_replacer(match: re.Match[str]) -> str:
        target = match.group("target")
        updated = replacement(target)
        return f"{match.group('prefix')}{match.group('quote')}{updated}{match.group('quote')}"

    markdown = _MD_INLINE_IMAGE.sub(inline_replacer, markdown)
    markdown = _HTML_IMAGE_SRC.sub(html_replacer, markdown)

    image_reference_labels = {
        _normalize_reference_id(match.group("label"))
        for match in _MD_IMAGE_REFERENCE.finditer(markdown)
        if _normalize_reference_id(match.group("label"))
    }

    def definition_replacer(match: re.Match[str]) -> str:
        label = _normalize_reference_id(match.group("label"))
        if label not in image_reference_labels:
            return match.group(0)
        updated = replacement(match.group("target"))
        return f"{match.group('prefix')}{updated}{match.group('suffix')}"

    markdown = _MD_REFERENCE_DEFINITION.sub(definition_replacer, markdown)
    return markdown, list(resources.values()), reference_count, warnings


def prepare_document(
    document: LocalDocument,
    source_root: Path,
    resource_cache: dict[str, LocalResource],
) -> PreparedDocument:
    if document.path.stat().st_size > MAX_DOCUMENT_BYTES:
        raise ExportError(f"文件超过 {MAX_DOCUMENT_BYTES // 1024 // 1024} MB 限制：{document.relative_path}")
    if document.suffix in DELIMITED_TABLE_DELIMITERS:
        delimiter = DELIMITED_TABLE_DELIMITERS[document.suffix]
        raw_text = _read_text_file(document.path, label=document.suffix.upper() + " 表格")
        xlsx_bytes = delimited_table_to_xlsx_bytes(
            raw_text,
            delimiter=delimiter,
            sheet_name=document.title,
        )
        if len(xlsx_bytes) > MAX_DOCUMENT_BYTES:
            raise ExportError(f"表格转换后超过 {MAX_DOCUMENT_BYTES // 1024 // 1024} MB 限制：{document.relative_path}")
        return PreparedDocument(
            document=document,
            data=xlsx_bytes,
            upload_name=f"{document.path.stem}.xlsx",
            upload_suffix="xlsx",
            upload_content_type=KNOWN_CONTENT_TYPES["xlsx"],
            converted_from=document.suffix,
        )
    if document.suffix not in MARKDOWN_SUFFIXES:
        data = document.path.read_bytes()
        if document.suffix in SPREADSHEET_SUFFIXES:
            _validate_spreadsheet_bytes(data, document.suffix, document.relative_path)
        return PreparedDocument(
            document=document,
            data=data,
            upload_name=document.path.name,
            upload_suffix=document.suffix,
            upload_content_type=_file_content_type(document.path, document.suffix),
        )
    markdown = _read_markdown(document.path)
    rewritten, resources, reference_count, warnings = rewrite_markdown_images(
        markdown,
        document_path=document.path,
        source_root=source_root,
        resource_cache=resource_cache,
    )
    return PreparedDocument(
        document=document,
        data=rewritten.encode("utf-8"),
        upload_name=document.path.name,
        upload_suffix=document.suffix,
        upload_content_type=_file_content_type(document.path, document.suffix),
        resources=resources,
        image_reference_count=reference_count,
        image_warnings=warnings,
    )


def build_import_plan(args: argparse.Namespace) -> ImportPlan:
    source, is_directory = _source_path(args)
    source_root = _source_root(args, source, is_directory)
    keep_number_prefix = bool(getattr(args, "keep_number_prefix", False))
    resource_cache: dict[str, LocalResource] = {}
    documents: list[LocalDocument] = []
    skipped: list[dict[str, str]] = []
    all_files: list[Path] = []
    for path in _walk_files(source, is_directory):
        all_files.append(path)
        document = _make_document(path, source_root, keep_number_prefix=keep_number_prefix)
        if document:
            documents.append(document)
        elif path.suffix.lower() not in IMAGE_SUFFIXES:
            skipped.append({"path": _relative_key(path.relative_to(source_root)), "reason": "钉钉在线文档导入暂不支持该文件类型"})

    documents.sort(key=lambda item: item.relative_path.as_posix().casefold())
    if not documents:
        raise ExportError("没有找到可导入的文档。支持 Markdown、TXT、Word、Excel（.xls/.xlsx）、CSV/TSV 表格和 XMind。")

    folder_scope_docs: list[LocalDocument] = list(documents)
    if not is_directory and str(getattr(args, "source_dir", "") or "").strip() and source_root.is_dir():
        folder_scope_docs = [
            doc
            for candidate in _walk_files(source_root, True)
            if (doc := _make_document(candidate, source_root, keep_number_prefix=keep_number_prefix)) is not None
        ]
    folder_map_by_source, all_folder_conflicts = _resolve_folder_paths(
        folder_scope_docs,
        keep_number_prefix=keep_number_prefix,
    )
    documents = [
        replace(doc, folders=folder_map_by_source.get(doc.relative_path.parts[:-1], doc.folders))
        for doc in documents
    ]

    if getattr(args, "import_one", False) and not getattr(args, "source_file", ""):
        documents = documents[:1]
    max_import = max(0, int(getattr(args, "max_import", 0) or 0))
    if max_import:
        documents = documents[:max_import]

    used_source_folders: set[tuple[str, ...]] = set()
    for doc in documents:
        source_parts = doc.relative_path.parts[:-1]
        for depth in range(1, len(source_parts) + 1):
            used_source_folders.add(source_parts[:depth])
    used_source_keys = {"/".join(parts) for parts in used_source_folders}
    folder_conflicts = [item for item in all_folder_conflicts if item["sourcePath"] in used_source_keys]

    prepared: dict[str, PreparedDocument] = {}
    referenced_resource_paths: set[Path] = set()
    for document in documents:
        item = prepare_document(document, source_root, resource_cache)
        prepared[_relative_key(document.relative_path)] = item
        referenced_resource_paths.update(resource.path for resource in item.resources)

    for path in all_files:
        if path.suffix.lower() in IMAGE_SUFFIXES and path not in referenced_resource_paths:
            skipped.append({"path": _relative_key(path.relative_to(source_root)), "reason": "独立图片不会创建为钉钉在线文档；如需保留，请在 Markdown 中引用它"})

    folders: set[tuple[str, ...]] = set()
    if not getattr(args, "flatten_folders", False):
        for document in documents:
            for length in range(1, len(document.folders) + 1):
                folders.add(document.folders[:length])
    raw_root_name = source_root.name if keep_number_prefix else strip_export_number_prefix(source_root.name)
    root_folder_name = safe_path_segment(raw_root_name, "导入内容") if is_directory and not getattr(args, "no_create_root_folder", False) else ""
    return ImportPlan(
        source_root=source_root,
        root_folder_name=root_folder_name,
        documents=documents,
        prepared_documents=prepared,
        folders=sorted(folders, key=lambda item: (len(item), tuple(part.casefold() for part in item))),
        referenced_resources=resource_cache,
        skipped_files=sorted(skipped, key=lambda item: item["path"].casefold()),
        folder_conflicts=folder_conflicts,
    )


def parse_target_url(value: str) -> str:
    parsed = parse_dingtalk_url(value)
    if (parsed.hostname or "").lower() not in SUPPORTED_HOSTS:
        raise ExportError("请输入 docs.dingtalk.com 或 alidocs.dingtalk.com 的钉钉目录链接。")
    patterns = (
        r"/i/(?:desktop/)?folders/([A-Za-z0-9_-]{4,200})",
        r"/i/nodes/([A-Za-z0-9_-]{4,200})",
    )
    for pattern in patterns:
        match = re.search(pattern, parsed.path)
        if match:
            return urllib.parse.unquote(match.group(1))
    raise ExportError("链接中未找到钉钉目标目录标识。请复制“我的文档/团队文件”的目录链接。")


# Kept entirely in the authenticated DingTalk page.  Its return values are
# intentionally reduced to IDs and status fields so Python never receives
# cookies, A-Token, temporary OSS URLs, dentry keys, or document keys.
DINGTALK_IMPORT_HELPER_JS = rf"""
(() => {{
  if (window.__wandaoDingTalkImport && window.__wandaoDingTalkImport.version === {IMPORT_HELPER_VERSION}) return true;
  const base = location.origin;
  const SUPPORTED_HOSTS = new Set(['docs.dingtalk.com', 'alidocs.dingtalk.com']);
  const TOKEN_CACHE_TTL_MS = 120000;
  let cachedToken = '';
  let tokenExpiresAt = 0;
  let cachedCorpId = '';
  const pending = new Map();
  const resources = new Map();
  const withTimeout = async (promise, timeoutMs, label) => {{
    let timer = null;
    try {{
      return await Promise.race([
        promise,
        new Promise((_, reject) => {{ timer = setTimeout(() => reject(new Error(label + '超时')), timeoutMs); }})
      ]);
    }} finally {{ if (timer) clearTimeout(timer); }}
  }};
  const text = (value) => String(value == null ? '' : value);
  const apiError = (value, fallback) => {{
    const raw = text(value || fallback || '未知错误');
    return raw.replace(/https?:\/\/[^\s'\"]+/g, '[临时链接已隐藏]').slice(0, 500);
  }};
  const fetchJson = async (url, options = {{}}, timeoutMs = 45000) => {{
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), timeoutMs);
    try {{
      const response = await fetch(url, Object.assign({{}}, options, {{signal: controller.signal}}));
      let payload = {{}};
      try {{ payload = await response.json(); }} catch (_) {{ /* The status below is still useful. */ }}
      return {{response, payload}};
    }} catch (error) {{
      if (error && error.name === 'AbortError') throw new Error('钉钉请求超时（' + Math.ceil(timeoutMs / 1000) + ' 秒）');
      throw error;
    }} finally {{ clearTimeout(timer); }}
  }};
  const isAuthFailure = (status, payload) => {{
    if (status === 401) return true;
    const raw = apiError(payload && (payload.errorCode || payload.code || payload.errorMessage || payload.message), '');
    return /unauth|not.?login|invalid.?token|token.?expired|access.?token|未登录|失效|过期/i.test(raw);
  }};
  const fetchAccessToken = async (forceRefresh = false) => {{
    const host = text(location.hostname).toLowerCase();
    if (!SUPPORTED_HOSTS.has(host)) {{
      throw new Error('当前页面位于 ' + location.origin + '（非钉钉文档域），请切换到已登录的钉钉文档页面后重试。');
    }}
    if (!forceRefresh && cachedToken && Date.now() < tokenExpiresAt) {{
      return {{token: cachedToken, fromCache: true}};
    }}
    const {{response, payload}} = await fetchJson('/portal/api/v1/token/getAccessToken', {{method:'POST', credentials:'include'}}, 30000);
    const data = payload && payload.data || {{}};
    const token = data.accessToken;
    if (!token) {{
      cachedToken = '';
      tokenExpiresAt = 0;
      const code = apiError(payload && (payload.errorCode || payload.code), '').slice(0, 100);
      const msg = apiError(payload && (payload.errorMessage || payload.message), '').slice(0, 160);
      const detail = [code, msg].filter(Boolean).join(': ');
      const suffix = detail ? ', ' + detail : '';
      if (response.status === 429 || /rate.?limit|too.?many|frequen|限流|频繁/i.test(detail)) {{
        throw new Error('钉钉请求频率过高（HTTP ' + response.status + suffix + '），触发临时限流，请稍后重试。');
      }}
      if (response.status >= 500) {{
        throw new Error('钉钉服务暂时不可用（HTTP ' + response.status + suffix + '），请稍后重试。');
      }}
      throw new Error('钉钉登录已失效，请重新登录并保存会话。（域名=' + host + ', HTTP ' + response.status + suffix + '）');
    }}
    const rawExpiresIn = Number(data.expiresIn || data.expireIn || 0);
    const ttlMs = Number.isFinite(rawExpiresIn) && rawExpiresIn >= 30
      ? Math.min(TOKEN_CACHE_TTL_MS, Math.max(30000, Math.floor(rawExpiresIn * 500)))
      : TOKEN_CACHE_TTL_MS;
    cachedToken = text(token);
    tokenExpiresAt = Date.now() + ttlMs;
    return {{token: cachedToken, fromCache: false}};
  }};
  const authHeaders = async (forceRefresh = false) => {{
    const {{token, fromCache}} = await fetchAccessToken(forceRefresh);
    const headers = {{'A-Token': token}};
    const match = document.cookie.match(/(?:^|;\s*)portal_corp_id=([^;]+)/);
    if (match && match[1]) {{
      cachedCorpId = decodeURIComponent(match[1]);
      headers['corp-id'] = cachedCorpId;
    }} else if (cachedCorpId) {{
      headers['corp-id'] = cachedCorpId;
    }} else {{
      const {{payload:userPayload}} = await fetchJson('/api/users/getUserInfo', {{method:'POST', credentials:'include', headers}}, 30000);
      const orgs = userPayload && userPayload.data && (userPayload.data.orgs || userPayload.data.orgDTOList) || [];
      const main = Array.isArray(orgs) && (orgs.find((item) => item && item.isMainOrg) || orgs[0]) || {{}};
      const corpId = main.corpId || main.id || '';
      if (corpId) {{
        cachedCorpId = text(corpId);
        headers['corp-id'] = cachedCorpId;
      }}
    }}
    return {{headers, fromCache}};
  }};
  const requestJson = async (path, options = {{}}, timeoutMs = 45000, allowRetry = true) => {{
    const {{headers: auth, fromCache}} = await authHeaders(!allowRetry);
    const headers = Object.assign({{}}, auth, options.headers || {{}});
    const {{response, payload}} = await fetchJson(base + path, Object.assign({{credentials:'include'}}, options, {{headers}}), timeoutMs);
    if (!response.ok || !payload || !payload.isSuccess) {{
      if (allowRetry && fromCache && isAuthFailure(response.status, payload)) {{
        cachedToken = '';
        tokenExpiresAt = 0;
        return requestJson(path, options, timeoutMs, false);
      }}
      throw new Error(apiError(payload && (payload.message || payload.errorMessage || payload.errorCode), 'HTTP ' + response.status));
    }}
    return payload.data || {{}};
  }};
  const portal = async (route, args) => {{
    if (!window.lwpClient || typeof window.lwpClient.sendMsg !== 'function') {{
      throw new Error('钉钉上传组件尚未就绪，请打开任意钉钉文档后重试。');
    }}
    const response = await withTimeout(window.lwpClient.sendMsg(route, {{}}, args), 30000, '钉钉临时资源请求');
    const body = response && response.body && typeof response.body === 'object' ? response.body : {{}};
    if (!body.success) throw new Error(apiError(body.errorMessage || body.message, '钉钉临时资源请求失败'));
    return body.result || {{}};
  }};
  const decodeChunks = (chunks) => {{
    const pieces = [];
    let total = 0;
    for (const chunk of chunks) {{
      const binary = atob(chunk);
      const piece = new Uint8Array(binary.length);
      for (let index = 0; index < binary.length; index += 1) piece[index] = binary.charCodeAt(index);
      pieces.push(piece);
      total += piece.length;
    }}
    const combined = new Uint8Array(total);
    let offset = 0;
    for (const piece of pieces) {{ combined.set(piece, offset); offset += piece.length; }}
    return combined;
  }};
  const toText = (bytes) => new TextDecoder('utf-8', {{fatal:false}}).decode(bytes);
  const replacePlaceholders = (bytes) => {{
    const missing = [];
    const updated = toText(bytes).replace(/wandao-resource:\/\/([A-Za-z0-9._-]+)/g, (_, resourceId) => {{
      const resource = resources.get(resourceId);
      if (!resource || !resource.accessUrl) {{ missing.push(resourceId); return _; }}
      return resource.accessUrl;
    }});
    if (missing.length) throw new Error('Markdown 图片资源尚未上传：' + missing.slice(0, 3).join(', '));
    return new TextEncoder().encode(updated);
  }};
  const begin = (resourceId, metadata) => {{
    resourceId = text(resourceId);
    if (!/^[A-Za-z0-9._-]{{6,160}}$/.test(resourceId)) throw new Error('资源标识无效');
    if (!metadata || !Number.isFinite(Number(metadata.size)) || Number(metadata.size) < 0) throw new Error('文件大小无效');
    pending.set(resourceId, {{
      name: text(metadata.name || '未命名'),
      suffix: text(metadata.suffix || '').replace(/^\./, '').toLowerCase(),
      contentType: text(metadata.contentType || 'application/octet-stream'),
      size: Number(metadata.size),
      chunks: []
    }});
    return {{resourceId}};
  }};
  const append = (resourceId, chunk) => {{
    const item = pending.get(text(resourceId));
    if (!item) throw new Error('上传资源不存在或已完成');
    const value = text(chunk);
    if (!/^[A-Za-z0-9+/]*={{0,2}}$/.test(value)) throw new Error('上传分块不是 Base64 数据');
    item.chunks.push(value);
    return {{resourceId:text(resourceId), chunks:item.chunks.length}};
  }};
  const upload = async (resourceId, replaceResources) => {{
    resourceId = text(resourceId);
    const item = pending.get(resourceId);
    if (!item) throw new Error('上传资源不存在或已完成');
    let bytes = decodeChunks(item.chunks);
    if (bytes.length !== item.size) throw new Error('上传文件大小不匹配');
    if (replaceResources) bytes = replacePlaceholders(bytes);
    const uploadInfo = await portal('/r/Adaptor/DingTalkDocPortalI/getTmpResUploadInfo', [
      item.suffix, item.contentType, false, item.name, 2, '', bytes.length
    ]);
    const resKey = text(uploadInfo.resKey);
    const uploadUrl = text(uploadInfo.url);
    if (!resKey || !uploadUrl) throw new Error('钉钉没有返回临时上传地址');
    const response = await withTimeout(fetch(uploadUrl, {{
      method:'PUT', headers:{{'Content-Type':item.contentType}}, body:bytes
    }}), 120000, '文件上传');
    if (!response.ok) throw new Error('钉钉临时文件上传失败：HTTP ' + response.status);
    const accessInfo = await portal('/r/Adaptor/DingTalkDocPortalI/getTmpResAccessInfo', [resKey]);
    const accessUrl = text(accessInfo.url || accessInfo.downloadUrl || accessInfo.accessUrl);
    if (!accessUrl) throw new Error('钉钉没有返回临时文件访问地址');
    resources.set(resourceId, {{resKey, accessUrl, size:bytes.length}});
    pending.delete(resourceId);
    return {{resourceId, size:bytes.length}};
  }};
  const getUuid = (value) => text(
    value && (value.dentryUuid || value.uuid || value.dentryId || value.id) || ''
  );
  const safeDentry = (value) => {{
    const entry = value && typeof value === 'object' ? value : {{}};
    return {{
      dentryUuid:getUuid(entry),
      name:text(entry.name || entry.title || ''),
      parentDentryUuid:text(entry.parentDentryUuid || entry.parentId || ''),
      isFolder:text(entry.dentryType || entry.contentType).toLowerCase() === 'folder'
    }};
  }};
  const helpers = {{
    version: {IMPORT_HELPER_VERSION},
    profile: async () => {{
      const result = await requestJson('/api/users/getUserInfo', {{method:'POST'}});
      const user = result.user || {{}};
      return {{loggedIn:true, displayName:text(user.nick || user.name || user.userName || '')}};
    }},
    targetInfo: async (dentryUuid) => {{
      const result = await requestJson('/box/api/v2/dentry/info?dentryUuid=' + encodeURIComponent(text(dentryUuid)), {{method:'GET'}});
      return safeDentry(result.dentry || result);
    }},
    createFolder: async (parentDentryUuid, name) => {{
      const result = await requestJson('/box/api/v2/dentry/createfolder', {{
        method:'POST', headers:{{'Content-Type':'application/json;charset=UTF-8'}},
        body:JSON.stringify({{parentDentryUuid:text(parentDentryUuid), name:text(name), conflictHandleStrategy:'return_existing_dentry'}})
      }});
      const entry = safeDentry(result.dentry || result);
      if (!entry.dentryUuid) throw new Error('钉钉创建目录后未返回目录标识');
      return entry;
    }},
    beginUpload: async (resourceId, metadata) => begin(resourceId, metadata),
    appendUpload: async (resourceId, chunk) => append(resourceId, chunk),
    finishUpload: async (resourceId, replaceResources) => upload(resourceId, Boolean(replaceResources)),
    importDocument: async (payload) => {{
      const item = resources.get(text(payload && payload.resourceId));
      if (!item || !item.accessUrl) throw new Error('待导入文档尚未上传');
      const body = {{
        name:text(payload.name),
        downloadUrl:item.accessUrl,
        fileSize:Number(payload.fileSize || item.size),
        batchUploadType:0,
        batchId:text(payload.batchId),
        batchParentDentryUuid:text(payload.parentDentryUuid),
        suffix:text(payload.suffix).replace(/^\./, '').toLowerCase(),
        parentDentryUuid:text(payload.parentDentryUuid),
        documentType:Number(payload.documentType)
      }};
      const result = await requestJson('/box/api/v2/import/document', {{
        method:'POST', headers:{{'Content-Type':'application/json;charset=UTF-8'}}, body:JSON.stringify(body)
      }}, 150000);
      const entry = safeDentry(result.dentry || result);
      const status = Number(result.status);
      if (Number.isFinite(status) && status !== 0) {{
        const detail = apiError(result.errorMessage || result.message || result.failReason, '');
        throw new Error('钉钉文档导入返回失败状态：' + status + (detail ? '（' + detail + '）' : ''));
      }}
      if (!entry.dentryUuid) throw new Error('钉钉文档导入后未返回文档标识');
      return {{dentryUuid:entry.dentryUuid, name:entry.name, parentDentryUuid:entry.parentDentryUuid, status:0}};
    }},
    clear: async () => {{ pending.clear(); resources.clear(); return {{cleared:true}}; }}
  }};
  window.__wandaoDingTalkImport = helpers;
  return true;
}})()
"""


def install_import_helper(cdp: CDPClient) -> None:
    cdp.evaluate(DINGTALK_IMPORT_HELPER_JS, timeout=45)


def call_import_helper(cdp: CDPClient, method: str, *args: Any, timeout: int = 90) -> dict[str, Any]:
    try:
        install_import_helper(cdp)
        expression = f"window.__wandaoDingTalkImport[{_json(method)}](...{_json(list(args))})"
        result = cdp.evaluate(expression, timeout=timeout)
    except ExportError as exc:
        formatted = format_cdp_error(exc, method)
        if formatted != str(exc):
            raise ExportError(formatted) from exc
        raise
    if not isinstance(result, dict):
        raise ExportError("钉钉页面没有返回有效数据，请重新登录后重试。")
    return result


def save_import_auth_summary(args: argparse.Namespace, cdp: CDPClient) -> dict[str, Any]:
    profile = call_import_helper(cdp, "profile", timeout=45)
    auth_file = auth_path_from_args(args)
    # Reuse export's private summary writer through save_auth_summary so the
    # two providers intentionally share one browser profile/session record.
    summary = save_auth_summary(args, cdp, profile=profile)
    return {"authFile": str(auth_file), "displayName": str(profile.get("displayName") or summary.get("displayName") or "")}


def run_login(args: argparse.Namespace) -> dict[str, Any]:
    cdp, process = connect_dingtalk_browser(args, ENTRY_URL)
    try:
        cdp.navigate(ENTRY_URL)
        emit(args, "请在浏览器中完成钉钉登录；登录成功后回到万能导确认保存会话。")
        wait_seconds = max(0, int(getattr(args, "login_wait_seconds", 0) or 0))
        if wait_seconds:
            deadline = time.time() + wait_seconds
            last_error = ""
            while time.time() < deadline:
                try:
                    cdp = ensure_dingtalk_login_page(args, cdp)
                    return finalize_report(
                        {"platform": "dingtalk", "loggedIn": True, **save_import_auth_summary(args, cdp)},
                        provider=PLUGIN_ID,
                        mode="login",
                    )
                except Exception as exc:  # noqa: BLE001 - user may still be logging in.
                    last_error = str(exc)
                    time.sleep(1)
            raise ExportError(last_error or "未检测到钉钉登录状态。")
        input()
        check_stopped(args)
        cdp = ensure_dingtalk_login_page(args, cdp)
        return finalize_report(
            {"platform": "dingtalk", "loggedIn": True, **save_import_auth_summary(args, cdp)},
            provider=PLUGIN_ID,
            mode="login",
        )
    finally:
        cdp.close()
        if process and args.close_started_chrome:
            process.terminate()


def resolve_target_folder(cdp: CDPClient, target_url: str) -> dict[str, str]:
    requested_uuid = parse_target_url(target_url)
    try:
        target = call_import_helper(cdp, "targetInfo", requested_uuid, timeout=60)
    except ExportError as exc:
        alt_url = alternate_dingtalk_url(target_url) if is_dingtalk_auth_error(exc) and hasattr(cdp, "navigate") else None
        if not alt_url:
            raise
        open_dingtalk_target(cdp, alt_url)
        target = call_import_helper(cdp, "targetInfo", requested_uuid, timeout=60)
    target_uuid = str(target.get("dentryUuid") or "")
    if not target_uuid:
        raise ExportError("钉钉目标目录没有返回有效标识。")
    if bool(target.get("isFolder")):
        return {"dentryUuid": target_uuid, "name": str(target.get("name") or ""), "resolvedFrom": "folder"}
    parent_uuid = str(target.get("parentDentryUuid") or "")
    if not parent_uuid:
        raise ExportError("目标链接是文档，但钉钉没有返回其父目录。请复制目录链接后重试。")
    parent = call_import_helper(cdp, "targetInfo", parent_uuid, timeout=60)
    if not bool(parent.get("isFolder")):
        raise ExportError("目标链接未解析为可写入的钉钉目录。")
    return {"dentryUuid": str(parent.get("dentryUuid") or parent_uuid), "name": str(parent.get("name") or ""), "resolvedFrom": "document-parent"}


def probe_target(args: argparse.Namespace) -> dict[str, Any]:
    cdp, process = connect_dingtalk_browser(args, args.target_url or ENTRY_URL)
    try:
        target = resolve_target_folder(cdp, args.target_url)
        return finalize_report(
            {"platform": "dingtalk", "readOnly": True, "target": target, "loggedIn": True},
            provider=PLUGIN_ID,
            mode="probe",
        )
    finally:
        cdp.close()
        if process and args.close_started_chrome:
            process.terminate()


def plan_json(plan: ImportPlan, *, target: dict[str, str] | None = None) -> dict[str, Any]:
    documents_payload: list[dict[str, Any]] = []
    spreadsheet_count = 0
    for document in plan.documents:
        if document.document_type == 1:
            spreadsheet_count += 1
        prepared = plan.prepared_documents[_relative_key(document.relative_path)]
        entry: dict[str, Any] = {
            "path": _relative_key(document.relative_path),
            "title": document.title,
            "suffix": document.suffix,
            "uploadSuffix": prepared.upload_suffix,
            "documentType": document.document_type,
            "documentTypeName": _document_type_name(document.document_type),
            "folders": list(document.folders),
            "localImageCount": len(prepared.resources),
            "imageWarnings": prepared.image_warnings,
        }
        if prepared.converted_from:
            entry["convertedFrom"] = prepared.converted_from
        documents_payload.append(entry)
    return {
        "platform": "dingtalk",
        "readOnly": True,
        "sourceRoot": str(plan.source_root),
        "rootFolderName": plan.root_folder_name,
        "target": target or {},
        "totalDocs": len(plan.documents),
        "spreadsheetCount": spreadsheet_count,
        "folderCount": len(plan.folders) + (1 if plan.root_folder_name else 0),
        "imageReferenceCount": sum(item.image_reference_count for item in plan.prepared_documents.values()),
        "localImageCount": len(plan.referenced_resources),
        "documents": documents_payload,
        "folderConflicts": plan.folder_conflicts,
        "skippedFiles": plan.skipped_files,
    }


def generate_plan(args: argparse.Namespace) -> dict[str, Any]:
    plan = build_import_plan(args)
    target: dict[str, str] | None = None
    cdp = process = None
    try:
        if getattr(args, "target_url", ""):
            cdp, process = connect_dingtalk_browser(args, args.target_url)
            target = resolve_target_folder(cdp, args.target_url)
        result = plan_json(plan, target=target)
        return finalize_report(result, provider=PLUGIN_ID, mode="plan")
    finally:
        if cdp:
            cdp.close()
        if process and args.close_started_chrome:
            process.terminate()


def _folder_key(parts: tuple[str, ...]) -> str:
    return "/".join(parts) if parts else "."


def _doc_item_key(document: LocalDocument) -> str:
    digest = hashlib.sha256(_relative_key(document.relative_path).encode("utf-8")).hexdigest()[:24]
    return f"dingtalk:import:{digest}"


def _upload_id(prefix: str, value: str) -> str:
    digest = hashlib.sha256(value.encode("utf-8")).hexdigest()[:36]
    return f"{prefix}-{digest}"


def _stream_to_browser(
    cdp: CDPClient,
    *,
    resource_id: str,
    data: bytes,
    name: str,
    suffix: str,
    content_type: str,
    replace_resources: bool = False,
) -> dict[str, Any]:
    if len(data) > MAX_DOCUMENT_BYTES:
        raise ExportError(f"文件超过 {MAX_DOCUMENT_BYTES // 1024 // 1024} MB 限制：{name}")
    call_import_helper(
        cdp,
        "beginUpload",
        resource_id,
        {"name": name, "suffix": suffix, "contentType": content_type, "size": len(data)},
        timeout=60,
    )
    for offset in range(0, len(data), CDP_CHUNK_BYTES):
        encoded = base64.b64encode(data[offset:offset + CDP_CHUNK_BYTES]).decode("ascii")
        call_import_helper(cdp, "appendUpload", resource_id, encoded, timeout=60)
    return call_import_helper(cdp, "finishUpload", resource_id, bool(replace_resources), timeout=150)


def _folder_map_from_checkpoint(checkpoint: Any) -> dict[str, str]:
    if not checkpoint:
        return {}
    raw = checkpoint.load_cursor("folder-map", {})
    if not isinstance(raw, dict):
        return {}
    return {
        str(key): str(value)
        for key, value in raw.items()
        if isinstance(key, str) and isinstance(value, str) and value
    }


def _save_folder_map(checkpoint: Any, folder_map: dict[str, str]) -> None:
    if checkpoint:
        checkpoint.save_cursor("folder-map", folder_map)


def _ensure_folder(
    cdp: CDPClient,
    *,
    folder_map: dict[str, str],
    checkpoint: Any,
    parts: tuple[str, ...],
    parent_uuid: str,
    args: argparse.Namespace | None = None,
) -> str:
    key = _folder_key(parts)
    existing = folder_map.get(key)
    if existing:
        return existing
    if not parts:
        return parent_uuid
    parent_key = _folder_key(parts[:-1])
    actual_parent = folder_map.get(parent_key, parent_uuid)
    throttle_request(args)
    created = call_import_helper(cdp, "createFolder", actual_parent, parts[-1], timeout=90)
    folder_uuid = str(created.get("dentryUuid") or "")
    if not folder_uuid:
        raise ExportError(f"钉钉创建目录失败：{'/'.join(parts)}")
    folder_map[key] = folder_uuid
    _save_folder_map(checkpoint, folder_map)
    return folder_uuid


def _required_folder_parts(plan: ImportPlan, document: LocalDocument) -> tuple[str, ...]:
    if plan.root_folder_name:
        return (plan.root_folder_name, *document.folders)
    return document.folders


def import_documents(args: argparse.Namespace) -> dict[str, Any]:
    if not getattr(args, "yes", False):
        raise ExportError("导入会在钉钉创建目录和文档；请确认后重试。")
    plan = build_import_plan(args)
    started = time.time()
    checkpoint = open_checkpoint_from_args(args, PLUGIN_ID, "import")
    cdp, process = connect_dingtalk_browser(args, args.target_url)
    failures: list[dict[str, str]] = []
    imported = skipped = image_uploads = folders_created = 0
    image_warnings: list[dict[str, str]] = []
    resource_uploaded: set[str] = set()
    try:
        target = resolve_target_folder(cdp, args.target_url)
        target_uuid = target["dentryUuid"]
        if checkpoint:
            checkpoint.start_task({
                "source": str(plan.source_root),
                "target": target_uuid,
                "totalDocs": len(plan.documents),
                "rootFolderName": plan.root_folder_name,
                "flattenFolders": bool(args.flatten_folders),
            })
            for document in plan.documents:
                checkpoint.upsert_item(
                    _doc_item_key(document),
                    title=document.title,
                    source_id=_relative_key(document.relative_path),
                    parent_key=_folder_key(_required_folder_parts(plan, document)),
                    metadata={"relativePath": _relative_key(document.relative_path), "suffix": document.suffix},
                )
        folder_map = _folder_map_from_checkpoint(checkpoint)
        # A fresh session must not inherit page-memory resource URLs from a
        # previous run.  The underlying OSS resources are intentionally short
        # lived, so local images are re-uploaded on resume when needed.
        call_import_helper(cdp, "clear", timeout=30)
        if plan.root_folder_name:
            before = len(folder_map)
            _ensure_folder(
                cdp,
                folder_map=folder_map,
                checkpoint=checkpoint,
                parts=(plan.root_folder_name,),
                parent_uuid=target_uuid,
                args=args,
            )
            folders_created += int(len(folder_map) > before)
        if not args.flatten_folders:
            for folder in plan.folders:
                parts = (plan.root_folder_name, *folder) if plan.root_folder_name else folder
                before = len(folder_map)
                _ensure_folder(cdp, folder_map=folder_map, checkpoint=checkpoint, parts=parts, parent_uuid=target_uuid, args=args)
                folders_created += int(len(folder_map) > before)

        selected_documents = list(plan.documents)
        if checkpoint and args.retry_failed:
            selected_documents = [doc for doc in selected_documents if checkpoint.item_status(_doc_item_key(doc)) == "failed"]
        elif checkpoint and args.resume:
            selected_documents = [doc for doc in selected_documents if checkpoint.item_status(_doc_item_key(doc)) != "completed"]

        skipped = len(plan.documents) - len(selected_documents)

        total = len(selected_documents)
        emit(args, f"开始导入钉钉文档：共 {total} 篇。", event="task.started", totals={"documents": total})
        for index, document in enumerate(selected_documents, start=1):
            check_stopped(args)
            item_key = _doc_item_key(document)
            prepared = plan.prepared_documents[_relative_key(document.relative_path)]
            try:
                if checkpoint:
                    checkpoint.start_item(item_key, "preparing")
                if prepared.image_warnings:
                    for warning in prepared.image_warnings:
                        image_warnings.append({"path": _relative_key(document.relative_path), **warning})
                    if args.require_images:
                        raise ExportError(f"本地图片处理失败：{prepared.image_warnings[0]['error']}")
                target_parts = _required_folder_parts(plan, document)
                parent_uuid = folder_map.get(_folder_key(target_parts), target_uuid)
                if target_parts and not parent_uuid:
                    parent_uuid = _ensure_folder(cdp, folder_map=folder_map, checkpoint=checkpoint, parts=target_parts, parent_uuid=target_uuid, args=args)
                emit(args, f"开始导入钉钉文档：{document.title}", event="document.import.started", doc={"title": document.title, "index": index, "path": _relative_key(document.relative_path)})
                for resource in prepared.resources:
                    check_stopped(args)
                    if resource.resource_id in resource_uploaded:
                        continue
                    if resource.size > MAX_IMAGE_BYTES:
                        raise ExportError(f"图片超过 {MAX_IMAGE_BYTES // 1024 // 1024} MB 限制：{resource.relative_path}")
                    _stream_to_browser(
                        cdp,
                        resource_id=resource.resource_id,
                        data=resource.path.read_bytes(),
                        name=resource.path.name,
                        suffix=resource.path.suffix.lower().lstrip("."),
                        content_type=resource.content_type,
                    )
                    resource_uploaded.add(resource.resource_id)
                    image_uploads += 1
                document_resource_id = _upload_id("document", _relative_key(document.relative_path) + str(time.time_ns()))
                uploaded_document = _stream_to_browser(
                    cdp,
                    resource_id=document_resource_id,
                    data=prepared.data,
                    name=prepared.upload_name,
                    suffix=prepared.upload_suffix,
                    content_type=prepared.upload_content_type,
                    replace_resources=document.suffix in MARKDOWN_SUFFIXES,
                )
                throttle_request(args)
                imported_entry = call_import_helper(
                    cdp,
                    "importDocument",
                    {
                        "resourceId": document_resource_id,
                        "name": document.title,
                        "fileSize": int(uploaded_document.get("size") or len(prepared.data)),
                        "batchId": f"wandao-{int(time.time() * 1000)}-{index}",
                        "parentDentryUuid": parent_uuid,
                        "suffix": prepared.upload_suffix,
                        "documentType": document.document_type,
                    },
                    timeout=180,
                )
                target_id = str(imported_entry.get("dentryUuid") or "")
                if checkpoint:
                    checkpoint.complete_item(
                        item_key,
                        target_id=target_id,
                        metadata={
                            "relativePath": _relative_key(document.relative_path),
                            "dentryUuid": target_id,
                            "documentType": document.document_type,
                            "uploadSuffix": prepared.upload_suffix,
                            "localImageCount": len(prepared.resources),
                            "imageWarnings": prepared.image_warnings,
                        },
                    )
                imported += 1
                emit(args, f"钉钉文档导入完成：{document.title}", event="document.import.completed", doc={"id": target_id, "title": document.title, "index": index, "path": _relative_key(document.relative_path)}, stats={"imageUploadsInDoc": len(prepared.resources), "imageWarningsInDoc": len(prepared.image_warnings)})
            except ExportStopped:
                if checkpoint:
                    checkpoint.fail_item(item_key, "stopped")
                raise
            except Exception as exc:  # noqa: BLE001 - keep processing other documents for a complete report.
                message = _safe_error(exc)
                if checkpoint:
                    checkpoint.fail_item(item_key, message)
                failures.append({"path": _relative_key(document.relative_path), "title": document.title, "error": message})
                emit(args, f"钉钉文档导入失败：{document.title}：{message}", event="document.import.failed", level="error", doc={"title": document.title, "index": index, "path": _relative_key(document.relative_path)}, error={"type": type(exc).__name__, "message": message})
            if index % max(1, args.progress_every) == 0 or index == total:
                emit(args, f"progress {index}/{total} imported={imported} failures={len(failures)} image_uploads={image_uploads}", event="task.progress", progress={"current": index, "total": total}, stats={"importedDocs": imported, "failureCount": len(failures), "imageUploads": image_uploads})

        report_dir = default_data_dir() / "reports" / "dingtalk-import"
        report_dir.mkdir(parents=True, exist_ok=True)
        report_name = safe_path_segment(str(getattr(args, "checkpoint_task_id", "") or "") or f"import-{int(started)}", "import")
        report_file = report_dir / f"{report_name}.json"
        report = finalize_report(
            {
                "platform": "dingtalk",
                "target": target,
                "sourceRoot": str(plan.source_root),
                "rootFolderName": plan.root_folder_name,
                "totalDocs": total,
                "spreadsheetCount": sum(1 for doc in selected_documents if doc.document_type == 1),
                "importedDocs": imported,
                "skippedDocs": skipped,
                "folderCount": len(folder_map),
                "foldersCreated": folders_created,
                "imageUploads": image_uploads,
                "imageWarnings": image_warnings,
                "folderConflicts": plan.folder_conflicts,
                "skippedFiles": plan.skipped_files,
                "failures": failures,
                "elapsedSeconds": round(time.time() - started, 2),
                "checkpoint": checkpoint.stats() if checkpoint else {},
            },
            provider=PLUGIN_ID,
            mode="import",
            report_file=report_file,
            output=plan.source_root,
        )
        report_file.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        if checkpoint:
            if failures:
                checkpoint.fail_task(f"{len(failures)} 个文档导入失败", status="failed")
            else:
                checkpoint.complete_task(report)
        emit(args, "钉钉文档导入完成" if not failures else f"钉钉文档导入完成，但有 {len(failures)} 个失败项", event="task.completed", level="success" if not failures else "warn", reportFile=str(report_file), stats={"importedDocs": imported, "failureCount": len(failures), "imageUploads": image_uploads})
        return report
    finally:
        try:
            call_import_helper(cdp, "clear", timeout=20)
        except Exception:
            pass
        cdp.close()
        if process and args.close_started_chrome:
            process.terminate()
        if checkpoint:
            checkpoint.close()


def parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="导入本地文档到钉钉目录，保留目录和 Markdown 本地图片")
    parser.add_argument("--gui", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument("--login", action="store_true", help="打开钉钉网页并保存登录会话")
    parser.add_argument("--login-wait-seconds", type=int, default=0, help="非交互登录时等待会话的秒数")
    parser.add_argument("--probe", action="store_true", help="只检测目标钉钉目录")
    parser.add_argument("--plan", action="store_true", help="只扫描本地文件并验证目标目录，不创建内容")
    parser.add_argument("--import-one", action="store_true", help="仅导入一篇测试文档")
    parser.add_argument("--import-all", action="store_true", help="导入全部支持的本地文档")
    parser.add_argument("--target-url", default="", help="钉钉目标目录链接")
    parser.add_argument("--source-dir", default="", help="本地待导入目录")
    parser.add_argument("--source-file", default="", help="可选：单篇测试文件")
    parser.add_argument("--max-import", type=int, default=0, help="最多导入篇数，0 表示全部")
    parser.add_argument("--flatten-folders", action="store_true", help="平铺导入，不保留本地子目录")
    parser.add_argument("--no-create-root-folder", action="store_true", help="不在目标目录下新建同名根目录")
    parser.add_argument("--keep-number-prefix", action="store_true", help="保留本地文件名和目录名中的序号前缀（如 01-、56-），不从 Markdown 一级标题提取文档名")
    parser.add_argument("--require-images", action="store_true", help="本地图片处理失败时令对应 Markdown 导入失败")
    parser.add_argument("--yes", action="store_true", help="确认创建钉钉目录和文档")
    add_checkpoint_args(parser)
    parser.add_argument("--port", type=int, default=DEFAULT_PORT, help="Chrome 调试端口")
    parser.add_argument("--profile-dir", default=str(default_profile_path()), help="钉钉专用浏览器配置目录")
    parser.add_argument("--browser-path", default="", help="Chrome/Edge 可执行文件路径")
    parser.add_argument("--auth-file", default=str(default_auth_path()), help="登录会话摘要文件，不含 Cookie/Token")
    parser.add_argument("--progress-every", type=int, default=1, help="每处理多少篇输出一次进度")
    parser.add_argument("--request-delay", type=float, default=DEFAULT_REQUEST_DELAY, help="请求延迟秒")
    parser.add_argument("--request-jitter", type=float, default=DEFAULT_REQUEST_JITTER, help="请求随机浮动秒")
    parser.add_argument("--close-started-chrome", action="store_true", help="任务结束后关闭本插件启动的浏览器")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv or sys.argv[1:])
    try:
        if args.login:
            print(json.dumps(run_login(args), ensure_ascii=False, indent=2))
            return 0
        if args.probe:
            if not args.target_url:
                raise ExportError("检测前请填写钉钉目标目录链接。")
            print(json.dumps(probe_target(args), ensure_ascii=False, indent=2))
            return 0
        if not (args.plan or args.import_one or args.import_all):
            args.plan = True
        if not args.target_url:
            raise ExportError("请填写钉钉目标目录链接。")
        result = generate_plan(args) if args.plan else import_documents(args)
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 0 if not result.get("failures") else 1
    except ExportStopped as exc:
        emit(args, f"钉钉文档导入已停止：{exc}", event="task.stopped", level="warn")
        print(str(exc), file=sys.stderr, flush=True)
        return 130
    except ExportError as exc:
        message = _safe_error(exc)
        emit(args, f"钉钉文档导入失败：{message}", event="task.failed", level="error", error={"type": type(exc).__name__, "message": message})
        print(message, file=sys.stderr, flush=True)
        return 1
    except Exception as exc:  # noqa: BLE001 - final task boundary.
        message = _safe_error(exc)
        emit(args, f"钉钉文档导入失败：{message}", event="task.failed", level="error", error={"type": type(exc).__name__, "message": message})
        print(f"钉钉文档导入失败：{message}", file=sys.stderr, flush=True)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
