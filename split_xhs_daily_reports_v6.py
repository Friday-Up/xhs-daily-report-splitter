#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
小红书广告日报批量拆分脚本 v6

核心逻辑：
1. 从大日报【汇总数据源】按表头【归属项目】筛选数据（列顺序可调整，输出始终以模板列顺序为准）；
2. 【投放规划数据】【项目进度】【笔记对照】同步只保留当前项目关联数据；
3. 项目进度公式改为当前文件内部引用，移除模板中的旧大日报外链；
4. 透视表筛选保留当前项目，清空旧结果和记录缓存，打开后从当前数据刷新；
5. 推荐使用 --project-file 维护有效项目清单，只输出清单里的有效项目；
6. 自动输出匹配/缺失/重复项目检查结果，便于业务维护项目表。

依赖：Python 3.9+，只使用标准库，无需 pandas/openpyxl。

示例：
python split_xhs_daily_reports_v6.py --source "内容营销大日报V8.1-0601.xlsx" --template "26年5至6月大商超玩具618达人种草-6.1.xlsx" --output-dir "拆分结果" --project-file "有效项目清单.xlsx"

先检查不生成文件：
python split_xhs_daily_reports_v6.py --source "内容营销大日报V8.1-0601.xlsx" --template "26年5至6月大商超玩具618达人种草-6.1.xlsx" --output-dir "拆分检查" --project-file "有效项目清单.xlsx" --dry-run
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import html
import json
import posixpath
import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile

# Windows 中文控制台默认 GBK，重配 stdout/stderr 为 UTF-8 避免 UnicodeEncodeError
try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except (AttributeError, OSError):
    pass

import xml.etree.ElementTree as ET
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Iterator, List, Optional, Sequence, Set, Tuple
from xml.sax.saxutils import escape

VERSION = "v6"
SHEET_NAME = "汇总数据源"
PLAN_SHEET_NAME = "投放规划数据"
PROGRESS_SHEET_NAME = "项目进度"
NOTE_SHEET_NAME = "笔记对照"
SPLIT_REPORT_FILENAMES = (
    "项目拆分清单.csv",
    "未匹配项目.csv",
    "重复项目.csv",
)


@contextmanager
def resilient_temp_directory(
    prefix: str,
    parent: Path,
) -> Iterator[Path]:
    """Do not let a Windows file lock hide the original processing error."""
    path = Path(tempfile.mkdtemp(prefix=prefix, dir=parent))
    try:
        yield path
    finally:
        shutil.rmtree(path, ignore_errors=True)


# 【汇总数据源】按表头名称映射：大日报可调整列顺序，输出列顺序始终以模板为准。
# 以下固定列号仅作为兜底默认值（不传 SummaryLayout 时的旧行为）。
SOURCE_TO_TARGET = list(zip(range(1, 42), range(1, 42)))
NEEDED_SOURCE_COLS: Set[int] = set(range(1, 42))
TARGET_MAX_COL = 41
PROJECT_COL = 4
PLAN_COL = 9
PROJECT_PARSE_COLS = {PROJECT_COL, PLAN_COL}
PROJECT_HEADER_NAME = "归属项目"
PLAN_HEADER_NAME = "计划名称"
NOTE_ID_HEADER_NAMES = {"笔记id", "笔记ID", "笔记Id"}

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

CELL_RE = re.compile(rb'<c\b([^>]*)\br="([A-Z]+)([0-9]+)"([^>]*)>(.*?)</c>', re.S)
CELL_TOKEN_RE = re.compile(rb'<c\b[^>]*(?:/>|>.*?</c>)', re.S)
V_RE = re.compile(rb'<v>(.*?)</v>', re.S)
INLINE_T_RE = re.compile(rb'<is>.*?<t[^>]*>(.*?)</t>.*?</is>', re.S)
S_ATTR_RE = re.compile(rb'\bs="([0-9]+)"')
ROWNUM_RE = re.compile(rb'\br="([0-9]+)"')
FORMULA_REF_RE = re.compile(
    r"(?<![A-Za-z0-9_.])"
    r"(?P<prefix>(?:'(?:[^']|'')+'|"
    r"\[[^\]]+\][A-Za-z0-9_\u4e00-\u9fff]+|"
    r"[A-Za-z0-9_\u4e00-\u9fff]+)!)?"
    r"(?P<ref>\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?[A-Z]{1,3}\$?\d+)"
)

FALSE_STATUS = {"否", "无效", "停用", "不启用", "禁用", "false", "0", "no", "n", "inactive", "disabled"}
PROJECT_HEADER_CANDIDATES = {"项目名", "项目名称", "归属项目", "project", "project_name", "name"}
STATUS_HEADER_CANDIDATES = {"是否有效", "有效", "状态", "启用", "是否启用", "active", "enabled", "status"}


@dataclass
class ProjectFilter:
    projects: Set[str]
    ordered: List[str]
    duplicates: List[str]
    source_file: Optional[Path] = None


@dataclass
class SummaryLayout:
    """【汇总数据源】表头映射：src_col 为 None 表示模板该列在大日报中不存在。"""
    mapping: List[Tuple[Optional[int], int]]
    project_col: int
    plan_col: Optional[int]
    note_col: Optional[int]
    target_max_col: int
    dropped_source_names: List[str]
    missing_template_names: List[str]


@dataclass
class ProjectData:
    project: str
    summary_rows: Path
    summary_count: int
    note_ids: Set[str]
    planning_rows: Optional[Path] = None
    planning_count: int = 0
    note_rows: Optional[Path] = None
    note_count: int = 0


@dataclass
class ProgressCell:
    source_col: int
    value: object
    cell_type: Optional[str]
    formula: Optional[str]


@dataclass
class ProgressRow:
    row_num: int
    cells: List[ProgressCell]


def col_to_num(col: bytes | str) -> int:
    if isinstance(col, str):
        data = col.encode("ascii")
    else:
        data = col
    n = 0
    for ch in data:
        n = n * 26 + (ch - 64)
    return n


def num_to_col(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def safe_filename(name: str, max_len: int = 90) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", str(name)).strip()
    cleaned = re.sub(r'\s+', " ", cleaned).strip(" .") or "未命名项目"
    if len(cleaned) <= max_len:
        return cleaned
    digest = hashlib.sha1(cleaned.encode("utf-8")).hexdigest()[:8]
    return cleaned[:max_len - 9] + "_" + digest


def unique_output_path(output_dir: Path, project: str, used_names: Set[str]) -> Path:
    base = safe_filename(project)
    filename = base + ".xlsx"
    key = filename.lower()
    if key not in used_names:
        used_names.add(key)
        return output_dir / filename
    digest = hashlib.sha1(project.encode("utf-8")).hexdigest()[:8]
    filename = f"{base}_{digest}.xlsx"
    key = filename.lower()
    used_names.add(key)
    return output_dir / filename


def read_xml_text_from_zip(zf: zipfile.ZipFile, name: str) -> bytes:
    with zf.open(name) as f:
        return f.read()


def get_sheet_path(xlsx_path: Path, sheet_name: str) -> str:
    with zipfile.ZipFile(xlsx_path) as zf:
        workbook_xml = ET.fromstring(read_xml_text_from_zip(zf, "xl/workbook.xml"))
        rels_xml = ET.fromstring(read_xml_text_from_zip(zf, "xl/_rels/workbook.xml.rels"))
        rid_to_target = {rel.attrib.get("Id"): rel.attrib.get("Target") for rel in rels_xml if rel.attrib.get("Id")}
        for sheet in workbook_xml.findall(f".//{{{NS_MAIN}}}sheet"):
            if sheet.attrib.get("name") == sheet_name:
                rid = sheet.attrib.get(f"{{{NS_REL}}}id")
                target = rid_to_target[rid]
                if target.startswith("/"):
                    return target.lstrip("/")
                if target.startswith("xl/"):
                    return target
                return "xl/" + target
    raise ValueError(f"工作簿中没有找到 sheet：{sheet_name}")


def load_shared_strings(xlsx_path: Path) -> List[str]:
    strings: List[str] = []
    with zipfile.ZipFile(xlsx_path) as zf:
        if "xl/sharedStrings.xml" not in zf.namelist():
            return strings
        with zf.open("xl/sharedStrings.xml") as f:
            for _, elem in ET.iterparse(f, events=("end",)):
                if elem.tag == f"{{{NS_MAIN}}}si":
                    text = "".join(t.text or "" for t in elem.iter(f"{{{NS_MAIN}}}t"))
                    strings.append(text)
                    elem.clear()
    return strings


def iter_sheet_rows_from_zip(zf: zipfile.ZipFile, sheet_path: str, chunk_size: int = 1024 * 1024):
    """逐行读取 worksheet XML，避免把超大 sheet XML 一次性加载进内存。"""
    buffer = b""
    row_end_token = b"</row>"
    with zf.open(sheet_path) as f:
        while True:
            chunk = f.read(chunk_size)
            if not chunk:
                break
            buffer += chunk
            while True:
                start = buffer.find(b"<row")
                if start == -1:
                    buffer = buffer[-16:] if len(buffer) > 16 else buffer
                    break
                end = buffer.find(row_end_token, start)
                if end == -1:
                    if start > 0:
                        buffer = buffer[start:]
                    break
                end += len(row_end_token)
                yield buffer[start:end]
                buffer = buffer[end:]


def decode_cell_value(attrs: bytes, body: bytes, shared_strings: List[str]):
    inline_match = INLINE_T_RE.search(body)
    if inline_match:
        return html.unescape(inline_match.group(1).decode("utf-8", "ignore"))

    v_match = V_RE.search(body)
    if not v_match:
        return None
    raw = html.unescape(v_match.group(1).decode("utf-8", "ignore"))

    if b't="s"' in attrs:
        try:
            return shared_strings[int(raw)]
        except Exception:
            return raw
    if b't="str"' in attrs or b't="inlineStr"' in attrs or b't="e"' in attrs:
        return raw
    if b't="b"' in attrs:
        return raw == "1"

    try:
        num = float(raw)
        if num.is_integer():
            return int(num)
        return num
    except Exception:
        return raw


def parse_needed_cells(row_xml: bytes, shared_strings: List[str], needed_cols: Set[int]) -> Dict[int, object]:
    values: Dict[int, object] = {}
    pos = 0
    while True:
        pos = row_xml.find(b"<c", pos)
        if pos == -1:
            break
        tag_end = row_xml.find(b">", pos)
        if tag_end == -1:
            break

        attrs = row_xml[pos + 2:tag_end]
        rpos = attrs.find(b'r="')
        if rpos == -1:
            pos = tag_end + 1
            continue

        col_start = rpos + 3
        col_end = col_start
        while col_end < len(attrs) and 65 <= attrs[col_end] <= 90:
            col_end += 1
        if col_end == col_start:
            pos = tag_end + 1
            continue

        col = col_to_num(attrs[col_start:col_end])
        if attrs.rstrip().endswith(b"/"):
            if col in needed_cols:
                values[col] = None
            pos = tag_end + 1
            continue

        cell_end = row_xml.find(b"</c>", tag_end)
        if cell_end == -1:
            break

        if col in needed_cols:
            values[col] = decode_cell_value(attrs, row_xml[tag_end + 1:cell_end], shared_strings)
        pos = cell_end + 4
    return values


def cell_token_col(cell_xml: bytes) -> int:
    match = re.search(rb'\br="([A-Z]+)\d+"', cell_xml[:200])
    return col_to_num(match.group(1)) if match else 0


def filter_row_cells(row_xml: bytes, start_col: int, end_col: int) -> bytes:
    tag_end = row_xml.find(b">")
    if tag_end == -1:
        return row_xml
    cells = [
        token.group(0)
        for token in CELL_TOKEN_RE.finditer(row_xml)
        if start_col <= cell_token_col(token.group(0)) <= end_col
    ]
    return row_xml[:tag_end + 1] + b"".join(cells) + b"</row>"


def find_header_layout(
    sheet_xml: bytes,
    shared_strings: List[str],
    header_name: str,
    leading_columns: int,
    column_count: int,
) -> Tuple[int, int]:
    for row_match in re.finditer(rb'<row\b.*?</row>', sheet_xml, re.S):
        row_xml = row_match.group(0)
        values = parse_needed_cells(row_xml, shared_strings, set(range(1, 512)))
        for col, value in values.items():
            if str(value or "").strip() == header_name:
                row_num_match = ROWNUM_RE.search(row_xml[:200])
                if not row_num_match:
                    break
                start_col = col - leading_columns
                if start_col < 1:
                    raise ValueError(f"sheet 表头【{header_name}】位置异常")
                return int(row_num_match.group(1)), start_col
    raise ValueError(f"sheet 中未找到表头【{header_name}】")


def split_cell_reference(ref: str) -> Tuple[str, str, str, str]:
    match = re.fullmatch(r"(\$?)([A-Z]{1,3})(\$?)(\d+)", ref)
    if not match:
        raise ValueError(f"无效单元格引用：{ref}")
    return match.groups()


def shift_column_reference(ref: str, delta_col: int, respect_absolute: bool) -> str:
    absolute, column = ("$", ref[1:]) if ref.startswith("$") else ("", ref)
    if respect_absolute and absolute:
        return ref
    shifted = col_to_num(column) + delta_col
    if shifted < 1:
        raise ValueError(f"公式列引用越界：{ref}，偏移 {delta_col}")
    return absolute + num_to_col(shifted)


def shift_formula_reference(ref: str, delta_col: int, delta_row: int, respect_absolute: bool) -> str:
    if ":" in ref and not any(ch.isdigit() for ch in ref):
        left, right = ref.split(":", 1)
        return (
            shift_column_reference(left, delta_col, respect_absolute)
            + ":"
            + shift_column_reference(right, delta_col, respect_absolute)
        )

    abs_col, column, abs_row, row_text = split_cell_reference(ref)
    col_delta = 0 if respect_absolute and abs_col else delta_col
    row_delta = 0 if respect_absolute and abs_row else delta_row
    new_col = col_to_num(column) + col_delta
    new_row = int(row_text) + row_delta
    if new_col < 1 or new_row < 1:
        raise ValueError(f"公式引用越界：{ref}")
    return f"{abs_col}{num_to_col(new_col)}{abs_row}{new_row}"


def relocate_progress_reference(ref: str, delta_col: int, delta_row: int) -> str:
    """Move a project-progress block while preserving absolute row anchors."""
    if ":" in ref and not any(ch.isdigit() for ch in ref):
        left, right = ref.split(":", 1)
        return (
            shift_column_reference(left, delta_col, respect_absolute=False)
            + ":"
            + shift_column_reference(right, delta_col, respect_absolute=False)
        )

    abs_col, column, abs_row, row_text = split_cell_reference(ref)
    new_col = col_to_num(column) + delta_col
    new_row = int(row_text) + (0 if abs_row else delta_row)
    if new_col < 1 or new_row < 1:
        raise ValueError(f"项目进度公式引用越界：{ref}")
    return f"{abs_col}{num_to_col(new_col)}{abs_row}{new_row}"


def formula_sheet_name(prefix: Optional[str]) -> Optional[str]:
    if not prefix:
        return None
    name = prefix[:-1]
    if name.startswith("'") and name.endswith("'"):
        name = name[1:-1].replace("''", "'")
    if "]" in name:
        name = name.rsplit("]", 1)[1]
    return name


def transform_formula_code(formula: str, transform) -> str:
    """Apply a reference transform outside Excel double-quoted literals."""
    parts: List[str] = []
    code_start = 0
    index = 0
    while index < len(formula):
        if formula[index] != '"':
            index += 1
            continue

        parts.append(transform(formula[code_start:index]))
        literal_start = index
        index += 1
        while index < len(formula):
            if formula[index] != '"':
                index += 1
                continue
            if index + 1 < len(formula) and formula[index + 1] == '"':
                index += 2
                continue
            index += 1
            break
        parts.append(formula[literal_start:index])
        code_start = index
    parts.append(transform(formula[code_start:]))
    return "".join(parts)


def localize_formula_prefix(prefix: str, sheet_name: Optional[str]) -> str:
    if sheet_name in {
        SHEET_NAME,
        PLAN_SHEET_NAME,
        PROGRESS_SHEET_NAME,
        NOTE_SHEET_NAME,
    } and "[" in prefix:
        return f"{sheet_name}!"
    return prefix


def translate_shared_formula(formula: str, delta_col: int, delta_row: int) -> str:
    def replace(match: re.Match) -> str:
        prefix = match.group("prefix") or ""
        shifted = shift_formula_reference(
            match.group("ref"),
            delta_col,
            delta_row,
            respect_absolute=True,
        )
        return prefix + shifted

    return transform_formula_code(
        formula,
        lambda code: FORMULA_REF_RE.sub(replace, code),
    )


def translate_progress_formula(
    formula: str,
    progress_col_offset: int,
    planning_col_offset: int,
    progress_row_offset: int = 0,
) -> str:
    offsets = {
        None: progress_col_offset,
        PROGRESS_SHEET_NAME: progress_col_offset,
        PLAN_SHEET_NAME: planning_col_offset,
        SHEET_NAME: 0,
        NOTE_SHEET_NAME: 0,
    }

    def replace(match: re.Match) -> str:
        prefix = match.group("prefix") or ""
        sheet_name = formula_sheet_name(match.group("prefix"))
        delta_col = offsets.get(sheet_name, 0)
        delta_row = (
            progress_row_offset
            if sheet_name in {None, PROGRESS_SHEET_NAME}
            else 0
        )
        shifted = relocate_progress_reference(
            match.group("ref"),
            delta_col,
            delta_row,
        )
        return localize_formula_prefix(prefix, sheet_name) + shifted

    return transform_formula_code(
        formula,
        lambda code: FORMULA_REF_RE.sub(replace, code),
    )


def project_from_values(
    values_by_col: Dict[int, object],
    project_col: int = PROJECT_COL,
    plan_col: Optional[int] = PLAN_COL,
) -> str:
    project = values_by_col.get(project_col)
    if project is not None and str(project).strip():
        return str(project).strip()
    if plan_col is not None:
        plan = values_by_col.get(plan_col)
        if plan is not None and str(plan).strip():
            return str(plan).split("-")[0].strip()
    return "未识别项目"


def map_source_to_target(
    values_by_col: Dict[int, object],
    layout: Optional[SummaryLayout] = None,
) -> List[object]:
    if layout is None:
        row = [None] * TARGET_MAX_COL
        for src_col, tgt_col in SOURCE_TO_TARGET:
            row[tgt_col - 1] = values_by_col.get(src_col)
        return row
    row = [None] * layout.target_max_col
    for src_col, tgt_col in layout.mapping:
        if src_col is not None:
            row[tgt_col - 1] = values_by_col.get(src_col)
    return row


def read_sheet_header_map(
    xlsx_path: Path,
    sheet_name: str,
    max_col: int = 200,
) -> Dict[int, str]:
    """读取 sheet 第 1 行表头：列号 -> 名称（去空白，忽略空单元格）。"""
    shared_strings = load_shared_strings(xlsx_path)
    sheet_path = get_sheet_path(xlsx_path, sheet_name)
    with zipfile.ZipFile(xlsx_path) as zf:
        for row_xml in iter_sheet_rows_from_zip(zf, sheet_path):
            row_match = ROWNUM_RE.search(row_xml[:120])
            if not row_match:
                continue
            if int(row_match.group(1)) != 1:
                break
            values = parse_needed_cells(
                row_xml, shared_strings, set(range(1, max_col + 1))
            )
            return {
                col: str(value).strip()
                for col, value in values.items()
                if value is not None and str(value).strip()
            }
    raise ValueError(f"{xlsx_path.name} 的【{sheet_name}】缺少表头行")


def find_header_col(header: Dict[int, str], names: Set[str]) -> Optional[int]:
    normalized = {name.strip().lower() for name in names}
    for col, name in sorted(header.items()):
        if name.strip().lower() in normalized:
            return col
    return None


def resolve_summary_layout(
    source_header: Dict[int, str],
    template_header: Dict[int, str],
) -> SummaryLayout:
    """按表头名称建立 大日报 -> 模板 的列映射（纯函数，便于测试）。"""
    source_by_name: Dict[str, int] = {}
    source_by_name_lower: Dict[str, int] = {}
    for col, name in sorted(source_header.items()):
        source_by_name.setdefault(name, col)
        source_by_name_lower.setdefault(name.lower(), col)

    mapping: List[Tuple[Optional[int], int]] = []
    for tgt_col in sorted(template_header):
        name = template_header[tgt_col]
        src_col = source_by_name.get(name)
        if src_col is None:
            src_col = source_by_name_lower.get(name.lower())
        mapping.append((src_col, tgt_col))

    project_col = find_header_col(source_header, {PROJECT_HEADER_NAME})
    if project_col is None:
        raise ValueError(
            f"大日报【汇总数据源】表头中找不到【{PROJECT_HEADER_NAME}】列，"
            "请检查表头是否被删除或改名。"
        )
    plan_col = find_header_col(source_header, {PLAN_HEADER_NAME})
    note_col = find_header_col(source_header, NOTE_ID_HEADER_NAMES)

    source_names_lower = {name.lower() for name in source_header.values()}
    template_names_lower = {name.lower() for name in template_header.values()}
    dropped = [
        name
        for _, name in sorted(source_header.items())
        if name.lower() not in template_names_lower
    ]
    missing = [
        name
        for _, name in sorted(template_header.items())
        if name.lower() not in source_names_lower
    ]
    return SummaryLayout(
        mapping=mapping,
        project_col=project_col,
        plan_col=plan_col,
        note_col=note_col,
        target_max_col=max(template_header),
        dropped_source_names=dropped,
        missing_template_names=missing,
    )


def build_summary_layout(source_path: Path, template_path: Path) -> SummaryLayout:
    return resolve_summary_layout(
        read_sheet_header_map(source_path, SHEET_NAME),
        read_sheet_header_map(template_path, SHEET_NAME),
    )


def detect_header_indexes(header: Sequence[str]) -> Tuple[int, Optional[int]]:
    normalized = [h.strip().lower() for h in header]
    project_idx = 0
    status_idx: Optional[int] = None
    for idx, name in enumerate(normalized):
        if name in PROJECT_HEADER_CANDIDATES:
            project_idx = idx
            break
    for idx, name in enumerate(normalized):
        if name in STATUS_HEADER_CANDIDATES:
            status_idx = idx
            break
    return project_idx, status_idx


def normalize_table_rows(rows: List[List[object]]) -> ProjectFilter:
    projects: Set[str] = set()
    ordered: List[str] = []
    duplicates: List[str] = []

    rows = [row for row in rows if row and any(str(cell).strip() for cell in row if cell is not None)]
    if not rows:
        return ProjectFilter(projects, ordered, duplicates, None)

    first_row = ["" if cell is None else str(cell).strip() for cell in rows[0]]
    has_header = any(cell.lower() in PROJECT_HEADER_CANDIDATES or cell.lower() in STATUS_HEADER_CANDIDATES for cell in first_row)
    project_idx, status_idx = detect_header_indexes(first_row) if has_header else (0, None)
    data_rows = rows[1:] if has_header else rows

    for row in data_rows:
        if project_idx >= len(row):
            continue
        name = "" if row[project_idx] is None else str(row[project_idx]).strip()
        if not name or name.startswith("#"):
            continue
        if status_idx is not None and status_idx < len(row):
            status = "" if row[status_idx] is None else str(row[status_idx]).strip().lower()
            if status in FALSE_STATUS:
                continue
        if name in projects:
            duplicates.append(name)
            continue
        projects.add(name)
        ordered.append(name)
    return ProjectFilter(projects, ordered, duplicates, None)


def get_sheet_paths(xlsx_path: Path) -> Dict[str, str]:
    with zipfile.ZipFile(xlsx_path) as zf:
        workbook_xml = ET.fromstring(read_xml_text_from_zip(zf, "xl/workbook.xml"))
        rels_xml = ET.fromstring(read_xml_text_from_zip(zf, "xl/_rels/workbook.xml.rels"))
        rid_to_target = {rel.attrib.get("Id"): rel.attrib.get("Target") for rel in rels_xml if rel.attrib.get("Id")}
        result: Dict[str, str] = {}
        for sheet in workbook_xml.findall(f".//{{{NS_MAIN}}}sheet"):
            name = sheet.attrib.get("name") or ""
            rid = sheet.attrib.get(f"{{{NS_REL}}}id")
            target = rid_to_target.get(rid)
            if not name or not target:
                continue
            if target.startswith("/"):
                path = target.lstrip("/")
            elif target.startswith("xl/"):
                path = target
            else:
                path = "xl/" + target
            result[name] = path
        return result


def parse_all_cells(row_xml: bytes, shared_strings: List[str]) -> Dict[int, object]:
    values: Dict[int, object] = {}
    pos = 0
    while True:
        pos = row_xml.find(b"<c", pos)
        if pos == -1:
            break
        tag_end = row_xml.find(b">", pos)
        if tag_end == -1:
            break
        attrs = row_xml[pos + 2:tag_end]
        rpos = attrs.find(b'r="')
        if rpos == -1:
            pos = tag_end + 1
            continue
        col_start = rpos + 3
        col_end = col_start
        while col_end < len(attrs) and 65 <= attrs[col_end] <= 90:
            col_end += 1
        if col_end == col_start:
            pos = tag_end + 1
            continue
        col = col_to_num(attrs[col_start:col_end])
        cell_end = row_xml.find(b"</c>", tag_end)
        if cell_end == -1:
            break
        values[col] = decode_cell_value(attrs, row_xml[tag_end + 1:cell_end], shared_strings)
        pos = cell_end + 4
    return values


def cell_ref_to_col(ref: str) -> int:
    letters = "".join(ch for ch in ref if "A" <= ch <= "Z")
    return col_to_num(letters) if letters else 0


def decode_et_cell(cell: ET.Element, shared_strings: List[str]):
    cell_type = cell.attrib.get("t")
    if cell_type == "inlineStr":
        return "".join(t.text or "" for t in cell.iter(f"{{{NS_MAIN}}}t"))
    v = cell.find(f"{{{NS_MAIN}}}v")
    if v is None or v.text is None:
        return None
    raw = v.text
    if cell_type == "s":
        try:
            return shared_strings[int(raw)]
        except Exception:
            return raw
    if cell_type in {"str", "e"}:
        return raw
    if cell_type == "b":
        return raw == "1"
    try:
        num = float(raw)
        if num.is_integer():
            return int(num)
        return num
    except Exception:
        return raw


def read_project_xlsx(project_file: Path, project_sheet: Optional[str] = None) -> ProjectFilter:
    sheet_paths = get_sheet_paths(project_file)
    if not sheet_paths:
        raise ValueError(f"项目清单 Excel 中没有可读取的 sheet：{project_file}")

    if project_sheet:
        if project_sheet not in sheet_paths:
            available = "、".join(sheet_paths.keys())
            raise ValueError(f"项目清单中没有 sheet【{project_sheet}】；可选 sheet：{available}")
        selected_sheet = project_sheet
    elif "有效项目清单" in sheet_paths:
        selected_sheet = "有效项目清单"
    else:
        selected_sheet = next(iter(sheet_paths.keys()))

    shared_strings = load_shared_strings(project_file)
    rows: List[List[object]] = []
    with zipfile.ZipFile(project_file) as zf:
        with zf.open(sheet_paths[selected_sheet]) as f:
            for _, elem in ET.iterparse(f, events=("end",)):
                if elem.tag != f"{{{NS_MAIN}}}row":
                    continue
                values_by_col: Dict[int, object] = {}
                for cell in elem.findall(f"{{{NS_MAIN}}}c"):
                    ref = cell.attrib.get("r", "")
                    col = cell_ref_to_col(ref)
                    if col:
                        values_by_col[col] = decode_et_cell(cell, shared_strings)
                if values_by_col:
                    max_col = max(values_by_col)
                    row = [values_by_col.get(i) for i in range(1, max_col + 1)]
                    while row and (row[-1] is None or str(row[-1]).strip() == ""):
                        row.pop()
                    rows.append(row)
                elem.clear()

    result = normalize_table_rows(rows)
    result.source_file = project_file
    return result


def read_project_file(project_file: Path, project_sheet: Optional[str] = None) -> ProjectFilter:
    suffix = project_file.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        return read_project_xlsx(project_file, project_sheet)
    if suffix in {".xls"}:
        raise ValueError("暂不支持 .xls 老格式，请另存为 .xlsx 后再作为有效项目清单。")

    rows: List[List[object]] = []
    with open(project_file, "r", encoding="utf-8-sig", newline="") as f:
        if suffix in {".txt", ".list"}:
            for line in f:
                name = line.strip()
                if not name or name.startswith("#") or name == "项目名":
                    continue
                rows.append([name])
        else:
            sample = f.read(4096)
            f.seek(0)
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=",\t;") if sample.strip() else csv.excel
            except Exception:
                dialect = csv.excel
            reader = csv.reader(f, dialect)
            rows = [row for row in reader if row and any(cell.strip() for cell in row)]

    result = normalize_table_rows(rows)
    result.source_file = project_file
    return result


def build_project_filter(project_file: Optional[Path], only_project: Optional[str], project_sheet: Optional[str] = None) -> Optional[ProjectFilter]:
    if only_project:
        name = only_project.strip()
        return ProjectFilter({name}, [name], [], None)
    if not project_file:
        return None
    return read_project_file(project_file, project_sheet)


def write_project_reports(output_dir: Path, manifest_rows: List[List[object]], missing_projects: List[str], duplicate_projects: List[str]) -> None:
    manifest_path = output_dir / "项目拆分清单.csv"
    with open(manifest_path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["项目名", "状态", "行数", "输出文件"])
        w.writerows(manifest_rows)

    if missing_projects:
        with open(output_dir / "未匹配项目.csv", "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["项目名", "说明"])
            for project in missing_projects:
                w.writerow([project, "有效项目清单中存在，但大日报【归属项目】未匹配到"])

    if duplicate_projects:
        with open(output_dir / "重复项目.csv", "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["项目名", "说明"])
            for project in duplicate_projects:
                w.writerow([project, "项目清单中重复出现，脚本只保留第一次"])


def publish_split_outputs(
    staging_dir: Path,
    output_dir: Path,
    include_workbooks: bool,
) -> None:
    """Replace managed outputs, restoring the previous set if promotion fails."""
    backup_dir = staging_dir.parent / "previous_outputs"
    backup_dir.mkdir()

    old_paths = [
        output_dir / name
        for name in SPLIT_REPORT_FILENAMES
        if (output_dir / name).exists()
    ]
    new_paths = [
        staging_dir / name
        for name in SPLIT_REPORT_FILENAMES
        if (staging_dir / name).exists()
    ]
    if include_workbooks:
        new_workbooks = sorted(staging_dir.glob("*.xlsx"))
        managed_names = {path.name for path in new_workbooks}
        manifest_path = output_dir / "项目拆分清单.csv"
        if manifest_path.exists():
            with open(
                manifest_path,
                "r",
                encoding="utf-8-sig",
                newline="",
            ) as manifest_file:
                for row in csv.DictReader(manifest_file):
                    filename = row.get("输出文件", "").strip()
                    if filename and Path(filename).name == filename:
                        managed_names.add(filename)
        old_paths.extend(
            output_dir / name
            for name in sorted(managed_names)
            if (output_dir / name).is_file()
        )
        new_paths.extend(new_workbooks)

    moved_old: List[Tuple[Path, Path]] = []
    moved_new: List[Tuple[Path, Path]] = []
    try:
        for old_path in old_paths:
            backup_path = backup_dir / old_path.name
            old_path.replace(backup_path)
            moved_old.append((backup_path, old_path))
        for new_path in new_paths:
            final_path = output_dir / new_path.name
            new_path.replace(final_path)
            moved_new.append((final_path, new_path))
    except Exception:
        rollback_errors: List[str] = []
        for final_path, staged_path in reversed(moved_new):
            try:
                final_path.replace(staged_path)
            except Exception as exc:
                rollback_errors.append(f"{final_path.name}: {exc}")
        for backup_path, original_path in reversed(moved_old):
            try:
                backup_path.replace(original_path)
            except Exception as exc:
                rollback_errors.append(f"{original_path.name}: {exc}")
        if rollback_errors:
            raise RuntimeError(
                "发布拆分结果失败，且旧文件回滚不完整："
                + "；".join(rollback_errors)
            )
        raise


def ordered_projects_from_counts(counts: Dict[str, int], project_filter: Optional[ProjectFilter]) -> List[str]:
    if project_filter is not None:
        return [project for project in project_filter.ordered if project in counts]
    return sorted(counts, key=lambda p: (-counts[p], p))


def scan_project_counts(source_path: Path, project_filter: Optional[ProjectFilter], output_dir: Path) -> List[Tuple[str, int]]:
    shared_strings = load_shared_strings(source_path)
    sheet_path = get_sheet_path(source_path, SHEET_NAME)
    filter_set = project_filter.projects if project_filter else None
    header = read_sheet_header_map(source_path, SHEET_NAME)
    project_col = find_header_col(header, {PROJECT_HEADER_NAME})
    if project_col is None:
        raise ValueError(
            f"大日报【汇总数据源】表头中找不到【{PROJECT_HEADER_NAME}】列，"
            "请检查表头是否被删除或改名。"
        )
    plan_col = find_header_col(header, {PLAN_HEADER_NAME})
    parse_cols = {project_col} | ({plan_col} if plan_col is not None else set())
    counts: Dict[str, int] = {}
    scanned = 0
    t0 = time.time()
    with zipfile.ZipFile(source_path) as zf:
        for row_xml in iter_sheet_rows_from_zip(zf, sheet_path):
            rn = ROWNUM_RE.search(row_xml[:120])
            if not rn or int(rn.group(1)) == 1:
                continue
            scanned += 1
            project_values = parse_needed_cells(row_xml, shared_strings, parse_cols)
            project = project_from_values(project_values, project_col, plan_col)
            if filter_set is not None and project not in filter_set:
                continue
            counts[project] = counts.get(project, 0) + 1
            if scanned % 100000 == 0:
                print(f"已扫描 {scanned} 行，用时 {time.time() - t0:.1f}s", file=sys.stderr, flush=True)

    ordered = ordered_projects_from_counts(counts, project_filter)
    matched = [(project, counts[project]) for project in ordered]
    missing = [p for p in project_filter.ordered if p not in counts] if project_filter else []
    manifest_rows = [[p, "匹配", counts[p], ""] for p in ordered]
    for p in missing:
        manifest_rows.append([p, "未匹配", 0, ""])
    write_project_reports(output_dir, manifest_rows, missing, project_filter.duplicates if project_filter else [])
    return matched


def write_project_temp_files(
    source_path: Path,
    project_filter: Optional[ProjectFilter],
    temp_dir: Path,
    output_dir: Path,
    layout: Optional[SummaryLayout] = None,
) -> List[ProjectData]:
    shared_strings = load_shared_strings(source_path)
    sheet_path = get_sheet_path(source_path, SHEET_NAME)
    filter_set = project_filter.projects if project_filter else None
    if layout is not None:
        project_col = layout.project_col
        plan_col = layout.plan_col
        note_col = layout.note_col
        parse_cols = {project_col} | ({plan_col} if plan_col is not None else set())
        needed_cols = {src for src, _ in layout.mapping if src is not None} | parse_cols
        if note_col is not None:
            needed_cols.add(note_col)
    else:
        project_col = PROJECT_COL
        plan_col = PLAN_COL
        note_col = 12
        parse_cols = PROJECT_PARSE_COLS
        needed_cols = NEEDED_SOURCE_COLS

    handles: Dict[str, object] = {}
    project_to_file: Dict[str, Path] = {}
    counts: Dict[str, int] = {}
    note_ids: Dict[str, Set[str]] = {}
    scanned = 0
    t0 = time.time()

    try:
        with zipfile.ZipFile(source_path) as zf:
            for row_xml in iter_sheet_rows_from_zip(zf, sheet_path):
                rn = ROWNUM_RE.search(row_xml[:120])
                if not rn or int(rn.group(1)) == 1:
                    continue
                scanned += 1

                project_values = parse_needed_cells(row_xml, shared_strings, parse_cols)
                project = project_from_values(project_values, project_col, plan_col)
                if filter_set is not None and project not in filter_set:
                    if scanned % 100000 == 0:
                        print(f"已扫描 {scanned} 行，用时 {time.time() - t0:.1f}s", file=sys.stderr, flush=True)
                    continue

                values_by_col = parse_needed_cells(row_xml, shared_strings, needed_cols)
                mapped_row = map_source_to_target(values_by_col, layout)

                if project not in project_to_file:
                    digest = hashlib.sha1(project.encode("utf-8")).hexdigest()[:12]
                    project_to_file[project] = temp_dir / f"{digest}.jsonl"
                    handles[project] = open(project_to_file[project], "a", encoding="utf-8")
                    counts[project] = 0
                    note_ids[project] = set()
                handles[project].write(json.dumps(mapped_row, ensure_ascii=False, separators=(",", ":")) + "\n")
                counts[project] += 1
                note_id = values_by_col.get(note_col) if note_col is not None else None
                if note_id is not None and str(note_id).strip():
                    note_ids[project].add(str(note_id).strip())

                if scanned % 100000 == 0:
                    print(f"已扫描 {scanned} 行，用时 {time.time() - t0:.1f}s", file=sys.stderr, flush=True)
    finally:
        for fh in handles.values():
            fh.close()

    ordered = ordered_projects_from_counts(counts, project_filter)
    missing = [p for p in project_filter.ordered if p not in counts] if project_filter else []
    manifest_rows = [[p, "待生成", counts[p], ""] for p in ordered]
    for p in missing:
        manifest_rows.append([p, "未匹配", 0, ""])
    write_project_reports(output_dir, manifest_rows, missing, project_filter.duplicates if project_filter else [])

    return [
        ProjectData(
            project=project,
            summary_rows=project_to_file[project],
            summary_count=counts[project],
            note_ids=note_ids[project],
        )
        for project in ordered
    ]


def populate_planning_temp_files(
    source_path: Path,
    projects: List[ProjectData],
    temp_dir: Path,
) -> None:
    by_name = {item.project: item for item in projects}
    if not by_name:
        return

    shared_strings = load_shared_strings(source_path)
    sheet_path = get_sheet_path(source_path, PLAN_SHEET_NAME)
    handles: Dict[str, object] = {}
    try:
        for project, item in by_name.items():
            digest = hashlib.sha1((project + ":planning").encode("utf-8")).hexdigest()[:12]
            item.planning_rows = temp_dir / f"{digest}.jsonl"
            handles[project] = open(item.planning_rows, "w", encoding="utf-8")

        with zipfile.ZipFile(source_path) as zf:
            for row_xml in iter_sheet_rows_from_zip(zf, sheet_path):
                rn = ROWNUM_RE.search(row_xml[:200])
                if not rn or int(rn.group(1)) == 1:
                    continue
                values = parse_needed_cells(row_xml, shared_strings, {1, 2, 3})
                project = str(values.get(1) or "").strip()
                item = by_name.get(project)
                if item is None:
                    continue
                row = [values.get(col) for col in range(1, 4)]
                handles[project].write(json.dumps(row, ensure_ascii=False, separators=(",", ":")) + "\n")
                item.planning_count += 1
    finally:
        for handle in handles.values():
            handle.close()


def populate_note_temp_files(
    source_path: Path,
    projects: List[ProjectData],
    temp_dir: Path,
) -> None:
    note_to_projects: Dict[str, List[ProjectData]] = {}
    handles: Dict[str, object] = {}
    for item in projects:
        digest = hashlib.sha1((item.project + ":notes").encode("utf-8")).hexdigest()[:12]
        item.note_rows = temp_dir / f"{digest}.jsonl"
        handles[item.project] = open(item.note_rows, "w", encoding="utf-8")
        for note_id in item.note_ids:
            note_to_projects.setdefault(note_id, []).append(item)

    try:
        if not note_to_projects:
            return
        shared_strings = load_shared_strings(source_path)
        sheet_path = get_sheet_path(source_path, NOTE_SHEET_NAME)
        processed_note_ids: Set[str] = set()
        with zipfile.ZipFile(source_path) as zf:
            for row_xml in iter_sheet_rows_from_zip(zf, sheet_path):
                rn = ROWNUM_RE.search(row_xml[:200])
                if not rn or int(rn.group(1)) == 1:
                    continue
                values = parse_needed_cells(row_xml, shared_strings, {1, 2, 3})
                note_id = str(values.get(1) or "").strip()
                if note_id in processed_note_ids:
                    continue
                matched_projects = note_to_projects.get(note_id)
                if not matched_projects:
                    continue
                processed_note_ids.add(note_id)
                row = [values.get(col) for col in range(1, 4)]
                encoded = json.dumps(row, ensure_ascii=False, separators=(",", ":")) + "\n"
                for item in matched_projects:
                    handles[item.project].write(encoded)
                    item.note_count += 1
    finally:
        for handle in handles.values():
            handle.close()


def cell_ref_parts(ref: str) -> Tuple[int, int]:
    match = re.fullmatch(r"([A-Z]+)(\d+)", ref)
    if not match:
        raise ValueError(f"无效单元格坐标：{ref}")
    return col_to_num(match.group(1)), int(match.group(2))


def read_project_progress_rows(
    source_path: Path,
    project_names: Set[str],
) -> Dict[str, ProgressRow]:
    shared_strings = load_shared_strings(source_path)
    sheet_path = get_sheet_path(source_path, PROGRESS_SHEET_NAME)
    with zipfile.ZipFile(source_path) as zf:
        root = ET.fromstring(zf.read(sheet_path))

    shared_formulas: Dict[str, Tuple[str, str]] = {}
    for cell in root.iter(f"{{{NS_MAIN}}}c"):
        formula = cell.find(f"{{{NS_MAIN}}}f")
        if formula is None or not formula.text or formula.attrib.get("t") != "shared":
            continue
        shared_index = formula.attrib.get("si")
        if shared_index:
            shared_formulas[shared_index] = (cell.attrib.get("r", ""), formula.text)

    result: Dict[str, ProgressRow] = {}
    for row in root.findall(f".//{{{NS_MAIN}}}row"):
        row_num = int(row.attrib.get("r", "0") or 0)
        cells = row.findall(f"{{{NS_MAIN}}}c")
        project = ""
        for cell in cells:
            col_num, _ = cell_ref_parts(cell.attrib.get("r", ""))
            if col_num == 3:
                project = str(decode_et_cell(cell, shared_strings) or "").strip()
                break
        if project not in project_names:
            continue

        progress_cells: List[ProgressCell] = []
        for cell in cells:
            ref = cell.attrib.get("r", "")
            col_num, _ = cell_ref_parts(ref)
            if not 1 <= col_num <= 29:
                continue
            formula = cell.find(f"{{{NS_MAIN}}}f")
            formula_text: Optional[str] = None
            if formula is not None:
                formula_text = formula.text
                if not formula_text and formula.attrib.get("t") == "shared":
                    shared_index = formula.attrib.get("si", "")
                    master = shared_formulas.get(shared_index)
                    if master:
                        master_ref, master_formula = master
                        master_col, master_row = cell_ref_parts(master_ref)
                        formula_text = translate_shared_formula(
                            master_formula,
                            col_num - master_col,
                            row_num - master_row,
                        )
            progress_cells.append(
                ProgressCell(
                    source_col=col_num,
                    value=decode_et_cell(cell, shared_strings),
                    cell_type=cell.attrib.get("t"),
                    formula=formula_text,
                )
            )
        result[project] = ProgressRow(row_num=row_num, cells=progress_cells)
    return result


def split_sheet_template(template_sheet_xml: bytes) -> Tuple[bytes, bytes, Dict[int, str], bytes]:
    start = template_sheet_xml.find(b"<sheetData>")
    end = template_sheet_xml.find(b"</sheetData>")
    if start == -1 or end == -1:
        raise ValueError("模板 sheet XML 中未找到 <sheetData>")
    before = template_sheet_xml[:start] + b"<sheetData>"
    inner = template_sheet_xml[start + len(b"<sheetData>"):end]
    after = template_sheet_xml[end:]

    row1 = re.search(rb'<row\b[^>]*\br="1"[^>]*>.*?</row>', inner, re.S)
    row2 = re.search(rb'<row\b[^>]*\br="2"[^>]*>.*?</row>', inner, re.S)
    if not row1:
        raise ValueError("模板【汇总数据源】缺少表头行 r=1")

    style_by_col: Dict[int, str] = {}
    if row2:
        for c in CELL_RE.finditer(row2.group(0)):
            col_num = col_to_num(c.group(2))
            s_match = S_ATTR_RE.search(c.group(1) + c.group(4))
            if s_match:
                style_by_col[col_num] = s_match.group(1).decode("ascii")
    return before, row1.group(0), style_by_col, after


def cell_xml(row_num: int, col_num: int, value, style_by_col: Dict[int, str]) -> str:
    if value is None or value == "":
        return ""
    ref = f"{num_to_col(col_num)}{row_num}"
    style = f' s="{style_by_col[col_num]}"' if col_num in style_by_col else ""

    if isinstance(value, bool):
        return f'<c r="{ref}"{style} t="b"><v>{1 if value else 0}</v></c>'
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}"{style}><v>{value}</v></c>'

    text = str(value)
    escaped = escape(text)
    space = ' xml:space="preserve"' if text[:1].isspace() or text[-1:].isspace() else ""
    return f'<c r="{ref}"{style} t="inlineStr"><is><t{space}>{escaped}</t></is></c>'


def build_sheet_xml(
    template_sheet_xml: bytes,
    rows_jsonl: Path,
    row_count: int,
    target_max_col: int = TARGET_MAX_COL,
) -> bytes:
    before, header_row, style_by_col, after = split_sheet_template(template_sheet_xml)
    last_row = row_count + 1
    last_col = num_to_col(target_max_col)

    if b"<dimension" in before:
        before = re.sub(rb'<dimension ref="[^"]+"/>', f'<dimension ref="A1:{last_col}{last_row}"/>'.encode(), before, count=1)

    parts: List[bytes] = [before, header_row]
    with open(rows_jsonl, "r", encoding="utf-8") as f:
        for idx, line in enumerate(f, start=2):
            values = json.loads(line)
            cells = [cell_xml(idx, col_num, value, style_by_col) for col_num, value in enumerate(values, start=1)]
            row_xml = f'<row r="{idx}" spans="1:{target_max_col}">' + "".join(cells) + "</row>"
            parts.append(row_xml.encode("utf-8"))
    parts.append(after)
    return b"".join(parts)


def split_sheet_data(sheet_xml: bytes) -> Tuple[bytes, bytes, bytes]:
    start = sheet_xml.find(b"<sheetData>")
    end = sheet_xml.find(b"</sheetData>")
    if start == -1 or end == -1:
        raise ValueError("模板 sheet XML 中未找到 <sheetData>")
    before = sheet_xml[:start] + b"<sheetData>"
    inner = sheet_xml[start + len(b"<sheetData>"):end]
    after = sheet_xml[end:]
    return before, inner, after


def find_row_xml(sheet_data: bytes, row_num: int) -> Optional[bytes]:
    match = re.search(
        rb'<row\b[^>]*\br="' + str(row_num).encode("ascii") + rb'"[^>]*>.*?</row>',
        sheet_data,
        re.S,
    )
    return match.group(0) if match else None


def style_map_from_row(row_xml: Optional[bytes]) -> Dict[int, str]:
    styles: Dict[int, str] = {}
    if not row_xml:
        return styles
    for token in CELL_TOKEN_RE.finditer(row_xml):
        cell = token.group(0)
        col = cell_token_col(cell)
        style = S_ATTR_RE.search(cell[:cell.find(b">") + 1])
        if col and style:
            styles[col] = style.group(1).decode("ascii")
    return styles


def patch_sheet_range_metadata(
    content: bytes,
    start_col: int,
    end_col: int,
    header_row: int,
    last_row: int,
) -> bytes:
    start = num_to_col(start_col)
    end = num_to_col(end_col)
    ref = f"{start}{header_row}:{end}{last_row}".encode("ascii")
    if b"<dimension" in content:
        content = re.sub(rb'<dimension ref="[^"]+"/>', b'<dimension ref="' + ref + b'"/>', content, count=1)
    content = re.sub(
        rb'(<autoFilter\b[^>]*\bref=")[^"]+(")',
        rb'\g<1>' + ref + rb'\2',
        content,
        count=1,
    )
    return content


def build_filtered_data_sheet_xml(
    template_sheet_xml: bytes,
    rows_jsonl: Path,
    row_count: int,
    header_row_num: int,
    start_col: int,
    column_count: int,
) -> bytes:
    before, inner, after = split_sheet_data(template_sheet_xml)
    end_col = start_col + column_count - 1
    header_row = find_row_xml(inner, header_row_num)
    if not header_row:
        raise ValueError(f"模板 sheet 缺少表头行 r={header_row_num}")
    header_row = filter_row_cells(header_row, start_col, end_col)
    style_by_col = style_map_from_row(find_row_xml(inner, header_row_num + 1))

    parts: List[bytes] = [before, header_row]
    with open(rows_jsonl, "r", encoding="utf-8") as f:
        for row_num, line in enumerate(f, start=header_row_num + 1):
            values = json.loads(line)
            cells = [
                cell_xml(row_num, start_col + offset, value, style_by_col)
                for offset, value in enumerate(values[:column_count])
            ]
            row_xml = (
                f'<row r="{row_num}" spans="{start_col}:{end_col}">'
                + "".join(cells)
                + "</row>"
            )
            parts.append(row_xml.encode("utf-8"))
    parts.append(after)
    last_row = header_row_num + max(row_count, 1)
    return patch_sheet_range_metadata(
        b"".join(parts),
        start_col,
        end_col,
        header_row_num,
        last_row,
    )


def formula_cell_xml(
    row_num: int,
    col_num: int,
    cell: ProgressCell,
    style_by_col: Dict[int, str],
    formula: str,
) -> str:
    ref = f"{num_to_col(col_num)}{row_num}"
    style = f' s="{style_by_col[col_num]}"' if col_num in style_by_col else ""
    cell_type = f' t="{cell.cell_type}"' if cell.cell_type in {"str", "e", "b"} else ""
    parts = [f'<c r="{ref}"{style}{cell_type}><f>{escape(formula)}</f>']
    if cell.value is not None:
        value = "1" if cell.cell_type == "b" and cell.value is True else "0" if cell.cell_type == "b" else str(cell.value)
        parts.append(f"<v>{escape(value)}</v>")
    parts.append("</c>")
    return "".join(parts)


def build_progress_sheet_xml(
    template_sheet_xml: bytes,
    template_shared_strings: List[str],
    progress: Optional[ProgressRow],
    project_name: str,
    planning_start_col: int,
) -> bytes:
    before, inner, after = split_sheet_data(template_sheet_xml)
    header_row_num, progress_start_col = find_header_layout(
        template_sheet_xml,
        template_shared_strings,
        "项目名称",
        leading_columns=2,
        column_count=29,
    )
    if header_row_num < 2:
        raise ValueError("模板【项目进度】缺少两层表头")
    end_col = progress_start_col + 28
    header_rows = []
    for row_num in range(1, header_row_num + 1):
        row_xml = find_row_xml(inner, row_num)
        if row_xml:
            header_rows.append(filter_row_cells(row_xml, progress_start_col, end_col))

    style_source: Optional[bytes] = None
    for row_match in re.finditer(rb'<row\b.*?</row>', inner, re.S):
        row_xml = row_match.group(0)
        values = parse_needed_cells(row_xml, template_shared_strings, {progress_start_col + 2})
        if str(values.get(progress_start_col + 2) or "").strip() == project_name:
            style_source = row_xml
            break
    if style_source is None:
        style_source = find_row_xml(inner, header_row_num + 1)
    style_by_col = style_map_from_row(style_source)

    parts: List[bytes] = [before, *header_rows]
    last_row = header_row_num
    if progress is not None:
        target_row = header_row_num + 1
        progress_offset = progress_start_col - 1
        planning_offset = planning_start_col - 1
        progress_row_offset = target_row - progress.row_num
        cells = []
        for cell in progress.cells:
            target_col = cell.source_col + progress_offset
            if cell.formula:
                formula = translate_progress_formula(
                    cell.formula,
                    progress_offset,
                    planning_offset,
                    progress_row_offset,
                )
                cells.append(
                    formula_cell_xml(
                        target_row,
                        target_col,
                        cell,
                        style_by_col,
                        formula,
                    )
                )
            else:
                cells.append(
                    cell_xml(
                        target_row,
                        target_col,
                        cell.value,
                        style_by_col,
                    )
                )
        parts.append(
            (
                f'<row r="{target_row}" spans="{progress_start_col}:{end_col}">'
                + "".join(cells)
                + "</row>"
            ).encode("utf-8")
        )
        last_row = target_row
    parts.append(after)
    return patch_sheet_range_metadata(
        b"".join(parts),
        progress_start_col,
        end_col,
        1,
        last_row,
    )


def patch_calc_and_refresh(name: str, content: bytes) -> bytes:
    if name == "xl/workbook.xml":
        if b"<calcPr" in content:
            def repl(m):
                tag = m.group(0)
                tag = re.sub(rb'\s(calcMode|fullCalcOnLoad|forceFullCalc)="[^"]*"', b"", tag)
                if tag.endswith(b"/>"):
                    return tag[:-2] + b' calcMode="auto"/>'
                return tag[:-1] + b' calcMode="auto">'
            content = re.sub(rb'<calcPr\b[^>]*/?>', repl, content, count=1)
        else:
            content = content.replace(
                b"</workbook>",
                b'<calcPr calcMode="auto"/></workbook>',
            )
    elif name.startswith("xl/pivotCache/pivotCacheDefinition") and name.endswith(".xml"):
        def repl(m):
            tag = m.group(0)
            for attr in [b"refreshOnLoad", b"enableRefresh"]:
                tag = re.sub(rb'\s' + attr + rb'="[^"]*"', b"", tag)
            return tag[:-1] + b' refreshOnLoad="0" enableRefresh="1">'
        content = re.sub(rb'<pivotCacheDefinition\b[^>]*>', repl, content, count=1)
    return content


def patch_package_links(name: str, content: bytes) -> bytes:
    if name == "xl/workbook.xml":
        content = re.sub(
            rb'<externalReferences\b[^>]*>.*?</externalReferences>',
            b"",
            content,
            flags=re.S,
        )
    elif name == "xl/_rels/workbook.xml.rels":
        content = re.sub(
            rb'<Relationship\b[^>]*Type="[^"]*/externalLink"[^>]*/>',
            b"",
            content,
        )
        content = re.sub(
            rb'<Relationship\b[^>]*Type="[^"]*/calcChain"[^>]*/>',
            b"",
            content,
        )
    elif name == "[Content_Types].xml":
        content = re.sub(
            rb'<Override\b[^>]*PartName="/xl/externalLinks/[^"]+"[^>]*/>',
            b"",
            content,
        )
        content = re.sub(
            rb'<Override\b[^>]*PartName="/xl/calcChain.xml"[^>]*/>',
            b"",
            content,
        )
    return content


def parse_cell_range(ref: str) -> Tuple[int, int, int, int]:
    match = re.fullmatch(
        r"([A-Z]+)(\d+):([A-Z]+)(\d+)",
        ref,
    )
    if not match:
        raise ValueError(f"无效区域引用：{ref}")
    return (
        col_to_num(match.group(1)),
        int(match.group(2)),
        col_to_num(match.group(3)),
        int(match.group(4)),
    )


def collect_pivot_data_ranges(
    zf: zipfile.ZipFile,
    sheet_paths: Dict[str, str],
) -> Dict[str, List[Tuple[int, int, int, int]]]:
    ranges: Dict[str, List[Tuple[int, int, int, int]]] = {}
    names = set(zf.namelist())
    for sheet_path in sheet_paths.values():
        rels_path = posixpath.join(
            posixpath.dirname(sheet_path),
            "_rels",
            posixpath.basename(sheet_path) + ".rels",
        )
        if rels_path not in names:
            continue
        rels_root = ET.fromstring(zf.read(rels_path))
        for relationship in rels_root:
            if not relationship.attrib.get("Type", "").endswith("/pivotTable"):
                continue
            target = relationship.attrib.get("Target")
            if not target:
                continue
            if target.startswith("/"):
                pivot_path = target.lstrip("/")
            else:
                pivot_path = posixpath.normpath(
                    posixpath.join(posixpath.dirname(sheet_path), target)
                )
            if pivot_path not in names:
                continue
            pivot_root = ET.fromstring(zf.read(pivot_path))
            location = pivot_root.find(f"{{{NS_MAIN}}}location")
            if location is None or not location.attrib.get("ref"):
                continue
            start_col, start_row, end_col, end_row = parse_cell_range(
                location.attrib["ref"]
            )
            first_data_row = int(location.attrib.get("firstDataRow", "1"))
            data_start_row = start_row + first_data_row
            if data_start_row <= end_row:
                ranges.setdefault(sheet_path, []).append(
                    (start_col, data_start_row, end_col, end_row)
                )
    return ranges


def clear_pivot_result_cells(
    sheet_xml: bytes,
    ranges: Sequence[Tuple[int, int, int, int]],
) -> bytes:
    if not ranges:
        return sheet_xml

    def replace_row(row_match: re.Match) -> bytes:
        row_xml = row_match.group(0)
        row_number_match = ROWNUM_RE.search(row_xml[:200])
        if not row_number_match:
            return row_xml
        row_number = int(row_number_match.group(1))
        active = [
            item
            for item in ranges
            if item[1] <= row_number <= item[3]
        ]
        if not active:
            return row_xml

        def replace_cell(cell_match: re.Match) -> bytes:
            cell = cell_match.group(0)
            column = cell_token_col(cell)
            if any(start_col <= column <= end_col for start_col, _, end_col, _ in active):
                return b""
            return cell

        return CELL_TOKEN_RE.sub(replace_cell, row_xml)

    return re.sub(rb'<row\b.*?</row>', replace_row, sheet_xml, flags=re.S)


def clear_formula_cached_values(sheet_xml: bytes) -> bytes:
    def replace_cell(match: re.Match) -> bytes:
        cell = match.group(0)
        if b"<f" not in cell:
            return cell
        return re.sub(rb'<v>.*?</v>', b"", cell, flags=re.S)

    return CELL_TOKEN_RE.sub(replace_cell, sheet_xml)


SHARED_CELL_RE = re.compile(
    rb'(<c\b[^>]*\bt="s"[^>]*>.*?<v>)(\d+)(</v>.*?</c>)',
    re.S,
)


def compact_shared_strings(parts: Dict[str, bytes]) -> None:
    shared_xml = parts.get("xl/sharedStrings.xml")
    if shared_xml is None:
        return

    used: Set[int] = set()
    reference_count = 0
    worksheet_names = [
        name
        for name in parts
        if name.startswith("xl/worksheets/") and name.endswith(".xml")
    ]
    for name in worksheet_names:
        for match in SHARED_CELL_RE.finditer(parts[name]):
            used.add(int(match.group(2)))
            reference_count += 1

    si_items = re.findall(rb'<si\b[^>]*>.*?</si>', shared_xml, re.S)
    if not used:
        selected: List[bytes] = []
        index_map: Dict[int, int] = {}
    else:
        invalid = sorted(index for index in used if index >= len(si_items))
        if invalid:
            raise ValueError(f"sharedStrings 引用越界：{invalid[:5]}")
        selected = [si_items[index] for index in sorted(used)]
        index_map = {old: new for new, old in enumerate(sorted(used))}

    for name in worksheet_names:
        def replace(match: re.Match) -> bytes:
            old_index = int(match.group(2))
            return (
                match.group(1)
                + str(index_map[old_index]).encode("ascii")
                + match.group(3)
            )

        parts[name] = SHARED_CELL_RE.sub(replace, parts[name])

    open_tag = re.search(rb'<sst\b[^>]*>', shared_xml)
    if not open_tag:
        raise ValueError("sharedStrings.xml 缺少 <sst>")
    tag = open_tag.group(0)
    tag = re.sub(rb'\s(count|uniqueCount)="[^"]*"', b"", tag)
    tag = tag[:-1] + (
        f' count="{reference_count}" uniqueCount="{len(selected)}">'
    ).encode("ascii")
    parts["xl/sharedStrings.xml"] = (
        shared_xml[:open_tag.start()]
        + tag
        + b"".join(selected)
        + b"</sst>"
    )


def patch_defined_name_ranges(
    content: bytes,
    summary_count: int,
    planning_start_col: int,
    planning_count: int,
    note_start_col: int,
    note_count: int,
    progress_start_col: int,
    progress_last_row: int,
) -> bytes:
    if b"<definedNames" not in content:
        return content

    replacements = {
        SHEET_NAME: (
            "A",
            "AC",
            summary_count + 1,
        ),
        PLAN_SHEET_NAME: (
            num_to_col(planning_start_col),
            num_to_col(planning_start_col + 2),
            planning_count + 1,
        ),
        NOTE_SHEET_NAME: (
            num_to_col(note_start_col),
            num_to_col(note_start_col + 2),
            note_count + 1,
        ),
        PROGRESS_SHEET_NAME: (
            num_to_col(progress_start_col),
            num_to_col(progress_start_col + 28),
            max(progress_last_row, 2),
        ),
    }
    text = content.decode("utf-8")
    for sheet_name, (start_col, end_col, last_row) in replacements.items():
        pattern = (
            re.escape(sheet_name)
            + r"!\$[A-Z]+\$\d+:\$[A-Z]+\$\d+"
        )
        replacement = (
            f"{sheet_name}!${start_col}$1:${end_col}${last_row}"
        )
        text = re.sub(pattern, replacement, text)
    return text.encode("utf-8")


def patch_pivot_cache_project(
    data: bytes,
    project_name: str,
    summary_count: int,
) -> bytes:
    """替换 pivotCacheDefinition 中归属项目的缓存：只保留当前项目，删除其他所有项目。
    使用正则而非 ET，避免破坏原始 XML 声明格式导致 Excel 无法打开。"""
    text = data.decode("utf-8")
    text = re.sub(
        r'(<pivotCacheDefinition\b[^>]*\brecordCount=")\d+(")',
        r'\g<1>0\2',
        text,
        count=1,
    )
    summary_last_row = summary_count + 1
    text = re.sub(
        r'(<worksheetSource\b(?=[^>]*\bsheet="'
        + re.escape(SHEET_NAME)
        + r'")[^>]*\bref=")[^"]+(")',
        rf'\g<1>A1:AC{summary_last_row}\2',
        text,
        count=1,
    )

    # 找到第 4 个 <cacheField>...</cacheField> 块（归属项目）
    field_count = 0
    def replace_field(m: re.Match) -> str:
        nonlocal field_count
        field_count += 1
        if field_count != 4:
            return m.group(0)
        inner = m.group(0)

        # 1) 提取 <sharedItems>...</sharedItems> 内容
        si_match = re.search(r'(<sharedItems\b[^>]*>)(.*?)(</sharedItems>)', inner, re.S)
        if not si_match:
            return inner

        si_open = si_match.group(1)
        si_content = si_match.group(2)
        si_close = si_match.group(3)

        # 2) 找到第一个 <s v="..."/> 并替换为当前项目名
        first_s_match = re.search(r'<s\s+v="([^"]*)"', si_content)
        if first_s_match:
            old_val = first_s_match.group(1)
            si_content = si_content.replace(
                f'<s v="{old_val}"',
                f'<s v="{project_name.replace(chr(34), "&quot;")}"',
                1
            )

        # 3) 删除除第一个 <s> 之外的所有项目（包括 <m/> 和带 u="1" 的 <s>）
        # 保留第一个 <s v="当前项目"/>
        # 删除其余所有 <s .../> 和 <m .../>
        # 方法：找到第一个 </s> 或 /> 之后的位置，删除后面所有 <s> 和 <m>
        first_s_end = si_content.find('/>')
        if first_s_end != -1:
            first_s_end += 2
            before_rest = si_content[:first_s_end]
            after_rest = si_content[first_s_end:]
            # 删除 after_rest 中的所有 <s .../>、<m .../> 和 <e .../>
            after_rest = re.sub(r'\s*<s\s+[^>]*/?>', '', after_rest)
            after_rest = re.sub(r'\s*<m\s*/?>', '', after_rest)
            after_rest = re.sub(r'\s*<e\s+[^>]*/?>', '', after_rest)
            si_content = before_rest + after_rest

        # 4) 更新 count 为 1，移除 containsBlank
        si_open = re.sub(r'\s+count="\d+"', ' count="1"', si_open)
        si_open = re.sub(r'\s+containsBlank="[^"]*"', '', si_open)

        # 5) 替换回 inner
        new_si = si_open + si_content + si_close
        inner = inner[:si_match.start()] + new_si + inner[si_match.end():]

        return inner
    text = re.sub(r'<cacheField\b.*?</cacheField>', replace_field, text, flags=re.S)

    return text.encode("utf-8")


def patch_pivot_table_filter(data: bytes, project_name: str) -> bytes:
    """将透视表 field[3]（归属项目）筛选设为仅当前项目。
    使用字节级字符串分割精确定位第 4 个 pivotField，避免正则因自闭合标签导致计数错位。
    同时精简 items 列表，只保留 x=0（当前项目）和 default（汇总行），避免 Excel 刷新后索引错位。"""
    # 精确匹配 <pivotField 后面是空格或 >（排除 <pivotFields）
    pos = 0
    field_count = 0
    target_start = -1
    while True:
        idx = data.find(b'<pivotField', pos)
        if idx == -1:
            break
        # 确保后面不是 's'（排除 <pivotFields）
        next_char = data[idx + len(b'<pivotField'):idx + len(b'<pivotField') + 1]
        if next_char in (b' ', b'>', b'\t', b'\n', b'\r'):
            field_count += 1
            if field_count == 4:
                target_start = idx
                break
        pos = idx + 1

    if target_start == -1:
        return data

    # 找到该标签的结束位置。
    # 先尝试找 </pivotField>（带子元素的标签），再找 />（自闭合）。
    # 注意：不能直接用 data.find(b'/>')，因为 <items> 里的 <item/> 会干扰。
    end_tag = data.find(b'</pivotField>', target_start)
    if end_tag != -1:
        target_end = end_tag + len(b'</pivotField>')
    else:
        # 自闭合标签：确保 /> 紧跟在属性后面（前面没有 <）
        search_pos = target_start + len(b'<pivotField')
        while True:
            sc = data.find(b'/>', search_pos)
            if sc == -1:
                return data
            # 检查 sc 前面是否是 >（即这是标签的结束）
            # 自闭合格式：<pivotField ... />
            # 在 sc 之前应该能找到 > 吗？不，/> 就是结束。
            # 简单检查：sc 前面不是 item 或 / 的结束
            prev = data[max(0, sc-10):sc]
            if b'<item' not in prev and b'</' not in prev:
                target_end = sc + 2
                break
            search_pos = sc + 2
        if target_end == -1:
            return data

    field_data = data[target_start:target_end]

    # 1) 移除 multipleItemSelectionAllowed 属性
    field_data = re.sub(rb'\s+multipleItemSelectionAllowed="[^"]*"', b'', field_data)

    # 2) 精简 items：只保留 x=0（当前项目）和 t="default"（汇总行）
    # 找到 <items ...>...</items> 块
    items_start = field_data.find(b'<items')
    items_end = field_data.find(b'</items>')
    if items_start != -1 and items_end != -1:
        items_end += len(b'</items>')
        items_tag = field_data[items_start:items_end]

        # 提取 <items ...> 开头标签
        items_open_match = re.search(rb'(<items\b[^>]*>)', items_tag)
        if items_open_match:
            items_open = items_open_match.group(1)
            # 保留 x=0 和 t="default" 的 item
            kept = []
            for m in re.finditer(rb'<item\b[^>]*?/>', items_tag):
                item_tag = m.group(0)
                if b'x="0"' in item_tag or b't="default"' in item_tag:
                    kept.append(item_tag)
            # 重建 items 块
            new_items = items_open + b''.join(kept) + b'</items>'
            # 更新 count
            new_count = len(kept)
            new_items = re.sub(rb'count="\d+"', f'count="{new_count}"'.encode(), new_items, count=1)
            field_data = field_data[:items_start] + new_items + field_data[items_end:]

    return data[:target_start] + field_data + data[target_end:]


def patch_pivot_cache_records(data: bytes) -> bytes:
    """清空 pivotCacheRecords，强制 Excel 打开时从数据源重建缓存。"""
    data = re.sub(
        rb'(<pivotCacheRecords\b[^>]*\bcount=")\d+(")',
        rb'\g<1>0\2',
        data,
        count=1,
    )
    return re.sub(
        rb'(<pivotCacheRecords\b[^>]*>).*?(</pivotCacheRecords>)',
        rb'\1\2', data, count=1, flags=re.S)


def write_project_workbook(
    template_path: Path,
    output_path: Path,
    project_data: ProjectData,
    progress: Optional[ProgressRow],
    summary_target_max_col: int = TARGET_MAX_COL,
) -> None:
    template_sheet_paths = get_sheet_paths(template_path)
    required_sheets = {
        SHEET_NAME,
        PLAN_SHEET_NAME,
        PROGRESS_SHEET_NAME,
        NOTE_SHEET_NAME,
    }
    missing = sorted(required_sheets - set(template_sheet_paths))
    if missing:
        raise ValueError(f"模板缺少数据隔离所需 sheet：{'、'.join(missing)}")
    if project_data.planning_rows is None or project_data.note_rows is None:
        raise ValueError(f"项目【{project_data.project}】辅助数据尚未准备完成")

    template_shared_strings = load_shared_strings(template_path)
    with zipfile.ZipFile(template_path, "r") as zin:
        summary_path = template_sheet_paths[SHEET_NAME]
        planning_path = template_sheet_paths[PLAN_SHEET_NAME]
        progress_path = template_sheet_paths[PROGRESS_SHEET_NAME]
        note_path = template_sheet_paths[NOTE_SHEET_NAME]

        planning_template = zin.read(planning_path)
        planning_header_row, planning_start_col = find_header_layout(
            planning_template,
            template_shared_strings,
            "项目",
            leading_columns=0,
            column_count=3,
        )
        note_template = zin.read(note_path)
        note_header_row, note_start_col = find_header_layout(
            note_template,
            template_shared_strings,
            "ID",
            leading_columns=0,
            column_count=3,
        )
        progress_template = zin.read(progress_path)
        progress_header_row, progress_start_col = find_header_layout(
            progress_template,
            template_shared_strings,
            "项目名称",
            leading_columns=2,
            column_count=29,
        )
        pivot_data_ranges = collect_pivot_data_ranges(
            zin,
            template_sheet_paths,
        )
        replacements = {
            summary_path: build_sheet_xml(
                zin.read(summary_path),
                project_data.summary_rows,
                project_data.summary_count,
                summary_target_max_col,
            ),
            planning_path: build_filtered_data_sheet_xml(
                planning_template,
                project_data.planning_rows,
                project_data.planning_count,
                planning_header_row,
                planning_start_col,
                3,
            ),
            note_path: build_filtered_data_sheet_xml(
                note_template,
                project_data.note_rows,
                project_data.note_count,
                note_header_row,
                note_start_col,
                3,
            ),
            progress_path: build_progress_sheet_xml(
                progress_template,
                template_shared_strings,
                progress,
                project_data.project,
                planning_start_col,
            ),
        }

        prepared: Dict[str, bytes] = {}
        output_items: List[zipfile.ZipInfo] = []
        for item in zin.infolist():
            if item.filename.startswith("xl/externalLinks/"):
                continue
            if item.filename == "xl/calcChain.xml":
                continue

            data = replacements[item.filename] if item.filename in replacements else zin.read(item.filename)
            data = patch_package_links(item.filename, data)
            data = patch_calc_and_refresh(item.filename, data)
            if item.filename.startswith("xl/worksheets/") and item.filename.endswith(".xml"):
                data = clear_pivot_result_cells(
                    data,
                    pivot_data_ranges.get(item.filename, []),
                )
                data = clear_formula_cached_values(data)
            if item.filename == "xl/workbook.xml":
                data = patch_defined_name_ranges(
                    data,
                    project_data.summary_count,
                    planning_start_col,
                    project_data.planning_count,
                    note_start_col,
                    project_data.note_count,
                    progress_start_col,
                    progress_header_row + 1 if progress else progress_header_row,
                )
            if item.filename.startswith("xl/pivotCache/pivotCacheDefinition") and item.filename.endswith(".xml"):
                data = patch_pivot_cache_project(
                    data,
                    project_data.project,
                    project_data.summary_count,
                )
            elif item.filename.startswith("xl/pivotCache/pivotCacheRecords") and item.filename.endswith(".xml"):
                data = patch_pivot_cache_records(data)
            elif item.filename.startswith("xl/pivotTables/pivotTable") and item.filename.endswith(".xml"):
                data = patch_pivot_table_filter(data, project_data.project)
            prepared[item.filename] = data
            output_items.append(item)

        compact_shared_strings(prepared)
        with zipfile.ZipFile(
            output_path,
            "w",
            compression=zipfile.ZIP_DEFLATED,
            compresslevel=6,
        ) as zout:
            for item in output_items:
                zout.writestr(item, prepared[item.filename])


def update_manifest_after_generation(output_dir: Path, generated: Dict[str, str]) -> None:
    manifest_path = output_dir / "项目拆分清单.csv"
    if not manifest_path.exists():
        return
    rows: List[List[str]] = []
    with open(manifest_path, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.reader(f)
        header = next(reader, None)
        if not header:
            return
        for row in reader:
            if not row:
                continue
            while len(row) < 4:
                row.append("")
            project = row[0]
            if project in generated:
                row[1] = "已生成"
                row[3] = generated[project]
            rows.append(row)
    with open(manifest_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["项目名", "状态", "行数", "输出文件"])
        writer.writerows(rows)


def finalize_workbooks_with_excel(
    workbook_paths: Sequence[Path],
    skip: bool = False,
) -> bool:
    """On Windows, refresh and save generated files through installed Excel."""
    if skip or not workbook_paths:
        return False
    if sys.platform != "win32":
        print("非 Windows 环境：跳过 Microsoft Excel 自动刷新保存。")
        return False

    script_path = Path(__file__).with_name("refresh_xlsx_with_excel.ps1")
    if not script_path.exists():
        raise FileNotFoundError(f"缺少 Excel 自动刷新脚本：{script_path}")

    list_path: Optional[Path] = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            encoding="utf-8-sig",
            newline="\n",
            suffix=".txt",
            prefix="xhs_excel_refresh_",
            delete=False,
        ) as path_list:
            list_path = Path(path_list.name)
            for workbook_path in workbook_paths:
                path_list.write(str(workbook_path.resolve()) + "\n")

        print(
            f"正在调用本机 Microsoft Excel 刷新并保存 "
            f"{len(workbook_paths)} 个文件..."
        )
        result = subprocess.run(
            [
                "powershell.exe",
                "-NoProfile",
                "-NonInteractive",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                str(script_path),
                "-PathListFile",
                str(list_path),
            ],
            check=False,
        )
        if result.returncode != 0:
            raise RuntimeError(
                "Microsoft Excel 自动刷新保存失败。"
                "请勿直接发送当前文件，先查看上方 PowerShell/Excel 错误日志。"
            )
        print("Microsoft Excel 自动刷新保存完成。")
        return True
    except FileNotFoundError as exc:
        if exc.filename == "powershell.exe":
            raise RuntimeError(
                "Windows 未找到 powershell.exe，无法调用 Microsoft Excel 自动刷新。"
            ) from exc
        raise
    finally:
        if list_path is not None:
            list_path.unlink(missing_ok=True)


from usage_reporter import create_usage_reporter


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=f"按项目批量拆分小红书广告日报 Excel {VERSION}")
    parser.add_argument("--source", required=True, help="大日报全量 Excel 文件路径")
    parser.add_argument("--template", required=True, help="小日报模板 Excel 文件路径")
    parser.add_argument("--output-dir", default="拆分结果", help="输出目录")
    parser.add_argument("--only-project", default=None, help="只导出指定项目，用于测试，需与 D 列【归属项目】完全一致")
    parser.add_argument("--project-file", default=None, help="有效项目清单 XLSX/CSV/TXT；XLSX 默认读取【有效项目清单】sheet，支持列名：项目名/项目名称/归属项目，可选列：是否有效/状态")
    parser.add_argument("--project-sheet", default=None, help="当 --project-file 为 xlsx/xlsm 时，指定项目清单所在 sheet；默认优先读取【有效项目清单】，否则读取第一个 sheet")
    parser.add_argument("--dry-run", action="store_true", help="只扫描并输出项目清单，不生成 Excel")
    parser.add_argument("--fail-on-missing", action="store_true", help="项目清单中存在未匹配项目时，返回非 0 状态码，便于自动化拦截")
    parser.add_argument(
        "--skip-excel-finalize",
        action="store_true",
        help="Windows 下跳过 Microsoft Excel 自动刷新保存，仅用于故障排查",
    )
    return parser.parse_args()


def _main_impl(stats: Optional[dict] = None) -> None:
    args = parse_args()
    if stats is not None:
        stats["dry_run"] = args.dry_run
        stats["source_file"] = Path(args.source).name
        stats["template_file"] = Path(args.template).name
    source_path = Path(args.source).expanduser().resolve()
    template_path = Path(args.template).expanduser().resolve()
    output_dir = Path(args.output_dir).expanduser().resolve()

    if not source_path.exists():
        raise FileNotFoundError(source_path)
    if not template_path.exists():
        raise FileNotFoundError(template_path)

    project_file = Path(args.project_file).expanduser().resolve() if args.project_file else None
    if project_file and not project_file.exists():
        raise FileNotFoundError(project_file)

    project_filter = build_project_filter(project_file, args.only_project, args.project_sheet)
    if project_filter is not None and not project_filter.projects:
        raise ValueError("项目清单为空：请检查 --project-file 内容，至少保留一条有效项目名。")

    required_source_sheets = {
        SHEET_NAME,
        PLAN_SHEET_NAME,
        PROGRESS_SHEET_NAME,
        NOTE_SHEET_NAME,
    }
    source_sheets = set(get_sheet_paths(source_path))
    missing_source_sheets = sorted(required_source_sheets - source_sheets)
    if missing_source_sheets:
        raise ValueError(
            "大日报缺少数据隔离所需 sheet："
            + "、".join(missing_source_sheets)
        )

    required_template_sheets = required_source_sheets
    template_sheets = set(get_sheet_paths(template_path))
    missing_template_sheets = sorted(required_template_sheets - template_sheets)
    if missing_template_sheets:
        raise ValueError(
            "小日报模板缺少数据隔离所需 sheet："
            + "、".join(missing_template_sheets)
        )

    output_dir.mkdir(parents=True, exist_ok=True)

    if args.dry_run:
        with resilient_temp_directory(
            prefix="xhs_split_check_",
            parent=output_dir.parent,
        ) as tmp:
            staging_output = tmp / "reports"
            staging_output.mkdir()
            projects = scan_project_counts(
                source_path,
                project_filter,
                staging_output,
            )
            missing_count = 0
            if project_filter:
                matched_names = {name for name, _ in projects}
                missing_count = len(
                    [p for p in project_filter.ordered if p not in matched_names]
                )
            publish_split_outputs(
                staging_output,
                output_dir,
                include_workbooks=False,
            )
            if stats is not None:
                stats["item_count"] = len(projects)
                stats["fail_count"] = missing_count
            print(f"扫描完成：共匹配 {len(projects)} 个项目。")
            print(f"项目清单：{output_dir / '项目拆分清单.csv'}")
            if missing_count:
                print(
                    f"注意：有效项目清单中有 {missing_count} 个项目未在大日报中匹配到，"
                    f"详见：{output_dir / '未匹配项目.csv'}"
                )
                if args.fail_on_missing:
                    sys.exit(2)
            if project_filter and project_filter.duplicates:
                print(
                    f"注意：项目清单中有 {len(project_filter.duplicates)} 条重复项目，"
                    f"详见：{output_dir / '重复项目.csv'}"
                )
        return

    summary_layout = build_summary_layout(source_path, template_path)
    if stats is not None:
        stats["dropped_columns"] = summary_layout.dropped_source_names
        stats["missing_columns"] = summary_layout.missing_template_names
    for name in summary_layout.dropped_source_names:
        print(f"提示：大日报【汇总数据源】列【{name}】在模板中不存在，已忽略。")
    for name in summary_layout.missing_template_names:
        print(f"提示：模板列【{name}】在大日报中不存在，该列输出为空。")
    if summary_layout.note_col is None:
        print("提示：大日报【汇总数据源】表头中找不到【笔记id】列，笔记对照将为空。")

    with resilient_temp_directory(
        prefix="xhs_split_",
        parent=output_dir.parent,
    ) as tmp:
        tmp_dir = tmp
        staging_output = tmp_dir / "output"
        staging_output.mkdir()
        projects = write_project_temp_files(
            source_path,
            project_filter,
            tmp_dir,
            staging_output,
            summary_layout,
        )

        if not projects:
            publish_split_outputs(
                staging_output,
                output_dir,
                include_workbooks=False,
            )
            print("没有匹配到需要导出的项目。")
            print(f"请检查项目名是否与【归属项目】列完全一致。清单已输出：{output_dir / '项目拆分清单.csv'}")
            sys.exit(2)

        matched_names = {item.project for item in projects}
        missing_count = len([p for p in project_filter.ordered if p not in matched_names]) if project_filter else 0
        if stats is not None:
            stats["item_count"] = len(projects)
            stats["fail_count"] = missing_count
        print(f"扫描完成：共匹配 {len(projects)} 个项目，清单：{output_dir / '项目拆分清单.csv'}")
        if missing_count:
            print(f"注意：有效项目清单中有 {missing_count} 个项目未在大日报中匹配到，详见：{output_dir / '未匹配项目.csv'}")
            if args.fail_on_missing:
                publish_split_outputs(
                    staging_output,
                    output_dir,
                    include_workbooks=False,
                )
                print("已开启 --fail-on-missing，因此不继续生成文件。")
                sys.exit(2)
        if project_filter and project_filter.duplicates:
            print(f"注意：项目清单中有 {len(project_filter.duplicates)} 条重复项目，详见：{output_dir / '重复项目.csv'}")

        populate_planning_temp_files(source_path, projects, tmp_dir)
        populate_note_temp_files(source_path, projects, tmp_dir)
        progress_rows = read_project_progress_rows(
            source_path,
            {item.project for item in projects},
        )

        used_names: Set[str] = set()
        generated: Dict[str, str] = {}
        generated_paths: List[Path] = []
        for index, item in enumerate(projects, start=1):
            output_path = unique_output_path(
                staging_output,
                item.project,
                used_names,
            )
            progress = progress_rows.get(item.project)
            write_project_workbook(
                template_path,
                output_path,
                item,
                progress,
                summary_layout.target_max_col,
            )
            generated[item.project] = output_path.name
            generated_paths.append(output_path)
            progress_status = "1 行" if progress else "未匹配"
            print(
                f"[{index}/{len(projects)}] {item.project} -> {output_path.name}，"
                f"汇总 {item.summary_count} 行，规划 {item.planning_count} 行，"
                f"笔记 {item.note_count} 行，项目进度 {progress_status}"
            )
        excel_finalized = finalize_workbooks_with_excel(
            generated_paths,
            skip=args.skip_excel_finalize,
        )
        update_manifest_after_generation(staging_output, generated)
        publish_split_outputs(
            staging_output,
            output_dir,
            include_workbooks=True,
        )
        if stats is not None:
            stats["success_count"] = len(generated)
            stats["excel_finalized"] = excel_finalized

    print("完成。")
    print(f"输出目录：{output_dir}")
    print(f"项目清单：{output_dir / '项目拆分清单.csv'}")
    if excel_finalized:
        print("输出文件已由本机 Microsoft Excel 刷新并保存，可直接发送。")
    else:
        print("打开输出文件后，请使用 数据 -> 全部刷新，或右键透视表选择【刷新】。")


def _report_split_finish(reporter, task_id: str, started: float, stats: dict, status: str, error: Optional[str]) -> None:
    extra = {
        "source_file": stats.get("source_file"),
        "template_file": stats.get("template_file"),
        "dry_run": stats.get("dry_run"),
        "excel_finalized": stats.get("excel_finalized"),
        "dropped_columns": stats.get("dropped_columns"),
        "missing_columns": stats.get("missing_columns"),
    }
    if error:
        extra["error"] = error
    reporter.send_event(
        tool_code="split",
        action="task_finish",
        task_id=task_id,
        item_count=stats.get("item_count"),
        success_count=stats.get("success_count"),
        fail_count=stats.get("fail_count"),
        duration_ms=int((time.monotonic() - started) * 1000),
        status=status,
        extra={k: v for k, v in extra.items() if v not in (None, [], {})},
    )


def main() -> None:
    reporter = create_usage_reporter()
    task_id = f"split-{int(time.time())}-{reporter.session_id[:8]}"
    started = time.monotonic()
    stats: dict = {}
    reporter.send_event(
        tool_code="split",
        action="task_start",
        task_id=task_id,
        status="started",
    )
    try:
        _main_impl(stats)
    except SystemExit as exc:
        code = exc.code if isinstance(exc.code, int) else 1
        _report_split_finish(
            reporter, task_id, started, stats,
            "failed" if code else "success",
            f"exit code {code}" if code else None,
        )
        raise
    except Exception as exc:
        _report_split_finish(
            reporter, task_id, started, stats,
            "failed", f"{type(exc).__name__}: {exc}",
        )
        raise
    _report_split_finish(reporter, task_id, started, stats, "success", None)


if __name__ == "__main__":
    main()
