#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
小红书广告日报批量拆分脚本 v6

核心逻辑：
1. 从大日报【汇总数据源】按 D 列【归属项目】筛选数据；
2. 使用小日报 Excel 作为模板，只替换模板中的【汇总数据源】sheet；
3. 其他 sheet、公式、透视表、样式、文件结构尽量保留；
4. 推荐使用 --project-file 维护有效项目清单，只输出清单里的有效项目；
5. 支持用 .xlsx 维护有效项目清单；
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
import re
import shutil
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
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence, Set, Tuple
from xml.sax.saxutils import escape

VERSION = "v6"
SHEET_NAME = "汇总数据源"

# 大日报与小日报模板【汇总数据源】列结构一致（A-AO，共 41 列），1:1 直接复制。
SOURCE_TO_TARGET = list(zip(range(1, 42), range(1, 42)))
NEEDED_SOURCE_COLS: Set[int] = set(range(1, 42))
TARGET_MAX_COL = 41
PROJECT_COL = 4
PLAN_COL = 9
PROJECT_PARSE_COLS = {PROJECT_COL, PLAN_COL}

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

CELL_RE = re.compile(rb'<c\b([^>]*)\br="([A-Z]+)([0-9]+)"([^>]*)>(.*?)</c>', re.S)
V_RE = re.compile(rb'<v>(.*?)</v>', re.S)
INLINE_T_RE = re.compile(rb'<is>.*?<t[^>]*>(.*?)</t>.*?</is>', re.S)
S_ATTR_RE = re.compile(rb'\bs="([0-9]+)"')
ROWNUM_RE = re.compile(rb'\br="([0-9]+)"')

FALSE_STATUS = {"否", "无效", "停用", "不启用", "禁用", "false", "0", "no", "n", "inactive", "disabled"}
PROJECT_HEADER_CANDIDATES = {"项目名", "项目名称", "归属项目", "project", "project_name", "name"}
STATUS_HEADER_CANDIDATES = {"是否有效", "有效", "状态", "启用", "是否启用", "active", "enabled", "status"}


@dataclass
class ProjectFilter:
    projects: Set[str]
    ordered: List[str]
    duplicates: List[str]
    source_file: Optional[Path] = None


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
        cell_end = row_xml.find(b"</c>", tag_end)
        if cell_end == -1:
            break

        if col in needed_cols:
            values[col] = decode_cell_value(attrs, row_xml[tag_end + 1:cell_end], shared_strings)
        pos = cell_end + 4
    return values


def project_from_values(values_by_col: Dict[int, object]) -> str:
    project = values_by_col.get(PROJECT_COL)
    if project is not None and str(project).strip():
        return str(project).strip()
    plan = values_by_col.get(PLAN_COL)
    if plan is not None and str(plan).strip():
        return str(plan).split("-")[0].strip()
    return "未识别项目"


def map_source_to_target(values_by_col: Dict[int, object]) -> List[object]:
    row = [None] * TARGET_MAX_COL
    for src_col, tgt_col in SOURCE_TO_TARGET:
        row[tgt_col - 1] = values_by_col.get(src_col)
    return row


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


def ordered_projects_from_counts(counts: Dict[str, int], project_filter: Optional[ProjectFilter]) -> List[str]:
    if project_filter is not None:
        return [project for project in project_filter.ordered if project in counts]
    return sorted(counts, key=lambda p: (-counts[p], p))


def scan_project_counts(source_path: Path, project_filter: Optional[ProjectFilter], output_dir: Path) -> List[Tuple[str, int]]:
    shared_strings = load_shared_strings(source_path)
    sheet_path = get_sheet_path(source_path, SHEET_NAME)
    filter_set = project_filter.projects if project_filter else None
    counts: Dict[str, int] = {}
    scanned = 0
    t0 = time.time()
    with zipfile.ZipFile(source_path) as zf:
        for row_xml in iter_sheet_rows_from_zip(zf, sheet_path):
            rn = ROWNUM_RE.search(row_xml[:120])
            if not rn or int(rn.group(1)) == 1:
                continue
            scanned += 1
            project_values = parse_needed_cells(row_xml, shared_strings, PROJECT_PARSE_COLS)
            project = project_from_values(project_values)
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


def write_project_temp_files(source_path: Path, project_filter: Optional[ProjectFilter], temp_dir: Path, output_dir: Path) -> List[Tuple[str, Path, int]]:
    shared_strings = load_shared_strings(source_path)
    sheet_path = get_sheet_path(source_path, SHEET_NAME)
    filter_set = project_filter.projects if project_filter else None

    handles: Dict[str, object] = {}
    project_to_file: Dict[str, Path] = {}
    counts: Dict[str, int] = {}
    scanned = 0
    t0 = time.time()

    try:
        with zipfile.ZipFile(source_path) as zf:
            for row_xml in iter_sheet_rows_from_zip(zf, sheet_path):
                rn = ROWNUM_RE.search(row_xml[:120])
                if not rn or int(rn.group(1)) == 1:
                    continue
                scanned += 1

                project_values = parse_needed_cells(row_xml, shared_strings, PROJECT_PARSE_COLS)
                project = project_from_values(project_values)
                if filter_set is not None and project not in filter_set:
                    if scanned % 100000 == 0:
                        print(f"已扫描 {scanned} 行，用时 {time.time() - t0:.1f}s", file=sys.stderr, flush=True)
                    continue

                values_by_col = parse_needed_cells(row_xml, shared_strings, NEEDED_SOURCE_COLS)
                mapped_row = map_source_to_target(values_by_col)

                if project not in project_to_file:
                    digest = hashlib.sha1(project.encode("utf-8")).hexdigest()[:12]
                    project_to_file[project] = temp_dir / f"{digest}.jsonl"
                    handles[project] = open(project_to_file[project], "a", encoding="utf-8")
                    counts[project] = 0
                handles[project].write(json.dumps(mapped_row, ensure_ascii=False, separators=(",", ":")) + "\n")
                counts[project] += 1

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

    return [(project, project_to_file[project], counts[project]) for project in ordered]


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


def build_sheet_xml(template_sheet_xml: bytes, rows_jsonl: Path, row_count: int) -> bytes:
    before, header_row, style_by_col, after = split_sheet_template(template_sheet_xml)
    last_row = row_count + 1
    last_col = num_to_col(TARGET_MAX_COL)

    if b"<dimension" in before:
        before = re.sub(rb'<dimension ref="[^"]+"/>', f'<dimension ref="A1:{last_col}{last_row}"/>'.encode(), before, count=1)

    parts: List[bytes] = [before, header_row]
    with open(rows_jsonl, "r", encoding="utf-8") as f:
        for idx, line in enumerate(f, start=2):
            values = json.loads(line)
            cells = [cell_xml(idx, col_num, value, style_by_col) for col_num, value in enumerate(values, start=1)]
            row_xml = f'<row r="{idx}" spans="1:{TARGET_MAX_COL}">' + "".join(cells) + "</row>"
            parts.append(row_xml.encode("utf-8"))
    parts.append(after)
    return b"".join(parts)


def patch_calc_and_refresh(name: str, content: bytes) -> bytes:
    if name == "xl/workbook.xml":
        if b"<calcPr" in content:
            def repl(m):
                tag = m.group(0)
                tag = re.sub(rb'\s(calcMode|fullCalcOnLoad|forceFullCalc)="[^"]*"', b"", tag)
                if tag.endswith(b"/>"):
                    return tag[:-2] + b' calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1"/>'
                return tag[:-1] + b' calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1">'
            content = re.sub(rb'<calcPr\b[^>]*/?>', repl, content, count=1)
        else:
            content = content.replace(b"</workbook>", b'<calcPr calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1"/></workbook>')
    elif name.startswith("xl/pivotCache/pivotCacheDefinition") and name.endswith(".xml"):
        def repl(m):
            tag = m.group(0)
            for attr in [b"refreshOnLoad", b"enableRefresh"]:
                tag = re.sub(rb'\s' + attr + rb'="[^"]*"', b"", tag)
            return tag[:-1] + b' refreshOnLoad="1" enableRefresh="1">'
        content = re.sub(rb'<pivotCacheDefinition\b[^>]*>', repl, content, count=1)
    return content


def patch_pivot_cache_project(data: bytes, project_name: str) -> bytes:
    """替换 pivotCacheDefinition 中归属项目的缓存：只保留当前项目，删除其他所有项目。
    使用正则而非 ET，避免破坏原始 XML 声明格式导致 Excel 无法打开。"""
    text = data.decode("utf-8")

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
    return re.sub(
        rb'(<pivotCacheRecords\b[^>]*>).*?(</pivotCacheRecords>)',
        rb'\1\2', data, count=1, flags=re.S)


def write_project_workbook(template_path: Path, template_sheet_path: str, output_path: Path, rows_jsonl: Path, row_count: int, project_name: str = "") -> None:
    with zipfile.ZipFile(template_path, "r") as zin, zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zout:
        template_sheet_xml = read_xml_text_from_zip(zin, template_sheet_path)
        new_sheet_xml = build_sheet_xml(template_sheet_xml, rows_jsonl, row_count)
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == template_sheet_path:
                data = new_sheet_xml
            else:
                data = patch_calc_and_refresh(item.filename, data)
                if project_name:
                    if item.filename.startswith("xl/pivotCache/pivotCacheDefinition") and item.filename.endswith(".xml"):
                        data = patch_pivot_cache_project(data, project_name)
                    elif item.filename.startswith("xl/pivotCache/pivotCacheRecords") and item.filename.endswith(".xml"):
                        data = patch_pivot_cache_records(data)
                    elif item.filename.startswith("xl/pivotTables/pivotTable") and item.filename.endswith(".xml"):
                        data = patch_pivot_table_filter(data, project_name)
            zout.writestr(item, data)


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
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    source_path = Path(args.source).expanduser().resolve()
    template_path = Path(args.template).expanduser().resolve()
    output_dir = Path(args.output_dir).expanduser().resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    # 清理旧的拆分产物，避免输出目录堆积
    for f in output_dir.glob("*.xlsx"):
        f.unlink()
    for csv_name in ["项目拆分清单.csv", "未匹配项目.csv", "重复项目.csv"]:
        csv_path = output_dir / csv_name
        if csv_path.exists():
            csv_path.unlink()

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

    template_sheet_path = get_sheet_path(template_path, SHEET_NAME)

    if args.dry_run:
        projects = scan_project_counts(source_path, project_filter, output_dir)
        missing_count = 0
        if project_filter:
            missing_count = len([p for p in project_filter.ordered if p not in {name for name, _ in projects}])
        print(f"扫描完成：共匹配 {len(projects)} 个项目。")
        print(f"项目清单：{output_dir / '项目拆分清单.csv'}")
        if missing_count:
            print(f"注意：有效项目清单中有 {missing_count} 个项目未在大日报中匹配到，详见：{output_dir / '未匹配项目.csv'}")
            if args.fail_on_missing:
                sys.exit(2)
        if project_filter and project_filter.duplicates:
            print(f"注意：项目清单中有 {len(project_filter.duplicates)} 条重复项目，详见：{output_dir / '重复项目.csv'}")
        return

    with tempfile.TemporaryDirectory(prefix="xhs_split_") as tmp:
        tmp_dir = Path(tmp)
        projects = write_project_temp_files(source_path, project_filter, tmp_dir, output_dir)

        if not projects:
            print("没有匹配到需要导出的项目。")
            print(f"请检查项目名是否与 D 列【归属项目】完全一致。清单已输出：{output_dir / '项目拆分清单.csv'}")
            if args.fail_on_missing:
                sys.exit(2)
            return

        matched_names = {p for p, _, _ in projects}
        missing_count = len([p for p in project_filter.ordered if p not in matched_names]) if project_filter else 0
        print(f"扫描完成：共匹配 {len(projects)} 个项目，清单：{output_dir / '项目拆分清单.csv'}")
        if missing_count:
            print(f"注意：有效项目清单中有 {missing_count} 个项目未在大日报中匹配到，详见：{output_dir / '未匹配项目.csv'}")
            if args.fail_on_missing:
                print("已开启 --fail-on-missing，因此不继续生成文件。")
                sys.exit(2)
        if project_filter and project_filter.duplicates:
            print(f"注意：项目清单中有 {len(project_filter.duplicates)} 条重复项目，详见：{output_dir / '重复项目.csv'}")

        used_names: Set[str] = set()
        generated: Dict[str, str] = {}
        for index, (project, rows_file, count) in enumerate(projects, start=1):
            output_path = unique_output_path(output_dir, project, used_names)
            write_project_workbook(template_path, template_sheet_path, output_path, rows_file, count, project)
            generated[project] = output_path.name
            print(f"[{index}/{len(projects)}] {project} -> {output_path.name}，{count} 行")
        update_manifest_after_generation(output_dir, generated)

    print("完成。")
    print(f"输出目录：{output_dir}")
    print(f"项目清单：{output_dir / '项目拆分清单.csv'}")
    print("打开输出文件后，如 Excel 未自动刷新，请使用 数据 -> 全部刷新，或右键透视表选择【刷新】。")


if __name__ == "__main__":
    main()
