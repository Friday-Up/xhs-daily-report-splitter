#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
小红书广告日报批量发送邮件脚本

与 split_xhs_daily_reports_v6.py 配合使用：
读取邮件配置表，自动匹配拆分结果中的项目日报附件，批量发送邮件。

依赖：Python 3.9+，仅使用标准库，无需 pandas/openpyxl。

示例（先预检）：
python send_xhs_daily_emails.py --config docs/邮件配置表.xlsx --output-dir 拆分结果 --dry-run

示例（正式发送）：
python send_xhs_daily_emails.py --config docs/邮件配置表.xlsx --output-dir 拆分结果

环境变量（推荐，避免密码入命令行历史）：
XHS_MAIL_HOST=smtp.ssjxgroup.com
XHS_MAIL_PORT=25
XHS_MAIL_USER=DataExtraction@seif.com
XHS_MAIL_PASS=your_password
XHS_MAIL_SENDER=DataExtraction@ssjxgroup.com
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import os
import re
import smtplib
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

from dataclasses import dataclass
from datetime import date, datetime, timedelta
from email import encoders
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.utils import encode_rfc2231
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple
from xml.etree import ElementTree as ET

VERSION = "v1"

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

PROJECT_HEADER_CANDIDATES = {"项目名", "项目名称", "归属项目", "project", "project_name"}
RECIPIENT_HEADER_CANDIDATES = {"收件人邮箱", "收件人", "to", "recipient", "recipients"}
CC_HEADER_CANDIDATES = {"抄送人邮箱", "抄送人", "cc"}
SUBJECT_HEADER_CANDIDATES = {"邮件标题", "标题", "subject"}
BODY_HEADER_CANDIDATES = {"邮件正文", "正文", "body", "content"}
SEND_FLAG_HEADER_CANDIDATES = {"是否发送", "发送", "send", "enabled", "是否启用"}

FALSE_STATUS = {"否", "不", "不发送", "无效", "停用", "不启用", "禁用", "false", "0", "no", "n", "inactive", "disabled"}

DEFAULT_SUBJECT_TEMPLATE = "助推日报-{项目名}-小红书-京东-京汇达-{日期}"
DEFAULT_BODY_TEMPLATE = "Dear，附件内容为[{项目名}]日报数据，请查收。"

DATE_FORMAT = "%Y/%m/%d"

# ---- 正文附表（BY项目 透视表）----
PIVOT_SHEET_NAME = "BY项目"
PIVOT_FIRST_HEADER = "项目"
PIVOT_LAST_HEADER = "综合得分"
PIVOT_FILTER_LABEL = "归属项目"
PIVOT_TOTAL_LABEL = "总计"
PIVOT_BLANK_LABELS = {"(空白)", "(blank)"}
# 透视缓存未刷新时，缓存数据属于其他项目，绝不能用于正文附表
PERCENT_HEADERS = {"ctr", "互动率", "按钮点击率", "点击到达率", "转化率", "穿透率"}
INTEGER_HEADERS = {"阅读量", "展现量", "点击量", "互动量", "app打开量", "综合得分"}
DATE_SERIAL_MIN = 30000  # 1982 年以后，排除普通数值误判为日期
DATE_SERIAL_MAX = 80000
EXCEL_EPOCH = date(1899, 12, 30)


class EmailSendError(Exception):
    pass


@dataclass
class MailConfig:
    project: str
    recipients: List[str]
    cc: List[str]
    subject_template: str
    body_template: str
    enabled: bool


def safe_filename(name: str, max_len: int = 90) -> str:
    """将任意项目名转换为安全的文件名字符串（与拆分脚本保持一致）。"""
    cleaned = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", str(name)).strip()
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .") or "未命名项目"
    if len(cleaned) <= max_len:
        return cleaned
    digest = hashlib.sha1(cleaned.encode("utf-8")).hexdigest()[:8]
    return cleaned[: max_len - 9] + "_" + digest


def parse_email_list(raw: str) -> List[str]:
    """按常见分隔符拆分邮箱列表，过滤空值。"""
    if not raw:
        return []
    parts = re.split(r"[,;\n\r]+", raw)
    result: List[str] = []
    seen = set()
    for part in parts:
        email = part.strip()
        key = email.lower()
        if email and "@" in email and key not in seen:
            seen.add(key)
            result.append(email)
    return result


def is_false_value(raw: str) -> bool:
    return raw.strip().lower() in FALSE_STATUS


def col_to_num(col: str) -> int:
    n = 0
    for ch in col.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def num_to_col(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def html_escape(text: str) -> str:
    """简单的 XML 文本转义。"""
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def load_shared_strings(zf: zipfile.ZipFile) -> List[str]:
    """读取 xlsx 的共享字符串表。"""
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    tree = ET.parse(zf.open("xl/sharedStrings.xml"))
    return [
        "".join(t.text or "" for t in si.iter(f"{{{NS_MAIN}}}t"))
        for si in tree.iter(f"{{{NS_MAIN}}}si")
    ]


def cell_text(cell: ET.Element, shared_strings: List[str]) -> str:
    """从 <c> 单元格元素中提取文本值。"""
    t = cell.attrib.get("t")
    v = cell.find(f"{{{NS_MAIN}}}v")
    if v is None:
        is_elem = cell.find(f"{{{NS_MAIN}}}is")
        if is_elem is not None:
            return "".join(t.text or "" for t in is_elem.iter(f"{{{NS_MAIN}}}t"))
        return ""
    text = v.text or ""
    if t == "s":
        try:
            return shared_strings[int(text)]
        except (IndexError, ValueError):
            return text
    return text


def read_xlsx_rows(path: Path, sheet_name: Optional[str] = None) -> List[Dict[int, str]]:
    """读取 xlsx 指定 sheet（默认第一个），返回每行单元格的字典 {列索引: 文本}。"""
    rows: List[Dict[int, str]] = []
    with zipfile.ZipFile(path, "r") as zf:
        shared_strings = load_shared_strings(zf)

        workbook = ET.parse(zf.open("xl/workbook.xml"))
        rels = ET.parse(zf.open("xl/_rels/workbook.xml.rels"))
        rid_to_target = {
            rel.attrib.get("Id"): rel.attrib.get("Target")
            for rel in rels.iter()
            if rel.attrib.get("Id") and rel.attrib.get("Target")
        }
        target_rid = None
        for sheet in workbook.iter(f"{{{NS_MAIN}}}sheet"):
            if sheet_name is not None and sheet.attrib.get("name") != sheet_name:
                continue
            target_rid = sheet.attrib.get(f"{{{NS_REL}}}id")
            if target_rid:
                break
        if not target_rid:
            return rows
        target = rid_to_target.get(target_rid, "")
        sheet_path = target.lstrip("/")
        if sheet_path.startswith("xl/"):
            pass
        elif sheet_path:
            sheet_path = "xl/" + sheet_path
        else:
            return rows
        if sheet_path not in zf.namelist():
            return rows

        tree = ET.parse(zf.open(sheet_path))
        for row in tree.iter(f"{{{NS_MAIN}}}row"):
            cells: Dict[int, str] = {}
            for c in row.iter(f"{{{NS_MAIN}}}c"):
                r = c.attrib.get("r", "")
                m = re.match(r"([A-Z]+)", r.upper())
                if not m:
                    continue
                col_idx = col_to_num(m.group(1)) - 1
                cells[col_idx] = cell_text(c, shared_strings)
            if cells:
                rows.append(cells)
    return rows


def read_csv_rows(path: Path) -> List[Dict[int, str]]:
    """读取 CSV，返回与 xlsx 一致的结构。"""
    rows: List[Dict[int, str]] = []
    with open(path, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.reader(f)
        for cells in reader:
            rows.append({i: cell.strip() for i, cell in enumerate(cells)})
    return rows


def detect_header_index(header_value: str, candidates: set) -> Optional[str]:
    """判断表头是否匹配某组候选字段，返回统一的 key。"""
    hv = str(header_value).strip().lower()
    for cand in candidates:
        if cand.lower() in hv:
            return cand
    return None


def build_header_map(first_row: Dict[int, str]) -> Dict[str, int]:
    """根据第一行表头，建立统一 key -> 列索引 的映射。"""
    mapping: Dict[str, int] = {}
    for idx, value in first_row.items():
        if not value:
            continue
        key = None
        if detect_header_index(value, PROJECT_HEADER_CANDIDATES):
            key = "project"
        elif detect_header_index(value, RECIPIENT_HEADER_CANDIDATES):
            key = "recipients"
        elif detect_header_index(value, CC_HEADER_CANDIDATES):
            key = "cc"
        elif detect_header_index(value, SUBJECT_HEADER_CANDIDATES):
            key = "subject"
        elif detect_header_index(value, BODY_HEADER_CANDIDATES):
            key = "body"
        elif detect_header_index(value, SEND_FLAG_HEADER_CANDIDATES):
            key = "enabled"
        if key and key not in mapping:
            mapping[key] = idx
    return mapping


def load_mail_configs(path: Path) -> List[MailConfig]:
    """加载邮件配置表，支持 .xlsx 和 .csv。"""
    suffix = path.suffix.lower()
    try:
        if suffix == ".csv":
            rows = read_csv_rows(path)
        elif suffix == ".xlsx":
            rows = read_xlsx_rows(path)
        else:
            raise EmailSendError(
                f"不支持的配置表格式：{suffix}（仅支持 .xlsx / .csv）"
            )
    except EmailSendError:
        raise
    except (OSError, KeyError, ValueError, zipfile.BadZipFile, ET.ParseError) as exc:
        raise EmailSendError(f"配置表文件无法读取：{exc}") from exc

    if not rows:
        raise EmailSendError("配置表为空或未读到数据")

    header_map = build_header_map(rows[0])
    if "project" not in header_map:
        raise EmailSendError("配置表缺少「项目名称」列，请检查表头")

    configs: List[MailConfig] = []
    for row in rows[1:]:
        project = row.get(header_map.get("project", -1), "").strip()
        if not project:
            continue

        enabled_raw = row.get(header_map.get("enabled", -1), "是").strip()
        enabled = not is_false_value(enabled_raw)

        configs.append(
            MailConfig(
                project=project,
                recipients=parse_email_list(row.get(header_map.get("recipients", -1), "")),
                cc=parse_email_list(row.get(header_map.get("cc", -1), "")),
                subject_template=row.get(header_map.get("subject", -1), "").strip(),
                body_template=row.get(header_map.get("body", -1), "").strip(),
                enabled=enabled,
            )
        )
    return configs


def render_template(template: str, project: str, date_str: str) -> str:
    """替换模板变量。"""
    if not template:
        return ""
    return (
        template.replace("{项目名}", project)
        .replace("{项目名称}", project)
        .replace("{project}", project)
        .replace("{日期}", date_str)
        .replace("{date}", date_str)
    )


def find_attachment(project: str, hint: str, output_dir: Path) -> Optional[Path]:
    """根据项目名或显式提示匹配拆分结果中的附件。"""
    if not output_dir.exists():
        return None

    # 1. 配置表里显式写的附件文件名
    if hint:
        exact = output_dir / hint
        if exact.is_file():
            return exact

    # 2. 安全文件名精确匹配（与拆分脚本输出规则一致）
    safe = safe_filename(project) + ".xlsx"
    safe_path = output_dir / safe
    if safe_path.is_file():
        return safe_path

    # 3. 文件名包含项目名，且唯一
    candidates = [p for p in output_dir.glob("*.xlsx") if project in p.name]
    if len(candidates) == 1:
        return candidates[0]

    return None


def _trimmed_cells(row: Dict[int, str]) -> Dict[int, str]:
    return {idx: (value or "").strip() for idx, value in row.items()}


def _is_pivot_header(row: Dict[int, str]) -> bool:
    values = set(_trimmed_cells(row).values())
    return PIVOT_FIRST_HEADER in values and PIVOT_LAST_HEADER in values


def _parse_serial_date(raw: str) -> Optional[str]:
    """把 Excel 日期序列号或日期字符串规范为 YYYY/M/D；不是日期返回 None。"""
    text = raw.strip()
    if not text:
        return None
    try:
        serial = float(text)
    except ValueError:
        serial = None
    if serial is not None:
        if DATE_SERIAL_MIN <= serial <= DATE_SERIAL_MAX:
            day = EXCEL_EPOCH + timedelta(days=int(serial))
            return f"{day.year}/{day.month}/{day.day}"
        return None
    m = re.match(r"^(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})日?$", text)
    if m:
        return f"{int(m.group(1))}/{int(m.group(2))}/{int(m.group(3))}"
    return None


def _format_metric(header: str, raw: str) -> str:
    """按列名把透视表原始数值格式化成截图样式（百分比/整数/两位小数）。"""
    text = (raw or "").strip()
    if not text:
        return ""
    try:
        value = float(text)
    except ValueError:
        return text
    name = header.strip().lower()
    if name in PERCENT_HEADERS:
        return f"{value * 100:.2f}%"
    if name in INTEGER_HEADERS:
        return str(int(round(value)))
    return f"{value:.2f}"


def extract_by_project_table(
    xlsx_path: Path, project: str
) -> Optional[Tuple[List[str], List[Tuple[List[str], bool]]]]:
    """从单项目日报的【BY项目】sheet 提取按日期的透视表。

    返回 (表头, [(行单元格, 是否总计行)])；数据不可用（无 sheet、
    透视缓存未刷新、无日期行）时返回 None，调用方降级为纯文本正文。
    """
    try:
        rows = read_xlsx_rows(xlsx_path, sheet_name=PIVOT_SHEET_NAME)
    except (OSError, KeyError, ValueError, zipfile.BadZipFile, ET.ParseError):
        return None
    if not rows:
        return None

    header_positions = [i for i, row in enumerate(rows) if _is_pivot_header(row)]
    if not header_positions:
        return None

    # 新鲜度校验：第一个透视表（按项目汇总）的数据行项目名必须等于本项目，
    # 否则说明文件未经 Excel 刷新，缓存是其他项目的旧数据。
    first_header = _trimmed_cells(rows[header_positions[0]])
    proj_col = next(
        idx for idx, value in first_header.items() if value == PIVOT_FIRST_HEADER
    )
    cached_project = ""
    for row in rows[header_positions[0] + 1:]:
        if _is_pivot_header(row):
            break
        label = (row.get(proj_col) or "").strip()
        if label and label not in PIVOT_BLANK_LABELS and label != PIVOT_TOTAL_LABEL:
            cached_project = label
            break
    if cached_project != project.strip():
        return None

    # 定位按日期的透视表：表头后面跟着日期行（序列号或日期字符串）。
    for pos in header_positions:
        header = _trimmed_cells(rows[pos])
        date_col = next(
            (idx for idx, value in header.items() if value == PIVOT_FIRST_HEADER),
            proj_col,
        )
        date_row_indexes = []
        for i in range(pos + 1, min(pos + 8, len(rows))):
            if _is_pivot_header(rows[i]):
                break
            if _parse_serial_date(rows[i].get(date_col, "")):
                date_row_indexes.append(i)
        if not date_row_indexes:
            continue

        last_col = next(
            (idx for idx, value in header.items() if value == PIVOT_LAST_HEADER),
            max(header),
        )
        col_indexes = list(range(date_col, last_col + 1))
        headers = [header.get(idx, "") for idx in col_indexes]

        result_rows: List[Tuple[List[str], bool]] = []
        for row in rows[pos + 1:]:
            if _is_pivot_header(row):
                break
            label = (row.get(date_col) or "").strip()
            if not label or label in PIVOT_BLANK_LABELS:
                continue
            if label == PIVOT_TOTAL_LABEL:
                cells = [PIVOT_TOTAL_LABEL] + [
                    _format_metric(headers[i], row.get(col_indexes[i], ""))
                    for i in range(1, len(col_indexes))
                ]
                result_rows.append((cells, True))
                break
            date_label = _parse_serial_date(label)
            if date_label is None:
                continue
            cells = [date_label] + [
                _format_metric(headers[i], row.get(col_indexes[i], ""))
                for i in range(1, len(col_indexes))
            ]
            result_rows.append((cells, False))

        if any(not is_total for _, is_total in result_rows):
            display_headers = ["日期"] + headers[1:]
            return display_headers, result_rows
    return None


def build_pivot_table_html(
    headers: List[str], rows: List[Tuple[List[str], bool]]
) -> str:
    """渲染成 BY项目 截图样式的蓝头表格。

    样式集中在 <style>（放 <head>，见 compose_html_body），避免 60+ 行 ×
    20+ 列的内联样式把邮件撑过 Gmail 约 102KB 的折叠线；table 上的
    border/cellpadding 属性是样式被剥离时的兜底网格。
    """
    parts = [
        '<table class="xhs-tb" border="1" cellspacing="0" cellpadding="3" bordercolor="#B4C6E7">',
        "<thead><tr>",
    ]
    for header in headers:
        parts.append(f"<th>{html_escape(header)}</th>")
    parts.append("</tr></thead><tbody>")
    for cells, is_total in rows:
        parts.append('<tr class="xhs-z">' if is_total else "<tr>")
        for i, cell in enumerate(cells):
            if i == 0:
                parts.append(f'<td class="xhs-d">{html_escape(cell)}</td>')
            else:
                parts.append(f"<td>{html_escape(cell)}</td>")
        parts.append("</tr>")
    parts.append("</tbody></table>")
    return "".join(parts)


def compose_html_body(plain_body: str, table_html: str) -> str:
    """HTML 正文 = 纯文本正文转义换行 + 末尾追加数据表格（完整文档，<style> 放 <head>）。"""
    escaped = html_escape(plain_body).replace("\r\n", "\n").replace("\n", "<br>")
    return (
        '<html><head><meta charset="utf-8"><style type="text/css">'
        ".xhs-tb{border-collapse:collapse;font-family:Microsoft YaHei,Arial,sans-serif;font-size:12px;color:#000;}"
        ".xhs-tb th{background-color:#305496;color:#fff;font-weight:bold;padding:4px 8px;border:1px solid #8EAADB;white-space:nowrap;text-align:center;}"
        ".xhs-tb td{padding:2px 8px;border:1px solid #B4C6E7;white-space:nowrap;text-align:right;}"
        ".xhs-tb td.xhs-d{text-align:center;}"
        ".xhs-tb tr.xhs-z td{font-weight:bold;background-color:#D9E1F2;}"
        ".xhs-body{font-family:Microsoft YaHei,Arial,sans-serif;font-size:13px;}"
        "</style></head><body>"
        f'<div class="xhs-body">{escaped}</div><br>{table_html}'
        "</body></html>"
    )


def load_dotenv(path: Path = Path(".env")) -> None:
    """轻量读取 .env 文件到环境变量。"""
    if not path.exists():
        return
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, value = line.split("=", 1)
            key = key.strip()
            value = value.strip()
            if len(value) >= 2 and value[0] == value[-1] == '"':
                value = value[1:-1].replace('\\"', '"')
            elif len(value) >= 2 and value[0] == value[-1] == "'":
                value = value[1:-1]
            if key:
                os.environ[key] = value


def resolve_credential(args, env_key: str, arg_value: Optional[str], default: str = "") -> str:
    """命令行参数 > 环境变量 > 默认值（空字符串视为未设置）。"""
    if arg_value:
        return arg_value
    env_value = os.environ.get(env_key, "")
    return env_value if env_value else default


def send_one_email(
    smtp_host: str,
    smtp_port: int,
    user: str,
    password: str,
    sender: str,
    recipients: Sequence[str],
    cc: Sequence[str],
    subject: str,
    body: str,
    attachment_path: Optional[Path],
    use_tls: bool,
    html_body: Optional[str] = None,
) -> None:
    """通过 SMTP 发送一封邮件。"""
    msg = MIMEMultipart("mixed")
    msg["From"] = sender
    msg["To"] = "; ".join(recipients)
    if cc:
        msg["Cc"] = "; ".join(cc)
    msg["Subject"] = subject
    if html_body:
        alternative = MIMEMultipart("alternative")
        alternative.attach(MIMEText(body, "plain", "utf-8"))
        alternative.attach(MIMEText(html_body, "html", "utf-8"))
        msg.attach(alternative)
    else:
        msg.attach(MIMEText(body, "plain", "utf-8"))

    if attachment_path:
        with open(attachment_path, "rb") as f:
            part = MIMEBase("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            part.set_payload(f.read())
        encoders.encode_base64(part)
        filename = attachment_path.name
        try:
            ascii_name = filename.encode("ascii").decode("ascii")
            part["Content-Disposition"] = f'attachment; filename="{ascii_name}"'
        except UnicodeEncodeError:
            encoded = encode_rfc2231(filename, charset="utf-8")
            part["Content-Disposition"] = f"attachment; filename*={encoded}"
        msg.attach(part)

    all_recipients: List[str] = []
    seen_recipients = set()
    for address in list(recipients) + list(cc):
        key = address.lower()
        if key not in seen_recipients:
            seen_recipients.add(key)
            all_recipients.append(address)
    with smtplib.SMTP(smtp_host, smtp_port, timeout=30) as server:
        server.ehlo()
        if use_tls:
            server.starttls()
            server.ehlo()
        server.login(user, password)
        server.sendmail(sender, all_recipients, msg.as_string())


def write_report(report_path: Path, rows: List[Tuple]) -> None:
    """输出发送结果 CSV 报告。"""
    with open(report_path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["项目名", "收件人", "抄送人", "附件", "状态", "错误信息"])
        writer.writerows(rows)


def cleanup_old_reports(output_dir: Path, days: int = 7) -> int:
    """删除 output_dir 下超过 days 天的邮件发送报告。"""
    if not output_dir.exists():
        return 0
    cutoff = time.time() - days * 86400
    removed = 0
    for path in output_dir.glob("邮件发送报告-*.csv"):
        if path.is_file() and path.stat().st_mtime < cutoff:
            path.unlink()
            removed += 1
    return removed


def load_generated_outputs(output_dir: Path) -> Dict[str, Path]:
    """Read only successfully generated workbooks from the split manifest."""
    csv_path = output_dir / "项目拆分清单.csv"
    if not csv_path.exists():
        return {}
    generated: Dict[str, Path] = {}
    with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            name = row.get("项目名", "").strip()
            status = row.get("状态", "").strip()
            filename = row.get("输出文件", "").strip()
            if not name or status != "已生成":
                continue
            if not filename:
                filename = safe_filename(name) + ".xlsx"
            if Path(filename).name != filename:
                continue
            attachment = output_dir / filename
            if attachment.is_file():
                generated[name] = attachment
    return generated


def load_split_projects(output_dir: Path) -> List[str]:
    """Return projects with a successfully generated workbook."""
    return list(load_generated_outputs(output_dir))


def validate_xlsx_attachment(path: Path) -> Optional[str]:
    if not path.is_file():
        return "附件不存在"
    try:
        with zipfile.ZipFile(path, "r") as zf:
            required = {"[Content_Types].xml", "xl/workbook.xml"}
            missing = sorted(required - set(zf.namelist()))
            if missing:
                return "附件不是完整的 Excel 文件"
            bad_member = zf.testzip()
            if bad_member:
                return f"附件压缩内容损坏：{bad_member}"
    except (OSError, zipfile.BadZipFile) as exc:
        return f"附件无法读取：{exc}"
    return None


def acquire_send_lock(lock_path: Path):
    """Acquire a non-blocking process lock for the mail batch."""
    lock_path.parent.mkdir(parents=True, exist_ok=True)
    handle = open(lock_path, "a+b")
    handle.seek(0, os.SEEK_END)
    if handle.tell() == 0:
        handle.write(b"0")
        handle.flush()
    handle.seek(0)
    try:
        if os.name == "nt":
            import msvcrt

            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl

            fcntl.flock(
                handle.fileno(),
                fcntl.LOCK_EX | fcntl.LOCK_NB,
            )
    except OSError as exc:
        handle.close()
        raise EmailSendError(
            "检测到另一个邮件发送任务正在运行，本次操作已停止。"
        ) from exc
    return handle


def release_send_lock(handle) -> None:
    if handle is None or handle.closed:
        return
    try:
        handle.seek(0)
        if os.name == "nt":
            import msvcrt

            msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
        else:
            import fcntl

            fcntl.flock(handle.fileno(), fcntl.LOCK_UN)
    finally:
        handle.close()


def sync_mail_config(config_path: Path, output_dir: Path) -> int:
    """根据拆分结果同步邮件配置表，保留已有的收件人/抄送人/是否发送。"""
    projects = load_split_projects(output_dir)
    if not projects:
        raise EmailSendError(f"未找到拆分结果项目清单：{output_dir / '项目拆分清单.csv'}")

    existing: Dict[str, Dict[str, str]] = {}
    if config_path.exists():
        try:
            configs = load_mail_configs(config_path)
            for cfg in configs:
                existing[cfg.project] = {
                    "recipients": ";".join(cfg.recipients),
                    "cc": ";".join(cfg.cc),
                    "subject": cfg.subject_template,
                    "body": cfg.body_template,
                    "enabled": "是" if cfg.enabled else "否",
                }
        except EmailSendError as exc:
            raise EmailSendError(
                f"现有邮件配置表读取失败，已停止同步以避免覆盖原配置：{exc}"
            ) from exc

    headers = ["项目名称", "收件人邮箱", "抄送人邮箱", "邮件标题", "邮件正文", "是否发送"]
    rows: List[List[str]] = []
    for project in projects:
        old = existing.get(project, {})
        rows.append([
            project,
            old.get("recipients", ""),
            old.get("cc", ""),
            old.get("subject", DEFAULT_SUBJECT_TEMPLATE),
            old.get("body", DEFAULT_BODY_TEMPLATE),
            old.get("enabled", "是"),
        ])

    write_simple_xlsx(config_path, headers, rows)
    return len(rows)


def write_simple_xlsx(path: Path, headers: List[str], rows: List[List[str]]) -> None:
    """用标准库构造一个最小可用 xlsx 文件。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    temp_path: Optional[Path] = None
    try:
        with tempfile.NamedTemporaryFile(
            dir=path.parent,
            prefix=f".{path.stem}-",
            suffix=path.suffix,
            delete=False,
        ) as temp_file:
            temp_path = Path(temp_file.name)

        with zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(
                "[Content_Types].xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
                '</Types>',
            )
            zf.writestr(
                "_rels/.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                '</Relationships>',
            )
            zf.writestr(
                "xl/_rels/workbook.xml.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
                '</Relationships>',
            )

            all_strings: List[str] = []
            string_index: Dict[str, int] = {}

            def add_string(s: str) -> int:
                if s in string_index:
                    return string_index[s]
                idx = len(all_strings)
                all_strings.append(s)
                string_index[s] = idx
                return idx

            def cell_xml(ref: str, value: str) -> str:
                idx = add_string(value)
                return f'<c r="{ref}" t="s"><v>{idx}</v></c>'

            sheet_parts = [
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                f'<worksheet xmlns="{NS_MAIN}">',
                '<sheetData>',
            ]
            all_data = [headers] + rows
            for r_idx, row in enumerate(all_data, 1):
                sheet_parts.append(f'<row r="{r_idx}">')
                for c_idx, value in enumerate(row):
                    ref = f"{num_to_col(c_idx + 1)}{r_idx}"
                    sheet_parts.append(cell_xml(ref, str(value)))
                sheet_parts.append("</row>")
            sheet_parts.extend(["</sheetData>", "</worksheet>"])
            zf.writestr(
                "xl/worksheets/sheet1.xml",
                "".join(sheet_parts),
            )

            si_parts = [
                f'<si><t>{html_escape(s)}</t></si>'
                for s in all_strings
            ]
            zf.writestr(
                "xl/sharedStrings.xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<sst xmlns="{NS_MAIN}" count="{len(all_strings)}" uniqueCount="{len(all_strings)}">'
                + "".join(si_parts)
                + "</sst>",
            )
            zf.writestr(
                "xl/workbook.xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<workbook xmlns="{NS_MAIN}" xmlns:r="{NS_REL}">'
                '<sheets><sheet name="邮件配置" sheetId="1" r:id="rId1"/></sheets>'
                '</workbook>',
            )
        temp_path.replace(path)
        temp_path = None
    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)


def create_sample_config_xlsx(path: Path) -> None:
    """生成一个示例邮件配置表 xlsx（零依赖）。"""
    headers = ["项目名称", "收件人邮箱", "抄送人邮箱", "邮件标题", "邮件正文", "是否发送"]
    sample_rows = [
        [
            "测试A",
            "zhanganrong.5@seif.com;xudongkui@seif.com",
            "zhanganrong.5@seif.com;xudongkui@seif.com",
            "助推日报-{项目名}-小红书-京东-京汇达-{日期}",
            "Dear，附件内容为[{项目名}]日报数据，请查收。",
            "是",
        ],
        ["测试B", "", "", "", "", "是"],
        ["测试C", "", "", "", "", "是"],
    ]
    write_simple_xlsx(path, headers, sample_rows)


def _main_impl(stats: Optional[dict] = None) -> int:
    load_dotenv(Path(".env"))

    parser = argparse.ArgumentParser(
        description="小红书广告日报批量发送邮件脚本",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
环境变量（优先级低于命令行参数）：
  XHS_MAIL_HOST    SMTP 服务器，默认 smtp.ssjxgroup.com
  XHS_MAIL_PORT    SMTP 端口，默认 25
  XHS_MAIL_USER    SMTP 登录账号
  XHS_MAIL_PASS    SMTP 登录密码
  XHS_MAIL_SENDER  发件人邮箱，默认与 XHS_MAIL_USER 相同
""",
    )
    parser.add_argument("--config", default="docs/邮件配置表.xlsx", help="邮件配置表路径（.xlsx 或 .csv）")
    parser.add_argument("--output-dir", default="拆分结果", help="拆分结果目录，用于匹配附件")
    parser.add_argument("--sender", help="发件人邮箱")
    parser.add_argument("--user", help="SMTP 登录账号")
    parser.add_argument("--password", help="SMTP 登录密码")
    parser.add_argument("--host", help="SMTP 服务器")
    parser.add_argument("--port", type=int, help="SMTP 端口")
    parser.add_argument("--no-tls", action="store_true", help="禁用 STARTTLS")
    parser.add_argument("--delay", type=float, default=1.0, help="每封邮件间隔秒数，默认 1")
    parser.add_argument("--date", help="指定日期，格式 YYYY/MM/DD，默认取当天")
    parser.add_argument("--dry-run", action="store_true", help="只预检不实际发送")
    parser.add_argument("--create-sample", action="store_true", help="在 --config 路径生成示例配置表后退出")
    parser.add_argument("--sync-config", action="store_true", help="根据拆分结果同步邮件配置表后退出")
    parser.add_argument("--keep-reports", type=int, default=7, help="保留邮件发送报告的天数，默认 7")
    args = parser.parse_args()

    config_path = Path(args.config)

    if args.create_sample:
        create_sample_config_xlsx(config_path)
        print(f"[OK] 已生成示例配置表：{config_path}")
        print("       请用 Excel 打开填写真实邮箱后再运行发送。")
        return 0

    output_dir = Path(args.output_dir)

    if args.sync_config:
        try:
            count = sync_mail_config(config_path, output_dir)
            print(f"[OK] 已根据拆分结果同步配置表：{config_path}")
            print(f"       共 {count} 个项目，请用 Excel 打开维护收件人/抄送人/是否发送。")
        except EmailSendError as e:
            print(f"[错误] 同步配置表失败：{e}")
            return 1
        return 0

    host = resolve_credential(args, "XHS_MAIL_HOST", args.host, "smtp.ssjxgroup.com")
    port = int(resolve_credential(args, "XHS_MAIL_PORT", str(args.port) if args.port else "", "25"))
    user = resolve_credential(args, "XHS_MAIL_USER", args.user)
    password = resolve_credential(args, "XHS_MAIL_PASS", args.password)
    sender = resolve_credential(args, "XHS_MAIL_SENDER", args.sender, user)

    if not user or not password:
        print("[错误] 缺少 SMTP 账号或密码。请通过 --user/--password 传入，或设置 XHS_MAIL_USER / XHS_MAIL_PASS 环境变量。")
        return 1

    if not config_path.exists():
        print(f"[错误] 未找到配置表：{config_path}")
        print("       可先运行：python send_xhs_daily_emails.py --create-sample")
        return 1

    try:
        configs = load_mail_configs(config_path)
    except EmailSendError as e:
        print(f"[错误] 读取配置表失败：{e}")
        return 1

    if not configs:
        print("[错误] 配置表中没有可处理的项目")
        return 1

    if stats is not None:
        stats["item_count"] = len(configs)
        stats["sender"] = sender
        stats["dry_run"] = args.dry_run

    today_str = args.date if args.date else datetime.now().strftime(DATE_FORMAT)
    generated_outputs = load_generated_outputs(output_dir)
    enabled_counts: Dict[str, int] = {}
    attachments: Dict[str, Path] = {}
    preflight_errors: List[str] = []
    for cfg in configs:
        if not cfg.enabled or not cfg.recipients:
            continue
        enabled_counts[cfg.project] = enabled_counts.get(cfg.project, 0) + 1
        attachment_path = generated_outputs.get(cfg.project)
        if attachment_path is None:
            preflight_errors.append(
                f"{cfg.project}：本次拆分清单中没有已生成附件"
            )
            continue
        attachment_error = validate_xlsx_attachment(attachment_path)
        if attachment_error:
            preflight_errors.append(
                f"{cfg.project}：{attachment_error}"
            )
            continue
        attachments[cfg.project] = attachment_path

    duplicate_projects = sorted(
        project
        for project, count in enabled_counts.items()
        if count > 1
    )
    for project in duplicate_projects:
        preflight_errors.append(
            f"{project}：邮件配置表存在多条启用记录"
        )

    if preflight_errors:
        print("[错误] 发送前检查未通过，尚未发送任何邮件：")
        for error in preflight_errors:
            print(f"  - {error}")
        print("请重新拆分或修正邮件配置表后再发送。")
        return 1

    print("=" * 54)
    print("  小红书广告日报批量发送邮件")
    print("=" * 54)
    print(f"  配置表：{config_path}")
    print(f"  附件目录：{output_dir}")
    print(f"  SMTP：{host}:{port}（TLS={'关闭' if args.no_tls else '开启'}）")
    print(f"  发件人：{sender}")
    print(f"  日期：{today_str}")
    print(f"  项目数：{len(configs)}")
    if args.dry_run:
        print("  模式：--dry-run（只预检，不发送）")
    print("=" * 54)
    print()

    report_rows: List[Tuple] = []
    success_count = 0
    skip_count = 0
    fail_count = 0
    send_lock = None
    if not args.dry_run:
        try:
            send_lock = acquire_send_lock(
                output_dir / ".email-send.lock"
            )
        except EmailSendError as exc:
            print(f"[错误] {exc}")
            return 1

    try:
        for cfg in configs:
            print(f"• {cfg.project}")
            if not cfg.enabled:
                print(f"  -> 跳过（是否发送 = 否）")
                report_rows.append((cfg.project, "", "", "", "跳过", "配置表中设置为不发送"))
                skip_count += 1
                continue

            if not cfg.recipients:
                print(f"  -> 跳过（收件人为空）")
                report_rows.append((cfg.project, "", "", "", "跳过", "收件人为空"))
                skip_count += 1
                continue

            attachment_path = attachments[cfg.project]

            subject = render_template(cfg.subject_template or DEFAULT_SUBJECT_TEMPLATE, cfg.project, today_str)
            body = render_template(cfg.body_template or DEFAULT_BODY_TEMPLATE, cfg.project, today_str)

            html_body: Optional[str] = None
            try:
                table = extract_by_project_table(attachment_path, cfg.project)
            except Exception as exc:
                table = None
                print(f"  正文附表：读取失败（{exc}），本次按纯文本发送")
            if table is not None:
                table_headers, table_rows = table
                day_count = sum(1 for _, is_total in table_rows if not is_total)
                has_total = any(is_total for _, is_total in table_rows)
                html_body = compose_html_body(
                    body, build_pivot_table_html(table_headers, table_rows)
                )
                summary = f"{day_count} 天" + (" + 总计" if has_total else "")
                print(f"  正文附表：{summary}，{len(table_headers)} 列")
            else:
                print("  正文附表：无（附件透视表未经 Excel 刷新或无缓存值，按纯文本发送）")

            print(f"  收件人：{'; '.join(cfg.recipients)}")
            if cfg.cc:
                print(f"  抄送：{'; '.join(cfg.cc)}")
            print(f"  标题：{subject}")
            print(f"  附件：{attachment_path.name}")

            if args.dry_run:
                print(f"  -> [dry-run] 模拟成功")
                report_rows.append((cfg.project, ";".join(cfg.recipients), ";".join(cfg.cc), attachment_path.name, "dry-run 成功", ""))
                success_count += 1
                continue

            try:
                send_one_email(
                    smtp_host=host,
                    smtp_port=port,
                    user=user,
                    password=password,
                    sender=sender,
                    recipients=cfg.recipients,
                    cc=cfg.cc,
                    subject=subject,
                    body=body,
                    attachment_path=attachment_path,
                    use_tls=not args.no_tls,
                    html_body=html_body,
                )
                print(f"  -> 发送成功")
                report_rows.append((cfg.project, ";".join(cfg.recipients), ";".join(cfg.cc), attachment_path.name, "成功", ""))
                success_count += 1
            except Exception as e:
                print(f"  -> 发送失败：{e}")
                report_rows.append((cfg.project, ";".join(cfg.recipients), ";".join(cfg.cc), attachment_path.name, "失败", str(e)))
                fail_count += 1

            if args.delay and args.delay > 0:
                time.sleep(args.delay)
    finally:
        release_send_lock(send_lock)

    print()
    print("=" * 54)
    print(f"  发送完成：成功 {success_count}，跳过 {skip_count}，失败 {fail_count}")
    print("=" * 54)

    report_name = f"邮件发送报告-{datetime.now().strftime('%Y%m%d-%H%M%S-%f')}.csv"
    report_path = Path(args.output_dir) / report_name
    write_report(report_path, report_rows)
    print(f"  报告已保存：{report_path}")

    removed = cleanup_old_reports(Path(args.output_dir), args.keep_reports)
    if removed:
        print(f"  已清理 {removed} 份 {args.keep_reports} 天前的旧报告")

    if stats is not None:
        stats["success_count"] = success_count
        stats["fail_count"] = fail_count
        stats["skip_count"] = skip_count
        stats["date"] = today_str

    return 1 if fail_count > 0 else 0


def main() -> int:
    from usage_reporter import create_usage_reporter

    reporter = create_usage_reporter()
    task_id = f"mail-{int(time.time())}-{reporter.session_id[:8]}"
    started = time.monotonic()
    stats: dict = {}
    reporter.send_event(
        tool_code="send_email",
        action="task_start",
        task_id=task_id,
        status="started",
    )
    exit_code = 1
    error: Optional[str] = None
    try:
        exit_code = _main_impl(stats)
    except Exception as exc:
        error = f"{type(exc).__name__}: {exc}"
        extra = {"error": error}
        reporter.send_event(
            tool_code="send_email",
            action="task_finish",
            task_id=task_id,
            duration_ms=int((time.monotonic() - started) * 1000),
            status="failed",
            extra=extra,
        )
        raise
    extra = {
        "sender": stats.get("sender"),
        "date": stats.get("date"),
        "dry_run": stats.get("dry_run"),
        "skip_count": stats.get("skip_count"),
    }
    reporter.send_event(
        tool_code="send_email",
        action="task_finish",
        task_id=task_id,
        item_count=stats.get("item_count"),
        success_count=stats.get("success_count"),
        fail_count=stats.get("fail_count"),
        duration_ms=int((time.monotonic() - started) * 1000),
        status="success" if exit_code == 0 else "failed",
        extra={k: v for k, v in extra.items() if v is not None},
    )
    return exit_code


if __name__ == "__main__":
    sys.exit(main())
