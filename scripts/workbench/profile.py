"""每家企业资料的格式档案：记录文件组合、表页与表头指纹，用于发现换格式与取值异常。"""

import json
import re
from pathlib import Path
from .store import put, all_records
from .domain import Period


def previous_label(label):
    p = Period.parse(label)
    year, month = p.year, p.month
    month -= 3
    if month < 3:
        month = 12
        year -= 1
    return f"FY{year % 100:02d}.{month}"


def file_meta(file):
    meta = {"name": Path(file.get("name", "")).name, "ext": file.get("ext"), "sha256": file.get("sha256")}
    try:
        if file.get("ext") in (".xlsx", ".xlsm"):
            from openpyxl import load_workbook
            from .sources import prepare
            book = load_workbook(prepare(file), read_only=True, data_only=True)
            meta["sheets"] = book.sheetnames
            book.close()
        elif file.get("ext") == ".pdf":
            from pypdf import PdfReader
            from .sources import prepare
            meta["pages"] = len(PdfReader(str(prepare(file))).pages)
    except Exception as error:
        meta["read_error"] = type(error).__name__
    return meta


def snapshot(company, period):
    files = [
        f
        for f in all_records("file")
        if f.get("company") == company and f.get("period") == period
    ]
    return {
        "id": company + "|" + period,
        "company": company,
        "period": period,
        "count": len(files),
        "exts": sorted({f.get("ext") for f in files}),
        "files": [file_meta(f) for f in files],
        "statuses": sorted({f.get("status") for f in files}),
    }


def save(company, period):
    record = snapshot(company, period)
    put("profile", record, action="profile")
    return record


def number(value):
    try:
        return float(str(value).replace(",", ""))
    except (TypeError, ValueError):
        return None


def value_warnings(company, period, candidates):
    """对候选做两类复核：列口径像单季、累计比上期明显变小、变动幅度异常。"""
    previous = previous_label(period)
    facts = {
        f.get("field"): number(f.get("value"))
        for f in all_records("fact")
        if f.get("company") == company and f.get("period") == previous
    }
    issues = []
    for c in candidates:
        header = str(c.get("column_header") or "")
        value = number(c.get("value"))
        if value is None:
            continue
        if c.get("kind") == "flow" and (
            "本期" in header or "单季" in header or "本季" in header or re.search(r"\d+\s*-\s*\d+月", header)
        ):
            issues.append(f"{c['field']}「{c['value']}」列标题像单季数，确认时要按累计口径核对")
        base = facts.get(c.get("field"))
        if base is None or base == 0:
            continue
        if "累计" in header and base > 0 and value < base * 0.9:
            issues.append(f"{c['field']}累计比上期小：上期 {base:g}，本期 {value:g}")
        if abs(value) > abs(base) * 3 or (value < 0 < base) or (base < 0 < value):
            issues.append(f"{c['field']}较上期变动异常：上期 {base:g}，本期 {value:g}")
    return issues[:8]


def compare(company, period):
    current = snapshot(company, period)
    previous = None
    previous_period = previous_label(period)
    for record in all_records("profile"):
        if record.get("company") == company and record.get("period") == previous_period:
            previous = record
            break
    issues = []
    if not previous:
        issues.append("没有上期档案，本期保存后作为基准")
        return current, previous, issues
    if sorted(current["exts"]) != sorted(previous["exts"]):
        issues.append(f"文件类型变化：上期 {previous['exts']}，本期 {current['exts']}")
    if current["count"] != previous["count"]:
        issues.append(f"文件数量变化：上期 {previous['count']} 个，本期 {current['count']} 个")
    old_sheets = {s for f in previous["files"] for s in f.get("sheets", [])}
    new_sheets = {s for f in current["files"] for s in f.get("sheets", [])}
    if old_sheets and new_sheets and old_sheets != new_sheets:
        lost = sorted(old_sheets - new_sheets)
        gained = sorted(new_sheets - old_sheets)
        if lost or gained:
            issues.append(f"表页变化：少了 {lost or '无'}，多了 {gained or '无'}")
    if any(f.get("read_error") for f in current["files"]):
        issues.append("本期有文件读不开，需先解决密码或损坏问题")
    return current, previous, issues
