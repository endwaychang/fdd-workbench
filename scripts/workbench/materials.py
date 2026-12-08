"""Read the non-financial files that sit in a company-period folder.

The risk review must not stop at the three statements.  This module turns
contracts, board packs and audit reports into searchable text so the review can
either quote a file or say plainly that nothing was found.  It deliberately
returns only short snippets: the output is a pointer for a person, not a
replacement for reading the document.
"""

from __future__ import annotations

import html
import re
import zipfile
from pathlib import Path

TEXT_EXT = {".docx", ".pptx", ".pdf", ".txt", ".md", ".csv"}
MAX_PER_FILE = 24000
MAX_MATERIALS = 24
MAX_SNIPPET = 220

CATEGORIES = [
    ("客户集中度/前五大客户", ("前五大客户", "客户集中", "客户占比", "客户明细", "单一客户")),
    ("签单/在手订单", ("签单", "在手订单", "订单", "backlog")),
    ("审计报告/审定差异", ("审计报告", "审定", "审计差异", "调整分录")),
    ("关联交易/股东往来", ("关联交易", "关联方", "股东借款", "资金占用")),
    ("资金计划/融资/授信", ("资金计划", "融资", "授信", "贷款", "可转债", "资金")),
]


def _docx_like(path: Path) -> str:
    try:
        with zipfile.ZipFile(path) as z:
            names = [
                n for n in z.namelist()
                if n.startswith("word/document.xml") or n.startswith("ppt/slides/slide")
            ]
            parts = []
            for name in names:
                xml = z.read(name).decode("utf-8", "ignore")
                for paragraph in re.findall(r"<(?:w|a):p[ >].*?</(?:w|a):p>", xml, re.S):
                    text = "".join(re.findall(r"<(?:w|a):t[^>]*>(.*?)</(?:w|a):t>", paragraph, re.S))
                    if text.strip():
                        parts.append(html.unescape(text))
            return "\n".join(parts)
    except Exception:
        return ""


def _pdf(path: Path) -> str:
    try:
        from pypdf import PdfReader
        reader = PdfReader(str(path))
        return "\n".join((page.extract_text() or "") for page in reader.pages)
    except Exception:
        return ""


def extract_text(path: str | Path, ext: str) -> str:
    path = Path(path)
    if not path.exists():
        return ""
    ext = (ext or path.suffix).lower()
    if ext in {".docx", ".pptx"}:
        return _docx_like(path)[:MAX_PER_FILE]
    if ext == ".pdf":
        return _pdf(path)[:MAX_PER_FILE]
    if ext in {".txt", ".md", ".csv"}:
        try:
            return path.read_text(encoding="utf-8", errors="ignore")[:MAX_PER_FILE]
        except Exception:
            return ""
    return ""


def read_materials(files) -> list[dict]:
    """Deduplicate by snapshot and read text-bearing files for one company-period."""
    seen = set()
    result = []
    for f in files:
        ext = (f.get("ext") or "").lower()
        if ext not in TEXT_EXT:
            continue
        snapshot = f.get("snapshot")
        if not snapshot or snapshot in seen:
            continue
        seen.add(snapshot)
        text = extract_text(snapshot, ext)
        result.append({"name": f.get("name") or Path(snapshot).name, "ext": ext, "text": text})
        if len(result) >= MAX_MATERIALS:
            break
    return result


def _sentences(text: str):
    return [s.strip() for s in re.split(r"[\n。；;]+", text) if s.strip()]


def scan(materials) -> dict:
    hits = {}
    for label, keys in CATEGORIES:
        found = []
        for material in materials:
            best = ""
            best_score = 0
            for sentence in _sentences(material.get("text", "")):
                if len(sentence) < 12:
                    continue
                score = sum(1 for k in keys if k.lower() in sentence.lower())
                if score > best_score:
                    best = sentence
                    best_score = score
            if best:
                found.append({
                    "文件": material["name"],
                    "摘录": best[:MAX_SNIPPET],
                })
            if len(found) >= 3:
                break
        hits[label] = found
    return {
        "files": [{"文件": m["name"], "类型": m["ext"], "字符数": len(m.get("text", ""))} for m in materials],
        "hits": hits,
    }
