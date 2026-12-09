"""共享台账里的规则：取数要求、汇率。CLI 与“登记企业”入口共用同一套判定。"""

import datetime

from . import store
from .domain import DEFAULT_COMPONENTS, normalized

LEDGER_BASE = "VdQpbKFhDaXaZIsOX0wclGgynNe"
LEDGER_TABLE = "tblI6aLqJ5dVcRLU"
LEDGER_RULES_TABLE = "tblRXCQkqihHm25V"
LEDGER_FX_TABLE = "tblS4B73tn2BXAsD"

# 共享“取数要求”表里出现的科目 -> 归到哪个组成科目。只认这张词表，认不出就报待人工，不猜。
RULE_ACCOUNTS = {
    "短期投资": ("funds", "短期投资"),
    "其他权益工具投资": ("funds", "其他权益工具投资"),
    "债权投资": ("funds", "债权投资"),
    "可供出售金融资产": ("funds", "可供出售金融资产"),
    "长期债券投资": ("funds", "长期债券投资"),
    "Investment": ("funds", "投资"),
    "一年内到期的非流动负债": ("borrowings", "一年内到期的非流动负债"),
    "其他非流动负债": ("borrowings", "其他非流动负债"),
    "董事借款": ("borrowings", "董事借款"),
}


def cached_rules():
    """本机缓存的取数要求；没拉过就是空表，不报错。"""
    try:
        return store.get("ledger", "default").get("rules") or []
    except KeyError:
        return []


def cached_fx():
    try:
        return store.get("ledger", "default").get("fx") or []
    except KeyError:
        return []


def rules_for(company, rules=None):
    """按企业名匹配取数要求：先认名称与别名，再按字面包含关系兜住“北京旷视（安防业务）”这类写法。"""
    rules = cached_rules() if rules is None else rules
    names = {normalized(company.get("name", ""))}
    names |= {normalized(a) for a in company.get("aliases") or []}
    names = {n for n in names if n}
    hit = []
    for rule in rules:
        if not str(rule.get("启用", "")).startswith("是"):
            continue
        target = normalized(rule.get("企业", ""))
        if not target:
            continue
        if target in names or any(n in target or target in n for n in names if len(n) >= 2):
            hit.append(rule)
    return hit


def merge_components(current, rules):
    """把取数要求里的“加科目”“费用去研发”落进组成科目；落不了的原文返回待人工。"""
    comp = {k: list(v) for k, v in (current or DEFAULT_COMPONENTS).items()}
    added, unknown = [], []
    for rule in rules:
        text = rule.get("要求", "") or ""
        hit = False
        for word, (bucket, account) in RULE_ACCOUNTS.items():
            if word in text:
                hit = True
                if account not in comp.setdefault(bucket, []):
                    comp[bucket].append(account)
                    added.append(account)
        if rule.get("指标") == "费用" and ("含研发" in text or "包含研发" in text):
            hit = True
            if "研发费用" in comp.get("expenses", []):
                comp["expenses"] = [x for x in comp["expenses"] if x != "研发费用"]
                added.append("费用口径去研发")
        if not hit:
            unknown.append((rule.get("编号", "") + "：" + text).strip("："))
    return comp, added, unknown


def fx_pairs(rows=None):
    """汇率表里只取“当前/全部”的行；历史期的行保留在表里但不覆盖本机。"""
    pairs = {}
    for row in cached_fx() if rows is None else rows:
        code = (row.get("币种") or "").strip().upper()
        raw = (row.get("汇率") or "").strip()
        when = (row.get("生效期间") or "").strip()
        if not code or not raw or when not in ("当前", "全部"):
            continue
        try:
            pairs[code] = float(raw)
        except ValueError:
            continue
    return pairs


def stamp():
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
