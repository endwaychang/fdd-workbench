"""Shared period, company and financial semantics. No I/O and no Excel addresses."""

from dataclasses import dataclass
from decimal import Decimal
from datetime import date
import re, unicodedata, calendar


def normalized(value):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(value))).casefold()


PERIOD_SUFFIX = re.compile(
    r"\s*FY(\d{2}|\d{4})(?:[.]?Q([1-4])|[.]?H([12])|[.](3|6|9|12))$", re.I
)


def folder_identity(name, registry):
    match = PERIOD_SUFFIX.search(name)
    base = name[: match.start()].strip() if match else name.strip()
    matches = [
        c["id"]
        for c in registry
        if normalized(base)
        in {normalized(c["name"]), *(normalized(a) for a in c.get("aliases", []))}
    ]
    if len(set(matches)) != 1:
        return None, None
    period = None
    if match:
        y = int(match[1]) % 100
        m = (
            int(match[2]) * 3
            if match[2]
            else int(match[3]) * 6 if match[3] else int(match[4])
        )
        period = f"FY{y:02d}.{m}"
    return matches[0], period


OUTSIDE_FOLDER = "不在企业文件夹内，已跳过"


def assign_company(parts, registry):
    hits = [folder_identity(p, registry) for p in parts]
    hits = [h for h in hits if h[0]]
    companies = {h[0] for h in hits}
    periods = {h[1] for h in hits if h[1]}
    if len(companies) != 1:
        if companies:
            return None, None, "目录内包含多个企业名，需人工分配"
        named = [p for p in parts if PERIOD_SUFFIX.search(p)]
        if not named:
            return None, None, OUTSIDE_FOLDER
        base = PERIOD_SUFFIX.sub("", named[-1]).strip()
        if not base:
            return None, None, OUTSIDE_FOLDER
        return None, None, f"未登记企业：{base}，先登记再导入"
    if len(periods) > 1:
        return next(iter(companies)), None, "目录期间冲突，需人工确认"
    return next(iter(companies)), next(iter(periods), None), None


@dataclass(frozen=True)
class Period:
    year: int
    month: int

    def __post_init__(self):
        if not 2000 <= self.year <= 2099 or self.month not in [3, 6, 9, 12]:
            raise ValueError("期间应为 FYxx.3/6/9/12")

    @classmethod
    def parse(cls, text):
        m = re.fullmatch(
            r"FY(\d{2}|\d{4})(?:[.]?(?:Q([1-4]))|[.](3|6|9|12))", text, re.I
        )
        if not m:
            raise ValueError("期间格式不正确")
        return cls(2000 + int(m[1]) % 100, int(m[2]) * 3 if m[2] else int(m[3]))

    @property
    def label(self):
        return f"FY{self.year%100:02d}.{self.month}"

    @property
    def ytd_label(self):
        return f"FY{self.year%100:02d}.1-{self.month}"

    @property
    def end(self):
        return date(
            self.year, self.month, calendar.monthrange(self.year, self.month)[1]
        ).isoformat()

    @property
    def start(self):
        return f"{self.year}-01-01"

    @property
    def quarter_start(self):
        return f"{self.year}-{self.month-2:02d}-01"


def number(value):
    if isinstance(value, bool) or value is None:
        return None
    text = str(value).strip().replace(",", "").replace("，", "").replace("−", "-")
    if re.fullmatch(r"\([\d.]+\)", text):
        text = "-" + text[1:-1]
    if not re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)", text):
        return None
    v = Decimal(text)
    return v if v.is_finite() else None


def convert_to_millions(value, currency, unit, fx):
    if currency not in fx:
        raise ValueError("缺少币种汇率")
    v = number(value)
    u = number(unit)
    r = number(fx[currency])
    if v is None or u is None or r is None or u <= 0 or r <= 0:
        raise ValueError("数值、单位或汇率无效")
    return v * u * r / Decimal("1000000")


FIELD_ALIASES = {
    "净盈亏": "净利润",
    "净亏损": "净利润",
    "净溢利": "净利润",
    "期内溢利": "净利润",
    "期间费用合计": "期间费用合计",
    "成本费用合计": "总成本费用",
}


def canonical_field(name):
    """Fold common report wording into one stored field name."""
    return FIELD_ALIASES.get(str(name).strip(), str(name).strip())


def basis_months(period, basis=None):
    value = (basis or {}).get("months")
    return int(value) if value else period.month


def validate_facts(facts, period, basis=None):
    """Reject silent period/scope changes and missing-as-zero conversions."""
    expected_start = (basis or {}).get("start") or period.start
    errors = []
    scopes = {f.get("scope") for f in facts if f.get("state") == "approved"}
    if len(scopes) > 1:
        errors.append("本次计算混用了不同合并范围")
    for f in facts:
        prefix = f.get("field", "未命名字段")
        if f.get("state") != "approved":
            errors.append(prefix + "尚未复核")
            continue
        if not f.get("source") or not f.get("reason"):
            errors.append(prefix + "缺少来源或确认依据")
        if number(f.get("value")) is None:
            errors.append(prefix + "没有有效数值；缺失不能置零")
        if not f.get("scope") or f["scope"] == "未知":
            errors.append(prefix + "合并范围未确认")
        if f.get("end") != period.end:
            errors.append(prefix + "期末日期不符")
        if f.get("kind") == "flow" and f.get("start") != expected_start:
            detail = "不是本年累计数" if not (basis or {}).get("start") else "不是本计算覆盖期间"
            errors.append(prefix + detail + "；请先完成期间桥接")
        if f.get("kind") not in ["stock", "flow"]:
            errors.append(prefix + "缺少时点／期间属性")
        if number(f.get("sign_multiplier", 1)) not in [Decimal(1), Decimal(-1)]:
            errors.append(prefix + "方向转换仅允许1或-1")
    return errors


def bridge(segments, start, end):
    """Sum nonoverlapping complete adjacent flow periods; never stock balances."""
    from datetime import timedelta

    if not segments:
        raise ValueError("没有期间数据")
    ordered = sorted(segments, key=lambda x: x["start"])
    cursor = date.fromisoformat(start)
    total = Decimal(0)
    identity = {
        (
            x["currency"],
            str(x["unit"]),
            x["scope"],
            x["field"],
            str(x.get("sign_multiplier", 1)),
        )
        for x in ordered
    }
    if len(identity) != 1:
        raise ValueError("合并范围、币种、单位或字段不同，不能相加")
    for x in ordered:
        if x.get("kind") != "flow" or date.fromisoformat(x["start"]) != cursor:
            raise ValueError("期间缺口、重叠或时点数据，不能相加")
        last = date.fromisoformat(x["end"])
        if last < cursor:
            raise ValueError("期间倒置")
        v = number(x["value"])
        if v is None:
            raise ValueError("期间值缺失")
        total += v
        cursor = last + timedelta(days=1)
    if cursor != date.fromisoformat(end) + timedelta(days=1):
        raise ValueError("期间未覆盖目标累计区间")
    return total


def quarter_from_ytd(current, previous):
    from datetime import timedelta

    for k in ["field", "currency", "unit", "scope", "start"]:
        if current[k] != previous[k]:
            raise ValueError("累计口径不同，不能作差")
    if current.get("kind") != "flow" or previous.get("kind") != "flow":
        raise ValueError("仅流量可用累计差分")
    if previous["end"] >= current["end"]:
        raise ValueError("累计期间顺序错误")
    return {
        **current,
        "start": (date.fromisoformat(previous["end"]) + timedelta(days=1)).isoformat(),
        "value": str(number(current["value"]) - number(previous["value"])),
        "formula": "本期累计 - 前期累计",
    }


METRICS = {
    "funds": "资金",
    "operating_monthly": "月均经营现金净流出",
    "expense_monthly": "月均费用消耗",
    "burn": "Cash burn month",
    "borrowings": "长短期借款",
    "net_assets": "净资产",
    "revenue": "收入累计",
    "profit": "利润累计",
}
DEFAULT_COMPONENTS = {
    "funds": [
        "货币资金",
        "交易性金融资产",
        "以公允价值计量且其变动计入当期损益的金融资产",
        "短期投资",
    ],
    "expenses": ["销售费用", "管理费用", "研发费用", "财务费用"],
    "borrowings": ["短期借款", "长期借款"],
    "investments": ["长期股权投资", "其他权益工具投资"],
}


def fact_amount(fact, fx):
    """Recalculate an explicit aggregation from its original source amounts."""
    parts = fact.get("bridge_segments", [])
    if parts:
        return sum((fact_amount(s, fx) * number(s.get("coefficient", 1)) for s in parts), Decimal(0))
    return convert_to_millions(fact["value"], fact["currency"], fact["unit"], fx) * number(fact.get("sign_multiplier", 1))


def compute(facts, period, fx, components=None, basis=None):
    components = {**DEFAULT_COMPONENTS, **(components or {})}
    months = basis_months(period, basis)
    values = {}
    formulas = {}
    issues = []
    fieldids = {}
    for f in facts:
        err = validate_facts([f], period, basis)
        if err:
            issues.extend(err)
            continue
        key = canonical_field(f["field"])
        if key in values:
            raise ValueError(
                "同一字段存在多个已确认值：" + key + "，请明确选择或先合并"
            )
        values[key] = fact_amount(f, fx)
        fieldids[key] = f["id"]
    scopes = {f.get("scope") for f in facts if f.get("state") == "approved"}
    if len(scopes) > 1:
        raise ValueError("不同合并范围不能在一份报告中混用")
    result = {}

    def make(key, keys, fn, expression):
        missing = [k for k in keys if k not in values] if keys else [METRICS[key] + "组成科目"]
        result[key] = {
            "label": METRICS[key],
            "value": None if missing else str(fn([values[k] for k in keys])),
            "missing": missing,
            "expression": expression,
            "inputs": [fieldids[k] for k in keys if k in fieldids],
        }

    def make_partial(key, keys, fn, expression):
        """组成科目按明细表口径汇总：表里没有的行视为零，但把用到和缺席的都写明。"""
        present = [k for k in keys if k in values]
        absent = [k for k in keys if k not in values]
        result[key] = {
            "label": METRICS[key],
            "value": str(fn([values[k] for k in present])) if present else None,
            "missing": [METRICS[key] + "组成科目"] if not present else [],
            "expression": expression,
            "used": present,
            "absent": absent,
            "inputs": [fieldids[k] for k in present],
        }

    make_partial("funds", components["funds"], sum, " + ".join(components["funds"]))
    make(
        "operating_monthly",
        ["经营活动产生的现金流量净额"],
        lambda v: v[0] / months,
        f"经营活动产生的现金流量净额 / {months}个月",
    )
    # Expense source keeps its accounting sign. A negative finance expense remains income.
    expenses_monthly = components.get("expenses_monthly") or components["expenses"]
    make_partial(
        "expense_monthly",
        expenses_monthly,
        lambda v: -sum(v) / months,
        "-(" + " + ".join(expenses_monthly) + f") / {months}个月",
    )
    make_partial(
        "borrowings",
        components["borrowings"],
        lambda v: -sum(v),
        "-(" + " + ".join(components["borrowings"]) + ")",
    )
    if "所有者权益合计" in values:
        make("net_assets", ["所有者权益合计"], lambda v: v[0], "所有者权益合计")
    else:
        make(
            "net_assets",
            ["资产总计", "负债合计"],
            lambda v: v[0] - v[1],
            "资产总计 - 负债合计",
        )
    make("revenue", ["营业收入"], lambda v: v[0], "营业收入")
    make("profit", ["净利润"], lambda v: v[0], "净利润")
    required = ["funds", "operating_monthly", "expense_monthly"]
    available = [Decimal(result[k]['value']) for k in required[1:] if result[k]['value'] is not None]
    missing = ['funds'] if result['funds']['value'] is None else []
    if not available:
        missing.append('月均经营现金净流出或费用消耗')
    burn = None
    if not missing:
        denominator = min(available)
        if denominator < 0:
            burn = str(-Decimal(result["funds"]["value"]) / denominator)
        else:
            missing = ["月均消耗不为负，不适用现金耗尽月数"]
    result["burn"] = {
        "label": METRICS["burn"],
        "value": burn,
        "missing": missing,
        "expression": "-资金 / MIN(月均经营现金净流出, 月均费用消耗)",
        "inputs": required,
    }
    return {
        "period": period.label,
        "currency": "CNY",
        "unit": "百万元",
        "months": months,
        "basis": basis or {"months": period.month, "start": period.start, "end": period.end},
        "metrics": result,
        "issues": issues,
    }
