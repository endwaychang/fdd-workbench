"""Evidence-bound first drafts, deliberately separated from numeric report generation."""

from decimal import Decimal
from .domain import Period, compute, fact_amount, canonical_field, basis_months
from .provenance import period_recipe
from . import materials as materials_mod

Z = Decimal("0")


def _n(value, digits=2):
    return f"{value:,.{digits}f}".replace(",", ",")


def draft(company, period, facts, fx, recipe, runway_months=6, materials=()):
    p = Period.parse(period)
    current = [
        f for f in facts
        if f.get("company") == company["id"] and f.get("period") == p.label and f.get("state") == "approved"
    ]
    selected = period_recipe(recipe, p.label)
    basis = selected.get("basis")
    values = compute(current, p, fx, selected.get("components"), basis=basis)["metrics"]
    months = basis_months(p, basis)

    def metric(key):
        value = values[key]["value"]
        return Decimal(value) if value not in (None, "") else None

    def field(name):
        rows = [f for f in current if canonical_field(f.get("field")) == name]
        return sum((fact_amount(f, fx) for f in rows), Z) if rows else None

    def span():
        if not basis or not basis.get("start"):
            return f"1—{p.month}月"
        start = basis["start"]
        start_year, start_month = int(start[:4]), int(start[5:7])
        if start_year != p.year:
            return f"{start_year}年{start_month}月—{p.year}年{p.month}月"
        return f"{start_month}—{p.month}月"

    items = []

    def add(text, asks, keys):
        items.append({
            "风险提示草稿": text,
            "补充资料草稿": asks,
            "依据": [
                {"指标": values[k]["label"], "数值": values[k]["value"], "取数记录": values[k]["inputs"]}
                for k in keys if k in values
            ],
        })

    funds = metric("funds")
    burn = metric("burn")
    ocf = metric("operating_monthly")
    expense = metric("expense_monthly")
    if funds is not None and burn is not None:
        text = (
            f"期末资金{_n(funds)}百万元；{span()}经营现金净流出{_n(abs(ocf or Z) * months)}百万元，"
            f"月均{_n(abs(ocf or Z))}百万元，按累计消耗测算约可覆盖{_n(burn, 1)}个月。"
        )
        asks = "请提供未来12个月资金计划、已确定融资的到账时间，以及受限或不可随时动用资金余额。"
        add(text, asks, ["funds", "burn"])

    borrow = metric("borrowings")
    short = field("短期借款")
    long = field("长期借款")
    if borrow is not None and abs(borrow) > 0:
        cover = (funds / short * 100) if funds is not None and short and short > 0 else None
        text = f"长短期借款合计{_n(abs(borrow))}百万元"
        if short is not None:
            text += f"（短期{_n(short)}、长期{_n(long or Z)}）"
        if cover is not None:
            text += f"；期末资金对短期借款覆盖率{_n(cover, 1)}%"
        text += "。"
        asks = "请提供借款到期日、续贷或展期安排、利率，以及尚未使用的授信额度。"
        add(text, asks, ["borrowings"])

    revenue = metric("revenue")
    profit = metric("profit")
    cost = field("营业成本")
    if revenue is not None and revenue != 0:
        gross = revenue - (cost or Z)
        gross_rate = gross / revenue * 100
        net_rate = (profit / revenue * 100) if profit is not None else None
        text = (
            f"{span()}收入{_n(revenue)}百万元，营业成本{_n(abs(cost or Z))}百万元，"
            f"毛利率{_n(gross_rate, 1)}%"
        )
        if profit is not None:
            text += f"；净利润{_n(profit)}百万元，净利率{_n(net_rate, 1)}%"
        if not cost:
            text += "；营业成本为0或未取到，毛利率不可直接比较，需核实成本完整性"
        text += "。"
        asks = "请按产品/业务线提供收入、成本与毛利明细，并说明毛利率变动原因"
        asks += "；营业成本为0或未取到时请说明成本完整性。" if not cost else "。"
        add(text, asks, ["revenue", "profit"])

    expenses = [x for x in ("销售费用", "管理费用", "研发费用", "财务费用") if field(x) is not None]
    if expenses and revenue not in (None, 0):
        total = sum((abs(field(x)) for x in expenses), Z)
        rd = abs(field("研发费用") or Z)
        text = f"四费合计{_n(total)}百万元，占收入{_n(total / revenue * 100, 1)}%"
        if rd:
            text += f"；其中研发费用{_n(rd)}百万元，占收入{_n(rd / revenue * 100, 1)}%"
        text += "。"
        add(text, "请提供费用明细及人员编制变化，说明研发投入的资本化与费用化口径。", [])

    ar = field("应收账款")
    if ar is not None and revenue not in (None, 0):
        months_ar = ar / revenue * months
        text = f"期末应收账款{_n(ar)}百万元，占累计收入{_n(ar / revenue * 100, 1)}%，折合约{_n(months_ar, 1)}个月收入。"
        asks = "请提供应收账款账龄、前五大客户余额及期后回款情况。"
        if months_ar >= 6:
            text += "回款周期偏长，需关注坏账与现金流压力。"
        add(text, asks, [])

    prior_label = Period(p.year - 1, p.month).label
    prior = [f for f in facts if f.get("company") == company["id"] and f.get("period") == prior_label and f.get("state") == "approved"]
    if prior and revenue not in (None, 0):
        prev_recipe = period_recipe(recipe, prior_label)
        pm = compute(prior, Period(p.year - 1, p.month), fx, prev_recipe.get("components"), basis=prev_recipe.get("basis"))["metrics"]
        old = Decimal(pm["revenue"]["value"]) if pm["revenue"]["value"] not in (None, "") else None
        if old and old > 0 and revenue < old * Decimal("0.8"):
            add(
                f"1—{p.month}月收入{_n(revenue)}百万元，较上年同期下降{(1 - revenue / old) * 100:.1f}%，需核实客户与业务结构变化。",
                "请提供分业务收入及前五大客户签单、在手订单，解释收入下降原因。",
                ["revenue"],
            )

    missing = [m["label"] for m in values.values() if m["value"] is None]
    material_scan = materials_mod.scan(materials)
    standard = [
        "最新审计报告、审定调整分录及与管理层报表的差异说明",
        "收入按产品/业务线明细、成本与毛利率变动原因",
        "前五大客户收入、占比、本期签单额及期末在手订单",
        "应收、应付、预付、存货明细、账龄及期后回款",
        "借款到期日、续贷/展期安排、授信额度及受限资金",
        "未来12个月资金计划及已确定融资的到账时间",
        "关联方名单、关联交易金额及股东/高管资金往来",
        "四费明细、员工人数与薪酬变化、股份支付及资本化研发",
    ]
    missing_data = []
    material_notes = []
    for label, _keys in materials_mod.CATEGORIES:
        hits = material_scan["hits"].get(label, [])
        missing_data.append({
            "项目": label,
            "状态": "材料中已出现，需人工复核" if hits else "本期材料未见，需向企业索取",
            "材料": [h["文件"] for h in hits],
        })
        if hits:
            material_notes.append({
                "主题": label,
                "文件": hits[0]["文件"],
                "摘录": hits[0]["摘录"],
            })
    for label in ["未来12个月资金计划及融资安排", "四费明细及人员变化"]:
        missing_data.append({"项目": label, "状态": "需向企业索取", "材料": []})
    return {
        "company": company["name"],
        "period": p.label,
        "items": items,
        "standard_asks": standard,
        "missing_data": missing_data,
        "materials": material_scan["files"],
        "material_hits": material_scan["hits"],
        "material_notes": material_notes,
        "coverage_note": "风险提示依据已确认三表及本期企业文件夹内可解析的材料生成；材料中未出现的项目不代表不存在，对外使用前需人工复核。",
        "unavailable": missing,
        "thresholds": {"现金覆盖月数": runway_months, "收入同比下降": "20%（仅筛选）", "应收周转": "6个月（仅提示）"},
    }
