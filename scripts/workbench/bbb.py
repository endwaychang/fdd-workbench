"""Multi-period BBB built from reviewed facts; periods and opening balances are explicit."""

from .domain import Period, DEFAULT_COMPONENTS, validate_facts, canonical_field, basis_months
from .readers import FLOW
from openpyxl.utils import get_column_letter
from .provenance import fact_expression, period_recipe

LABELS = [
    "营业收入",
    "营业成本",
    "毛利",
    "销售费用",
    "管理费用",
    "研发费用",
    "财务费用",
    "总费用",
    "净利润/(亏损)",
    "所得税费用",
    "非经常性项目净额",
    "扣除非经常性项目后净利润(亏损)",
    "收入增长率（同比）%",
    "毛利率%",
    "净利润率%",
    "总费用率%",
    "资产负债率%",
    "销售现金流入%",
    "现金余额",
    "月均费用",
    "月均经营现金净流量",
    "Cash burn",
    "总资产",
    "应收账款及票据",
    "预付账款",
    "存货",
    "对外投资",
    "固定资产及在建工程",
    "无形资产及资本化研发开支",
    "总负债",
    "应付账款及票据",
    "合同负债及预收款项",
    "递延收益",
    "借款",
    "实收资本及资本公积",
    "净资产",
    "现金循环周期",
    "应收账款周转月数",
    "应收及预收账款周转月数",
    "存货周转月数",
    "应付账款递延月数",
    "应付及预付账款递延月数",
]
GROUPS = {
    "应收账款及票据": ["应收账款", "应收票据", "应收款项融资", "合同资产"],
    "预付账款": ["预付账款"],
    "存货": ["存货"],
    "对外投资": ["长期股权投资", "其他权益工具投资"],
    "固定资产及在建工程": ["固定资产", "在建工程"],
    "无形资产及资本化研发开支": ["无形资产", "开发支出"],
    "应付账款及票据": ["应付账款", "应付票据"],
    "合同负债及预收款项": ["合同负债", "预收账款"],
    "递延收益": ["递延收益"],
    "实收资本及资本公积": ["实收资本", "资本公积"],
}


def build(company, facts, fx, recipe):
    components = recipe.get("components", DEFAULT_COMPONENTS)
    issues = []
    fs = [
        f
        for f in facts
        if f.get("company") == company["id"] and f.get("state") == "approved"
    ]
    if not fs:
        raise ValueError("该企业没有已确认数据")
    scopes = {f["scope"] for f in fs}
    if len(scopes) != 1:
        raise ValueError("BBB跨期合并范围不同，需要先确认可比调整")
    refs = {}
    for f in sorted(fs, key=lambda x: (x["period"], x["field"])):
        p = Period.parse(f["period"])
        basis = period_recipe(recipe, p.label).get("basis")
        errors = validate_facts([f], p, basis)
        if errors:
            issues.extend(errors)
            continue
        key = (p.label, canonical_field(f["field"]))
        if key in refs:
            raise ValueError("同期间字段重复")
        refs[key] = "(" + fact_expression(f, fx) + ")"
    periods = sorted(
        {Period.parse(f["period"]) for f in fs},
        key=lambda p: (p.year, p.month),
        reverse=True,
    )
    terms = []
    for p in periods:
        previous = next(
            (x for x in periods if x.year == p.year and x.month == p.month - 3), None
        )
        selected = period_recipe(recipe, p.label)
        basis = selected.get("basis") or {}
        months = basis_months(p, basis)
        terms.append(
            {
                "period": p,
                "quarter": False,
                "previous": None,
                "label": basis.get("label") or p.ytd_label,
                "months": months,
            }
        )
        if p.month > 3 and previous and not basis:
            terms.append(
                {
                    "period": p,
                    "quarter": True,
                    "previous": previous,
                    "label": f"FY{p.year%100:02d}Q{p.month//3}",
                    "months": 3,
                }
            )
    summary = {
        "name": "年度汇总简表",
        "rows": [
            [company["name"]] + [None] * len(terms),
            ["人民币 百万元"] + [t["label"] for t in terms],
        ]
        + [[label] + [None] * len(terms) for label in LABELS],
        "formulas": {},
    }
    rows = {label: i + 3 for i, label in enumerate(LABELS)}
    formulas = summary["formulas"]
    missing = []

    def reference(t, field, at=None):
        p = at or t["period"]
        current = refs.get((p.label, field))
        if not at and field in FLOW and t["quarter"]:
            prior = refs.get((t["previous"].label, field))
            return "(" + current + "-" + prior + ")" if current and prior else None
        return current

    for col, t in enumerate(terms, 2):
        letter = get_column_letter(col)
        p = t["period"]
        selected = period_recipe(recipe, p.label)
        components = selected.get("components", DEFAULT_COMPONENTS)
        if len(periods) > 1 and p.label not in recipe.get("periods", {}):
            raise ValueError(
                p.label
                + "尚未确认该期间的企业口径，请在企业与口径页按期间保存，避免本期规则覆盖历史"
            )

        def local(label):
            return letter + str(rows[label])

        def formula(label, expr, dependencies=()):
            if expr and all(local(d) in formulas for d in dependencies):
                formulas[local(label)] = "=" + expr
            else:
                missing.append(t["label"] + "：" + label)

        def total(fields, at=None):
            values = [v for v in (reference(t, f, at) for f in fields) if v]
            return "+".join(values) if values else None

        def strict_total(fields, at=None):
            if not fields:
                return None
            values = [reference(t, f, at) for f in fields]
            return "+".join(values) if all(values) else None

        for label, field, sign in [
            ("营业收入", "营业收入", 1),
            ("营业成本", "营业成本", -1),
            ("净利润/(亏损)", "净利润", 1),
            ("所得税费用", "所得税费用", -1),
            ("总资产", "资产总计", 1),
            ("总负债", "负债合计", -1),
        ] + [(x, x, -1) for x in ["销售费用", "管理费用", "研发费用", "财务费用"]]:
            ref = reference(t, field)
            formula(label, ("" if sign == 1 else "-") + ref if ref else None)
        formula(
            "毛利",
            f'SUM({local("营业收入")}:{local("营业成本")})',
            ["营业收入", "营业成本"],
        )
        formula(
            "总费用",
            "-(" + strict_total(components["expenses"]) + ")"
            if strict_total(components["expenses"])
            else None,
            (),
        )
        core_fields = components.get("expenses_core") or components["expenses"]
        core = strict_total(core_fields)
        tax = reference(t, "税金及附加")
        if core:
            parts = [local("毛利")]
            dependencies = ["毛利"]
            if "所得税费用" in formulas:
                parts.append(local("所得税费用"))
                dependencies.append("所得税费用")
            parts.append("-(" + core + ")")
            if tax:
                parts.append("-(" + tax + ")")
            formula(
                "扣除非经常性项目后净利润(亏损)",
                "+".join(parts),
                dependencies,
            )
        formula(
            "非经常性项目净额",
            local("净利润/(亏损)") + "-" + local("扣除非经常性项目后净利润(亏损)"),
            ["净利润/(亏损)", "扣除非经常性项目后净利润(亏损)"],
        )
        prior = next(
            (
                x
                for x in terms
                if x["period"].year == p.year - 1
                and x["period"].month == p.month
                and x["quarter"] == t["quarter"]
            ),
            None,
        )
        if prior:
            other = get_column_letter(terms.index(prior) + 2) + str(rows["营业收入"])
            formula(
                "收入增长率（同比）%",
                f'IFERROR({local("营业收入")}/{other}-1,"n.a.")',
                ["营业收入"],
            )
        for label, num, den, negative in [
            ("毛利率%", "毛利", "营业收入", False),
            ("净利润率%", "净利润/(亏损)", "营业收入", False),
            ("总费用率%", "总费用", "营业收入", False),
            ("资产负债率%", "总负债", "总资产", True),
        ]:
            formula(
                label,
                f'IFERROR({"-" if negative else ""}{local(num)}/{local(den)},"n.a.")',
                [num, den],
            )
        cashin = reference(t, "销售商品、提供劳务收到的现金")
        formula(
            "销售现金流入%",
            f'IFERROR({cashin}/{local("营业收入")},"n.a.")' if cashin else None,
            ["营业收入"],
        )
        formula("现金余额", total(components["funds"]))
        monthly_expenses = components.get("expenses_monthly") or components["expenses"]
        monthly_total = strict_total(monthly_expenses)
        formula(
            "月均费用",
            "-(" + monthly_total + ")/" + str(t["months"]) if monthly_total else None,
            [],
        )
        ocf = reference(t, "经营活动产生的现金流量净额")
        formula("月均经营现金净流量", ocf + "/" + str(t["months"]) if ocf else None)
        denominator = (
            "MIN(" + local("月均费用") + "," + local("月均经营现金净流量") + ")"
        )
        formula(
            "Cash burn",
            f'IF({denominator}<0,-{local("现金余额")}/{denominator},"n.a.")',
            ["现金余额", "月均费用", "月均经营现金净流量"],
        )
        negative = {
            "应付账款及票据",
            "合同负债及预收款项",
            "递延收益",
            "实收资本及资本公积",
        }
        for label, fields in GROUPS.items():
            if label == "对外投资":
                fields = components.get("investments", fields)
            expression = total(fields)
            formula(
                label,
                (
                    ("-(" + expression + ")" if label in negative else expression)
                    if expression
                    else None
                ),
            )
        borrow = total(components["borrowings"])
        formula("借款", "-(" + borrow + ")" if borrow else None)
        eq = reference(t, "所有者权益合计")
        if eq:
            formula("净资产", eq)
        else:
            formula(
                "净资产", local("总资产") + "+" + local("总负债"), ["总资产", "总负债"]
            )
        opening = (
            t["previous"]
            if t["quarter"]
            else next(
                (x for x in periods if x.year == p.year - 1 and x.month == 12), None
            )
        )
        if opening:
            ar0 = total(GROUPS["应收账款及票据"], opening)
            inv0 = total(["存货"], opening)
            ap0 = total(GROUPS["应付账款及票据"], opening)
            adv0 = total(GROUPS["合同负债及预收款项"], opening)
            pre0 = total(["预付账款"], opening)
            for label, expr, deps in [
                (
                    "应收账款周转月数",
                    (
                        f'{t["months"]}*AVERAGE({local("应收账款及票据")},{ar0})/{local("营业收入")}'
                        if ar0
                        else None
                    ),
                    ["应收账款及票据", "营业收入"],
                ),
                (
                    "应收及预收账款周转月数",
                    (
                        f'{t["months"]}*AVERAGE({local("应收账款及票据")}+{local("合同负债及预收款项")},({ar0})-({adv0}))/{local("营业收入")}'
                        if ar0 and adv0
                        else None
                    ),
                    ["应收账款及票据", "合同负债及预收款项", "营业收入"],
                ),
                (
                    "存货周转月数",
                    (
                        f'{t["months"]}*AVERAGE({local("存货")},{inv0})/(-{local("营业成本")})'
                        if inv0
                        else None
                    ),
                    ["存货", "营业成本"],
                ),
                (
                    "应付账款递延月数",
                    (
                        f'{t["months"]}*AVERAGE({local("应付账款及票据")},-({ap0}))/(-{local("营业成本")})'
                        if ap0
                        else None
                    ),
                    ["应付账款及票据", "营业成本"],
                ),
                (
                    "应付及预付账款递延月数",
                    (
                        f'{t["months"]}*AVERAGE({local("应付账款及票据")}+{local("预付账款")},-({ap0})+({pre0}))/(-{local("营业成本")})'
                        if ap0 and pre0
                        else None
                    ),
                    ["应付账款及票据", "预付账款", "营业成本"],
                ),
            ]:
                formula(label, "IFERROR(" + expr + ',"n.a.")' if expr else None, deps)
            cycle = [
                local(x)
                for x in [
                    "应收及预收账款周转月数",
                    "存货周转月数",
                    "应付及预付账款递延月数",
                ]
            ]
            formula(
                "现金循环周期",
                "IF(COUNT(" + ",".join(cycle) + ")=3," + "+".join(cycle) + ',"n.a.")',
                ["应收及预收账款周转月数", "存货周转月数", "应付及预付账款递延月数"],
            )
        else:
            issues.append(t["label"] + "缺少已确认期初，周转指标留空")
    basis = {
        "name": "当前数据口径",
        "rows": [
            ["字段", "口径或复核事项"],
            ["资金", " + ".join(components["funds"])],
            ["总费用", " - (" + " + ".join(components["expenses"]) + ")"],
            ["借款", " - (" + " + ".join(components["borrowings"]) + ")"],
            [
                "非经常性项目净额",
                "净利润减经营性净利润的分析残差，非监管扣非定义；需结合明细复核",
            ],
            ["期初", "累计期取上一年12月末；单季度取上一季末。缺失不置零。"],
            ["期间", "仅同币种单位范围的累计数可以作差生成单季度；时点余额不相减。"],
            [
                "费用与负债符号",
                "源表保留原数；BBB费用、负债及资本呈负值。财务费用为负时反转为正收益。",
            ],
            ["当前规则依据", recipe.get("note", "默认口径，需确认适用性")],
        ]
        + [["待补充取数", x] for x in sorted(set(missing))]
        + [["复核事项", x] for x in sorted(set(issues))],
        "formulas": {},
    }
    for p in periods:
        selected = period_recipe(recipe, p.label)
        period_basis = selected.get("basis") or {}
        basis["rows"].append(
            [
                p.label + "适用口径",
                str(selected.get("components", DEFAULT_COMPONENTS))
                + "；"
                + selected.get("note", "未确认默认口径")
                + (
                    f"；计算覆盖{period_basis.get('start')}至{period_basis.get('end')}，按{basis_months(p, period_basis)}个月平均"
                    if period_basis
                    else ""
                ),
            ]
        )
    return [summary, basis]
