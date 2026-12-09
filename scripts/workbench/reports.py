"""Report-specific plans. Excel adapter executes them only on a new copy."""

from pathlib import Path
import json, hashlib, re
from decimal import Decimal, ROUND_HALF_UP
from .domain import Period, compute, normalized, DEFAULT_COMPONENTS, fact_amount, canonical_field
from .store import ROOT, uid
from .provenance import fact_expression, period_recipe, numeric


def profit_note(facts, fx, rule):
    """A company-disclosed result or an explicitly reviewed set of adjustments."""
    if not rule:
        return None
    indexed = {canonical_field(f["field"]): f for f in facts}
    field = rule.get("field")
    needed = [field] if field else ["净利润", *rule.get("adjustments", {})]
    if any(name not in indexed for name in needed):
        return None
    base = indexed[field or "净利润"]
    amount = fact_amount(base, fx)
    expression = "(" + fact_expression(base, fx) + ")"
    for name, weight in ({} if field else rule.get("adjustments", {})).items():
        amount -= fact_amount(indexed[name], fx) * Decimal(str(weight))
        expression += "-(" + fact_expression(indexed[name], fx) + ")*(" + numeric(weight) + ")"
    label = rule["label"]
    quoted = label.replace('"', '""')
    formula = f'="{quoted}"&IF(({expression})<0,"亏损","盈利")&TEXT(ABS({expression}),"0.00")&"M"'
    return {"text": label + ("亏损" if amount < 0 else "盈利") + f"{abs(amount).quantize(Decimal('.01'),rounding=ROUND_HALF_UP):.2f}M",
            "formula": formula, "basis": rule, "amount": str(amount)}

REPORTS = {
    "control": {
        "name": "CR / FR 底稿",
        "description": "在Control List副本中增加期间，填入已复核数及计算公式",
    },
    "bbb": {
        "name": "BBB Report",
        "description": "按已复核数据生成多期年度汇总简表、计算过程及当前数据口径",
    },
}


def report_end(sheet):
    """The contiguous company table ends before notes, IPO and other tail sections."""
    row = 3
    while row <= sheet.max_row and str(sheet.cell(row, 2).value or "").strip():
        if str(sheet.cell(row, 1).value or "").strip().startswith("<"):
            break
        row += 1
    if row == 3:
        raise ValueError(sheet.title + "第3行未找到主体企业表")
    return row - 1


def plain_number_format(value):
    value = re.sub(r"\[\$[^\]]*\]", "", value)
    return re.sub(r"\\?[¥￥€$£]", "", value)


def effective_number_format(cell):
    if cell._style is None:
        row = cell.parent.row_dimensions.get(cell.row)
        if row and row.has_style:
            return row.number_format
        column = next((d for d in cell.parent.column_dimensions.values()
                       if d.min and d.min <= cell.column <= (d.max or d.min) and d.has_style), None)
        if column:
            return column.number_format
        return "General"
    return cell.number_format


def inspect_control(path, target):
    import openpyxl

    p = Period.parse(target)
    w = openpyxl.load_workbook(path, read_only=False, data_only=False)
    result = {
        "path": str(path),
        "sha256": hashlib.sha256(Path(path).read_bytes()).hexdigest(),
        "period": p.label,
        "sheets": [],
        "issues": [],
        "history": {},
    }
    for name, width, pattern in [
        ("Cash Report", 7, "资金"),
        ("Revenue Report", 4, "收入累计"),
        ("Profit Report", 4, "利润累计"),
    ]:
        if name not in w:
            raise ValueError("缺少工作表：" + name)
        s = w[name]
        headers = {c.column: str(c.value or "") for c in s[2]}
        candidates = [
            col
            for col, title in headers.items()
            if (p.label in title if name == "Cash Report" else p.ytd_label in title)
            and pattern in title
        ]
        if len(candidates) > 1:
            raise ValueError(name + "存在重复期间列")
        old = [
            col
            for col, title in headers.items()
            if pattern in title and re.search(r"FY\d{2}[.]", title)
        ]
        if not old:
            raise ValueError(name + "没有可参考的历史期间块")
        start = candidates[0] if candidates else min(old)
        source = start if candidates else min(old)
        merge = next(
            (
                str(m)
                for m in s.merged_cells.ranges
                if m.min_row == 1 and m.min_col == source
            ),
            None,
        )
        if merge:
            actual = next(
                m.max_col - m.min_col + 1
                for m in s.merged_cells.ranges
                if str(m) == merge
            )
            if actual != width:
                raise ValueError(name + f"历史块宽度为{actual}，不能套用{width}列规则")
        end = report_end(s)
        entry = {
            "sheet": name,
            "width": width,
            "exists": bool(candidates),
            "source_start": source,
            "headers": {str(c): headers[c] for c in range(source, source + width)},
            "merge": merge,
            "rows": s.max_row,
            "report_end": end,
            "company_names": [str(s.cell(r, 2).value).strip() for r in range(3, end + 1)],
            "number_formats": {
                cell.coordinate: plain_number_format(effective_number_format(cell))
                for row in s.iter_rows(min_row=3, max_row=end)
                for cell in row
                if "财报收集进度" not in headers.get(cell.column, "")
                and plain_number_format(effective_number_format(cell)) != effective_number_format(cell)
            },
        }
        if name == "Cash Report":
            progress = [c for c, t in headers.items() if t == p.label + "财报收集进度"]
            if len(progress) > 1:
                raise ValueError("收集进度列重复")
            entry["progress_exists"] = bool(progress)
        # Record broken formulas; preserve historical cells, do not transplant bad dependencies.
        for row in s.iter_rows(min_row=3, min_col=source, max_col=source + width - 1):
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    if (
                        "#REF!" in c.value
                        or name == "Profit Report"
                        and c.column == source + 1
                        and re.search(r"\b[BC]" + str(c.row) + r"\b", c.value)
                    ):
                        result["issues"].append(
                            {
                                "sheet": name,
                                "cell": c.coordinate,
                                "formula": c.value,
                                "issue": "历史公式引用异常；仅新增期间采用字段定位公式，历史保持原样",
                            }
                        )
        result["sheets"].append(entry)
        phrases = ({'funds':'资金','operating_monthly':'月均经营现金','expense_monthly':'月均费用','borrowings':'长短期借款','net_assets':'净资产'} if name=='Cash Report' else {'revenue':'收入累计'} if name=='Revenue Report' else {'profit':'利润累计'})
        for key,phrase in phrases.items():
            columns=[]
            for col,title in headers.items():
                match=re.search(r'FY(\d{2})\.(?:1-)?(\d{1,2})',title)
                if not match or phrase not in title:continue
                stamp=(2000+int(match[1]),int(match[2]))
                if stamp < (p.year,p.month):columns.append((stamp,col))
            columns.sort(reverse=True)
            for row in range(3,end+1):
                company=normalized(s.cell(row,2).value)
                if not company or company=='none':continue
                records=[{'period':f'FY{stamp[0]%100:02d}.{stamp[1]}','sheet':name,'cell':s.cell(row,col).coordinate,'value':s.cell(row,col).value} for stamp,col in columns[:3]]
                present=[x for x in records if x['value'] not in (None,'')]
                result['history'].setdefault(company,{})[key]={'continuous_missing':len(present)>=2 and all(str(x['value']).strip()=='无数据' for x in present),'records':records}
    w.close()
    return result


def make_plan(kind, target, companies, facts, fx, recipes, template=None, include_missing=False):
    period = Period.parse(target)
    if kind not in REPORTS:
        raise ValueError("未注册的报告类型")
    plan = {
        "id": uid(),
        "kind": kind,
        "period": period.label,
        "month": period.month,
        "year": period.year,
        "fx": fx,
        "template": template,
        "companies": [],
        "facts": [],
        "issues": [],
    }
    if kind == "control":
        plan["template_check"] = inspect_control(template, target)
    for company in companies:
        if kind == "control":
            names = {normalized(n) for n in [company["name"], *company.get("aliases", [])]}
            if not all(names & {normalized(n) for n in spec["company_names"]}
                       for spec in plan["template_check"]["sheets"]):
                plan.setdefault("excluded_companies", []).append(company["name"])
                continue
        fs = [
            f
            for f in facts
            if f.get("company") == company["id"]
            and f.get("period") == period.label
            and f.get("state") == "approved"
        ]
        if not fs and not include_missing:
            continue
        selected_recipe = period_recipe(recipes.get(company["id"], {}), period.label)
        components = selected_recipe.get("components", DEFAULT_COMPONENTS)
        basis = selected_recipe.get("basis")
        calculated = compute(fs, period, fx, components, basis=basis)
        notes = selected_recipe.get("report_notes", {})
        profit_comment = profit_note(fs, fx, selected_recipe.get("profit_note"))
        if profit_comment and notes.get("Profit Report"):
            suffix = "；" + notes["Profit Report"]
            profit_comment["text"] += suffix
            profit_comment["formula"] += '&"' + suffix.replace('"', '""') + '"'
        history = plan.get('template_check',{}).get('history',{})
        historical = next((history[normalized(name)] for name in [company['name'],*company.get('aliases',[])] if normalized(name) in history),{})
        statuses={}
        for key,record in historical.items():
            if record['continuous_missing']:
                statuses[key]={**record,'message':'历史持续无数据，本期新增披露' if calculated['metrics'][key]['value'] is not None else '历史持续无数据，本期仍未披露'}
        plan["companies"].append(
            {
                "id": company["id"],
                "name": company["name"],
                "aliases": company.get("aliases", []),
                "components": components,
                "basis": calculated["basis"],
                "result": calculated,
                "report_notes": notes,
                "profit_note": profit_comment,
                "history_status": statuses,
            }
        )
        plan["facts"].extend(fs)
    if not plan["companies"]:
        raise ValueError("当前期间没有已复核数据，请先在取数复核页确认")
    if kind == "bbb" and len(plan["companies"]) != 1:
        raise ValueError("BBB每个文件对应一家企业；请选择一家，期间可分批追加")
    return plan


def bind_bbb_template(plan, recipe):
    """Bind reviewed cell expressions to the source sheet; Excel keeps the template styles."""
    import openpyxl

    config = period_recipe(recipe, plan["period"]).get("bbb_template")
    if not config or not plan.get("template"):
        return False
    book = openpyxl.load_workbook(plan["template"], data_only=False)
    sheet = book["年度汇总简表"]
    target=Period.parse(plan['period'])
    def header_period(text):
        match=re.fullmatch(r'FY(\d{2})(?:\.1-(3|6|9|12)|H([12])|Q([1-4]))?',str(text))
        if not match:return None
        month=int(match[2]) if match[2] else int(match[3])*6 if match[3] else int(match[4])*3 if match[4] else 12
        return Period(2000+int(match[1]),month)
    configured=header_period(config['headers'].get('B2'))
    actual=header_period(sheet['B2'].value)
    annual=target.month==12 and configured==Period(target.year,9)
    headers=config['headers']
    if annual:
        from copy import deepcopy
        config=deepcopy(config)
        if actual==target:
            from openpyxl.utils.cell import coordinate_from_string,column_index_from_string,get_column_letter
            headers={get_column_letter(column_index_from_string(coordinate_from_string(a)[0])+2)+str(coordinate_from_string(a)[1]):v for a,v in headers.items()}
        elif actual==configured:plan['bbb_insert']={'start':2,'width':2}
        else:raise ValueError('年度BBB需要同年1—9月累计与第三季度历史列')
        # Current annual formulas use prior year-end; Q4 uses the nine-month cumulative.
        for address,item in config['cells'].items():
            if address.startswith('B'):
                item['formula']=re.sub(r'^=9(?=[*/])','=12',re.sub(r'/9(?!\d)','/12',re.sub(r'\bG(\d+)\b',r'I\1',item['formula'])))
            elif address.startswith('C'):
                item['formula']=re.sub(r'\bE(\d+)\b',r'D\1',re.sub(r'\b(D\d+)\*6(?!\d)',r'\1*9',item['formula']))
        if '收入' in str(sheet['A11'].value) and any(word in str(sheet['A11'].value) for word in ['增长','同比']):
            for address,previous in [('B11','I3'),('C11','J3')]:
                current=address[0]+'3'
                config['cells'][address]={'label':sheet['A11'].value,'formula':f'=IFERROR(({current}-{previous})/{previous},"n.a.")'}
        year=f'FY{target.year%100:02d}'
        values={}
        source_columns=['D','E'] if actual==target else ['B','C']
        for row in range(1,sheet.max_row+1):
            for col,source_col in zip(['B','C'],source_columns):
                value=sheet[f'{source_col}{row}'].value
                if value=='管理层数据':values[f'{col}{row}']=value
                elif value==configured.label:values[f'{col}{row}']=target.label
                elif header_period(value)==configured:
                    values[f'{col}{row}']=year if col=='B' else year+'Q4'
        plan['template_headers']=values
    elif configured!=target or actual!=target:
        raise ValueError(f'BBB模板期间为{sheet["B2"].value}，目标为{plan["period"]}；请配置对应期间的模板列')
    for address, expected in headers.items():
        if sheet[address].value != expected:
            raise ValueError(f"BBB模板 {address} 应为 {expected}，请选择对应期间模板")
    refs = {f["field"]: "(" + fact_expression(f, plan["fx"]) + ")" for f in plan["facts"]}
    cells = {}
    for address, item in config["cells"].items():
        row = sheet[address].row
        if sheet.cell(row, 1).value != item["label"]:
            raise ValueError(f"BBB模板 {address} 所在行应为 {item['label']}")
        def field(match):
            name = match.group(1)
            if name not in refs:
                raise ValueError("请补充BBB字段：" + name)
            return refs[name]
        cells[address] = re.sub(r"\{([^{}]+)\}", field, item["formula"])
    book.close()
    plan["template_cells"] = cells
    return True


def update_record(plan):
    """Keep the values/formulas replaced in the current report, beside the new values."""
    import openpyxl
    from openpyxl.utils import get_column_letter

    if not plan.get('template'):
        return None
    book = openpyxl.load_workbook(plan['template'], data_only=False)
    rows = [['企业', '工作表', '位置', '更新前内容', '更新后内容', '字段']]
    if plan.get('template_cells'):
        sheet = book['年度汇总简表']
        for cell, formula in plan['template_cells'].items():
            rows.append([plan['companies'][0]['name'], sheet.title, cell, None if plan.get('bbb_insert') else sheet[cell].value, formula, sheet.cell(sheet[cell].row, 1).value])
    elif plan['kind'] == 'control':
        for spec in plan['template_check']['sheets']:
            sheet = book[spec['sheet']]
            for company in plan['companies']:
                names = [company['name'], *company.get('aliases', [])]
                matches = [r for r in range(3, spec['report_end']+1) if str(sheet.cell(r,2).value).strip() in names]
                if len(matches) != 1:
                    raise ValueError(f"{sheet.title}：请核对 {company['name']} 的企业行名称")
                r = matches[0]
                keys = ['funds','operating_monthly','expense_monthly','burn','borrowings','net_assets'] if sheet.title == 'Cash Report' else ['revenue' if sheet.title == 'Revenue Report' else 'profit']
                for offset,key in enumerate(keys):
                    col=spec['source_start']+offset
                    old=sheet.cell(r,col).value if spec['exists'] else None
                    m=company['result']['metrics'][key]
                    rows.append([company['name'],sheet.title,get_column_letter(col)+str(r),old,m['value'],m['label']])
                note_offset=6 if sheet.title=='Cash Report' else 3
                offsets=[note_offset] if sheet.title=='Cash Report' else [1,2,3]
                for offset in offsets:
                    col=spec['source_start']+offset
                    old=sheet.cell(r,col).value if spec['exists'] else None
                    after=(company.get('profit_note',{}).get('text') if sheet.title=='Profit Report' and company.get('profit_note') else company['report_notes'].get(sheet.title, old)) if offset==note_offset else '按本期金额、预算及上年同期重新计算'
                    rows.append([company['name'],sheet.title,get_column_letter(col)+str(r),old,after,sheet.cell(2,col).value])
    book.close()
    return {'name':'更新记录_'+plan['id'][:6],'rows':rows,'formulas':{}}


def prepare_formulas(plan):
    """Keep intermediate evidence in the plan; export source arithmetic in-place."""
    refs = {(f["company"], canonical_field(f["field"])): "(" + fact_expression(f, plan["fx"]) + ")" for f in plan["facts"]}
    for company in plan["companies"]:
        metrics = company["result"]["metrics"]
        components = company["components"]
        formulas = {}
        def ref(field):
            return refs[(company["id"], field)]
        def total(fields):
            used = [f for f in fields if (company["id"], f) in refs]
            return "+".join(ref(f) for f in used)
        if metrics["funds"]["value"] is not None:
            formulas["funds"] = "=" + total(metrics["funds"].get("used") or components["funds"])
        if metrics["operating_monthly"]["value"] is not None:
            formulas["operating_monthly"] = "=" + ref("经营活动产生的现金流量净额") + "/" + str(company["basis"]["months"])
        if metrics["expense_monthly"]["value"] is not None:
            expense_fields = metrics["expense_monthly"].get("used") or components.get("expenses_monthly") or components["expenses"]
            formulas["expense_monthly"] = "=-(" + total(expense_fields) + ")/" + str(company["basis"]["months"])
        if metrics["borrowings"]["value"] is not None:
            formulas["borrowings"] = "=-(" + total(metrics["borrowings"].get("used") or components["borrowings"]) + ")"
        if metrics["net_assets"]["value"] is not None:
            formulas["net_assets"] = "=" + (ref("所有者权益合计") if (company["id"], "所有者权益合计") in refs else ref("资产总计") + "-" + ref("负债合计"))
        for key, field in [("revenue", "营业收入"), ("profit", "净利润")]:
            if metrics[key]["value"] is not None:
                formulas[key] = "=" + ref(field)
        company["formulas"] = formulas
    return plan
