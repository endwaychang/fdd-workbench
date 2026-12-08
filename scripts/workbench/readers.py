"""Parse source evidence; candidates are proposals, never approved financial facts."""

import re, json, hashlib, logging
from pathlib import Path
from .domain import number, normalized

logging.getLogger("pypdf").setLevel(logging.ERROR)
CACHE_VERSION = 2
ALIASES = {
    "货币资金": [
        "货币资金",
        "Cash and cash equivalents",
        "Cash and bank balances",
        "Bank balances and cash",
        "Total Bank Accounts",
    ],
    "交易性金融资产": ["交易性金融资产"],
    "以公允价值计量且其变动计入当期损益的金融资产": [
        "以公允价值计量且其变动计入当期损益的金融资产",
        "Financial assets at FVTPL",
    ],
    "衍生金融资产": ["衍生金融资产"],
    "其他非流动金融资产": ["其他非流动金融资产"],
    "短期投资": ["短期投资", "Short-term investments"],
    "一年内到期的非流动资产": ["一年内到期的非流动资产"],
    "其他非流动资产": ["其他非流动资产"],
    "债权投资": ["债权投资"],
    "其他流动资产": ["其他流动资产"],
    "其他债权投资": ["其他债权投资"],
    "短期借款": ["短期借款", "Short-term borrowings", "Short-term loans"],
    "长期借款": ["长期借款", "Long-term borrowings", "Long-term loans"],
    "所有者权益合计": [
        "所有者权益合计",
        "所有者权益（或股东权益）合计",
        "股东权益合计",
        "Total equity",
        "Total Shareholders’ Equity",
        "Total Equity",
        "Net assets",
    ],
    "资产总计": ["资产总计", "资产合计", "Total Assets"],
    "负债合计": ["负债合计", "负债总计", "Total Liabilities"],
    "营业收入": [
        "营业收入",
        "主营业务收入",
        "营业总收入",
        "Revenue",
        "Total Revenue",
        "Total Income",
        "Total for Income",
    ],
    "营业成本": ["营业成本", "主营业务成本", "Cost of sales", "Cost of revenue"],
    "总成本费用": [
        "总成本费用",
        "成本费用合计",
        "Total costs and expenses",
        "Total cost and expenses",
    ],
    "期间费用合计": [
        "期间费用合计",
        "营业费用合计",
        "Operating expenses",
        "Total operating expenses",
    ],
    "商品成本": ["商品成本"],
    "销售费用": ["销售费用", "营业费用", "Selling expenses", "Sales and marketing"],
    "管理费用": ["管理费用", "Administrative expenses", "General and administrative"],
    "研发费用": [
        "研发费用",
        "研究费用",
        "研发支出",
        "Research and development",
        "R&D Expenses",
    ],
    "财务费用": ["财务费用", "Finance costs", "Finance expenses"],
    "净利润": [
        "净利润",
        "净利润（净亏损以“-”号填列）",
        "净盈亏",
        "净亏损",
        "净溢利",
        "期内溢利",
        "Net Income",
        "Net profit",
        "Net loss",
        "Profit for the period",
    ],
    "经营活动产生的现金流量净额": [
        "经营活动产生的现金流量净额",
        "Net cash used in operating activities",
        "Net cash provided by operating activities",
        "Net Cash from Operating Activities",
        "Net cash flows from operating activities",
    ],
    "销售商品、提供劳务收到的现金": ["销售商品、提供劳务收到的现金"],
    "应收账款": ["应收账款"],
    "应收票据": ["应收票据"],
    "应收款项融资": ["应收款项融资"],
    "合同资产": ["合同资产"],
    "存货": ["存货", "Inventories"],
    "预付账款": ["预付账款", "预付款项"],
    "应付账款": ["应付账款"],
    "应付票据": ["应付票据"],
    "合同负债": ["合同负债"],
    "预收账款": ["预收账款"],
    "长期股权投资": ["长期股权投资"],
    "其他权益工具投资": ["其他权益工具投资"],
    "固定资产": ["固定资产"],
    "在建工程": ["在建工程"],
    "无形资产": ["无形资产"],
    "开发支出": ["开发支出"],
    "实收资本": ["实收资本", "股本"],
    "资本公积": ["资本公积"],
    "税金及附加": ["税金及附加"],
    "所得税费用": ["所得税费用"],
    "递延收益": ["递延收益"],
}
FLOW = set(
    [
        "营业收入",
        "营业成本",
        "销售费用",
        "管理费用",
        "研发费用",
        "财务费用",
        "净利润",
        "经营活动产生的现金流量净额",
        "销售商品、提供劳务收到的现金",
        "税金及附加",
        "所得税费用",
    ]
)
FLOW.add("商品成本")
FLOW.add("总成本费用")
FLOW.add("期间费用合计")


def clean_subject(text):
    text = normalized(text)
    text = re.sub(r"^[一二三四五六七八九十\d]+[、.．)]", "", text)
    text = re.sub(r"^(?:加|减)[:：]", "", text)
    return re.sub(r"\((?:损失|净亏损|亏损).*?\)", "", text).strip(":：")


def field_for(text):
    t = clean_subject(text)
    return next(
        (k for k, v in ALIASES.items() if any(t == clean_subject(a) for a in v)), None
    )


def clues(text):
    currencies = []
    for code, pattern in [
        ("CNY", r"人民币|\bRMB\b|\bCNY\b"),
        ("USD", r"美元|美金|\bUSD\b|US\$"),
        ("HKD", r"港币|港元|\bHKD\b|HK\$"),
    ]:
        if re.search(pattern, text, re.I):
            currencies.append(code)
    units = []
    for scale, pattern in [
        (1000000, r"百万元|百万美元|\bmillion"),
        (10000, r"万元|万美元|万港元"),
        (1000, r"千元|千美元|thousand|\b000s\b"),
        (1, r"单位[:：\s]*(?:人民币)?元\b|单位[:：\s]*(?:人民币)?元$"),
    ]:
        if re.search(pattern, text, re.I):
            units.append(scale)
    return {
        "currencies": currencies,
        "units": units,
        "scope": "合并" if re.search("合并|consolidated", text, re.I) else None,
        "dates": re.findall(r"20\d{2}[年/.-]\s*\d{1,2}(?:[月/.-]\s*\d{1,2})?", text),
        "ytd_hint": bool(re.search("累计|年初至|year.to.date|YTD", text, re.I)),
    }


def excel(path):
    import openpyxl

    w = openpyxl.load_workbook(path, read_only=True, data_only=False)
    v = openpyxl.load_workbook(path, read_only=True, data_only=True)
    tables = []
    try:
        for s in w:
            # Some accounting exports declare A1 while storing a complete worksheet.
            if s.max_row == 1 and s.max_column == 1:
                try:
                    s.reset_dimensions()
                    s.calculate_dimension(force=True)
                    v[s.title].reset_dimensions()
                    v[s.title].calculate_dimension(force=True)
                except (UnboundLocalError, ValueError):
                    continue  # A declared but empty sheet has nothing to read.
            # Bounded grid. Oversized sheets get an explicit warning, not silent full coverage.
            limitrow = min(s.max_row or 2000, 3000)
            limitcol = min(s.max_column or 100, 150)
            cached = v[s.title].iter_rows(max_row=limitrow, max_col=limitcol)
            rows = []
            for rr, cc in zip(s.iter_rows(max_row=limitrow, max_col=limitcol), cached):
                cells = []
                for a, b in zip(rr, cc):
                    if a.value is not None:
                        cells.append(
                            {
                                "cell": a.coordinate,
                                "row": a.row,
                                "col": a.column,
                                "value": b.value if a.data_type == "f" else a.value,
                                "formula": (
                                    a.value
                                    if a.data_type == "f" and isinstance(a.value, str)
                                    else None
                                ),
                                "text": str(a.value),
                                "format": a.number_format,
                            }
                        )
                if cells:
                    rows.append(cells)
            tables.append(
                {
                    "sheet": s.title,
                    "rows": rows,
                    "truncated": (s.max_row or 0) > limitrow
                    or (s.max_column or 0) > limitcol,
                }
            )
    finally:
        w.close()
        v.close()
    return tables


def legacy_excel(path):
    import xlrd
    from openpyxl.utils import get_column_letter

    w = xlrd.open_workbook(path, on_demand=True)
    tables = []
    for s in w.sheets():
        rows = []
        for r in range(min(s.nrows, 3000)):
            cells = [
                {
                    "cell": f"{get_column_letter(c+1)}{r+1}",
                    "row": r + 1,
                    "col": c + 1,
                    "value": s.cell_value(r, c),
                    "text": str(s.cell_value(r, c)),
                    "formula": None,
                }
                for c in range(min(s.ncols, 150))
                if s.cell_value(r, c) != ""
            ]
            if cells:
                rows.append(cells)
        tables.append(
            {
                "sheet": s.name,
                "rows": rows,
                "truncated": s.nrows > 3000 or s.ncols > 150,
            }
        )
    w.release_resources()
    return tables


def pdf(path):
    import pdfplumber

    tables = []
    with pdfplumber.open(path) as doc:
        for n, page in enumerate(doc.pages):
            # Diagonal watermark glyphs can otherwise be inserted inside amounts.
            horizontal = page.filter(
                lambda obj: obj.get('object_type') != 'char'
                or (abs(obj.get('matrix', (1,0,0,1,0,0))[1]) < 0.0001
                    and abs(obj.get('matrix', (1,0,0,1,0,0))[2]) < 0.0001)
            )
            words = horizontal.extract_words(x_tolerance=2, y_tolerance=3)
            lines = []
            for word in sorted(words, key=lambda w: (round(w["top"] / 3) * 3, w["x0"])):
                target = next(
                    (x for x in lines[-3:] if abs(x[0]["top"] - word["top"]) < 4), None
                )
                if target is None:
                    lines.append([word])
                else:
                    target.append(word)
            rows = []
            for r, words_in_line in enumerate(lines, 1):
                words_in_line.sort(key=lambda w: w["x0"])
                groups = []
                for word in words_in_line:
                    if groups and word["x0"] - groups[-1]["x1"] < 12:
                        groups[-1]["text"] += " " + word["text"]
                        groups[-1]["x1"] = word["x1"]
                    else:
                        groups.append(dict(word))
                rows.append(
                    [
                        {
                            "cell": f"第{n+1}页/行{r}/区{c+1}",
                            "row": r,
                            "col": c + 1,
                            "text": g["text"],
                            "value": g["text"],
                            "bbox": [g["x0"], g["top"], g["x1"], g["bottom"]],
                            "formula": None,
                        }
                        for c, g in enumerate(groups)
                    ]
                )
            tables.append(
                {
                    "sheet": f"第{n+1}页",
                    "page": n + 1,
                    "rows": rows,
                    "needs_ocr": sum(len(w["text"]) for w in words) < 40,
                    "truncated": False,
                }
            )
            page.close()
    return tables


def read(file):
    from .sources import prepare
    path = prepare(file)
    ext = file["ext"]
    if ext in [".xlsx", ".xlsm"]:
        tables = excel(path)
    elif ext == ".xls":
        tables = legacy_excel(path)
    elif ext == ".pdf":
        tables = pdf(path)
    else:
        return {"tables": [], "candidates": [], "issues": ["此类型需人工查看或转换"]}
    candidates = []
    issues = []
    for table in tables:
        rows = table["rows"]
        header = " | ".join(c["text"] for rr in rows[:10] for c in rr)
        table["clues"] = clues(header)
        # Fingerprint includes column structure and labels, excludes period digits and all numeric values.
        signature = [
            (c["row"], c["col"], re.sub(r"\d+", "#", c["text"]))
            for rr in rows
            for c in rr
            if number(c["text"]) is None and not c.get("formula")
        ]
        table["fingerprint"] = hashlib.sha256(
            json.dumps(signature, ensure_ascii=False).encode()
        ).hexdigest()
        if table.get("needs_ocr"):
            issues.append(table["sheet"] + "：无足够文本，需逐页OCR或人工录入")
        if table.get("truncated"):
            issues.append(table["sheet"] + "：超出读取范围，需缩小报表区域")
        for ri, row in enumerate(rows):
            for idx, c in enumerate(row):
                field = field_for(c["text"])
                if not field:
                    continue
                for val in row[idx + 1 :]:
                    if field_for(val["text"]):
                        break
                    numeric = number(val["value"])
                    if numeric is None and not val.get("formula"):
                        continue
                    column_header = " | ".join(
                        x["text"]
                        for rr in rows[max(0, ri - 12) : ri]
                        for x in rr
                        if x["col"] == val["col"]
                        and number(x["value"]) is None
                        and not x.get("formula")
                    )
                    if re.search("行次|行号|序号|line no", column_header, re.I):
                        continue
                    candidates.append(
                        {
                            "id": hashlib.sha256(
                                f'{file["sha256"]}|{table["sheet"]}|{val["cell"]}|{field}'.encode()
                            ).hexdigest()[:24],
                            "field": field,
                            "value": str(numeric) if numeric is not None else None,
                            "source_formula": val.get("formula"),
                            "source": file["name"],
                            "file_id": file["id"],
                            "sha256": file["sha256"],
                            "sheet": table["sheet"],
                            "cell": val["cell"],
                            "label": c["text"],
                            "column_header": column_header,
                            "header": header,
                            "clues": table["clues"],
                            "fingerprint": table["fingerprint"],
                            "kind": "flow" if field in FLOW else "stock",
                            "state": "proposed",
                            "bbox": val.get("bbox"),
                        }
                    )
    return {"tables": tables, "candidates": candidates, "issues": issues}
