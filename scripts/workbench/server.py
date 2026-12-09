"""Local-only UI. One analysis worker, persistent jobs, explicit reviewed facts."""

from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
import json, traceback, urllib.parse, threading, webbrowser, argparse, subprocess, sys, secrets, os, re
from . import store, readers, reports
from .domain import (
    OUTSIDE_FOLDER,
    Period,
    number,
    DEFAULT_COMPONENTS,
    normalized,
    validate_facts,
    bridge,
)
from .ingest import ingest
from .sources import financial_file

POOL = ThreadPoolExecutor(max_workers=1)
EXPORT_LOCK = threading.Lock()
TOKEN = secrets.token_urlsafe(24)


def worker_command(*argv):
    """读取子进程的命令行。打包成 exe 后 sys.executable 就是本程序，不能再传 Python 参数。"""
    if getattr(sys, "frozen", False):
        return [sys.executable, "__parse__", *argv]
    return [sys.executable, "-B", "-X", "utf8", "-m", "workbench.worker", *argv]


def bundled_template():
    candidates = [store.CODE / "assets" / "ControlList.xlsx"]
    env = os.environ.get("FDD_TEMPLATE")
    if env:
        candidates.insert(0, Path(env))
    exe_dir = Path(sys.executable).resolve().parent
    candidates += [
        exe_dir.parent / "assets" / "ControlList.xlsx",
        exe_dir / "assets" / "ControlList.xlsx",
    ]
    for path in candidates:
        if path.is_file():
            return str(path)
    return ""


def settings():
    items = store.all_records("settings")
    data = (
        dict(items[0])
        if items
        else {
            "id": "default",
            "fx": {"CNY": 1, "USD": 6.7, "HKD": 0.85},
            "template": "",
        }
    )
    if not data.get("template") or not Path(data["template"]).is_file():
        data["template"] = bundled_template()
    return data


def companies():
    return store.all_records("company")


TEMPLATE_SHEETS = ("Cash Report", "Revenue Report", "Profit Report")
TEMPLATE_SKIP = {"合计", "小计", "总计", "企业名称", "公司名称", "备注", "企业"} | {
    "total",
    "subtotal",
    "company",
}


def template_company_names(path):
    """模板里已经有的企业简称：三张主表 B 列第 3 行起。"""
    import warnings
    from openpyxl import load_workbook

    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        book = load_workbook(path, read_only=True, data_only=True)
    names = []
    try:
        for title in TEMPLATE_SHEETS:
            if title not in book.sheetnames:
                continue
            for (value,) in book[title].iter_rows(
                min_row=3, min_col=2, max_col=2, values_only=True
            ):
                text = str(value).strip() if value is not None else ""
                if not text or normalized(text) in TEMPLATE_SKIP:
                    continue
                if text not in names:
                    names.append(text)
    finally:
        book.close()
    return names


def seed_companies(names=None):
    """把模板里已有的企业一次性登记进本机名录，新机器不必手工建 100 多家。"""
    template = settings().get("template") or ""
    if names is None:
        names = (
            template_company_names(template)
            if template and Path(template).is_file()
            else []
        )
    known = set()
    for c in companies():
        known.add(normalized(c["name"]))
        known.update(normalized(a) for a in c.get("aliases", []))
    added = []
    for name in names:
        key = normalized(name)
        if not name or key in known or key in TEMPLATE_SKIP:
            continue
        uid = store.uid()[:12]
        store.put("company", {"id": uid, "name": name, "aliases": []})
        _apply_shared_rules({"id": uid, "name": name, "aliases": []})
        known.add(key)
        added.append(name)
    return added


def register_company(name, aliases=None):
    """登记一家企业；简称或别名已存在时返回原记录，不重复建。"""
    name = (name or "").strip()
    if not name:
        raise ValueError("企业简称不能为空")
    wanted = [name, *[a.strip() for a in (aliases or []) if a and a.strip()]]
    for c in companies():
        known = {normalized(c["name"]), *(normalized(a) for a in c.get("aliases", []))}
        if normalized(name) in known:
            return c, []
    company = store.put(
        "company",
        {"id": store.uid()[:12], "name": name, "aliases": wanted[1:]},
    )
    _apply_shared_rules(company)
    return company, wanted[1:]


def _apply_shared_rules(company):
    """新登记的企业如果共享“取数要求”里有记录，直接把加科目写进口径，免得漏取。"""
    from . import shared

    rules = shared.rules_for(company)
    if not rules:
        return None
    comp, added, _ = shared.merge_components(None, rules)
    if not added:
        return None
    return store.put(
        "recipe",
        {
            "id": company["id"],
            "company": company["id"],
            "name": company["name"],
            "components": comp,
            "note": "按共享取数要求自动带入口径：" + "、".join(added),
            "version": 1,
        },
        "ledger-rules",
    )


def recipes():
    return {r["company"]: r for r in store.all_records("recipe")}


def field_kinds():
    fields={name:'flow' if name in readers.FLOW else 'stock' for name in readers.ALIASES}
    for fact in store.all_records('fact'):
        fields.setdefault(fact['field'],fact['kind'])
    return fields


def start_job(source, period):
    p = Period.parse(period)
    job = store.put(
        "job",
        {
            "source": source,
            "period": p.label,
            "state": "queued",
            "progress": 0,
            "errors": [],
        },
    )
    POOL.submit(run_import, job)
    return job


def parse_file(f, job=None):
    try:
        for old in store.all_records("candidate"):
            if old.get("file_id") == f["id"]:
                store.delete("candidate", old["id"], action="reparse")
        cache = store.DATA / "parsed" / f"{f['sha256']}_v{readers.CACHE_VERSION}.json"
        cache.parent.mkdir(exist_ok=True)
        if cache.exists():
            parsed = json.loads(cache.read_text(encoding="utf8"))
        else:
            # Parsing runs in its own bounded process. UI survives timeout or worker failure.
            proc = subprocess.run(
                worker_command(
                    f["snapshot"],
                    f["ext"],
                    str(cache),
                    f['name'],
                ),
                cwd=store.CODE,
                capture_output=True,
                text=True,
                encoding="utf8",
                errors="replace",
                timeout=180,
                creationflags=0x08000000 if os.name == "nt" else 0,
            )
            if proc.returncode:
                raise ValueError(proc.stderr[-1000:] or "读取子进程失败")
            parsed = json.loads(cache.read_text(encoding="utf8"))
        for c in parsed["candidates"]:
            c.update(
                file_id=f["id"],
                source=f["name"],
                sha256=f["sha256"],
                company=f["company"],
                period=f["period"],
            )
            store.put("candidate", {**c, "id": f["id"] + "_" + c["id"]})
        f.update(
            status="review",
            issues=parsed["issues"],
            cache=str(cache),
            candidate_count=len(parsed["candidates"]),
        )
    except Exception as e:
        f.update(status="failed", issues=[str(e)])
        if job is not None:
            job["errors"].append(f["name"] + "：" + str(e))
    return f


def retry(company=None, period=None):
    files = [
        f for f in store.all_records("file")
        if f.get("status") == "failed"
        and f.get("ext") in (".xlsx", ".xlsm", ".xls", ".pdf")
        and (not company or f.get("company") == company)
        and (not period or f.get("period") == period)
    ]
    for f in files:
        if not financial_file(f["name"]):
            f.update(status="unsupported", issues=["非财报或系统副本，不解析"])
        else:
            parse_file(f)
        store.put("file", f)
    return files


def run_import(job):
    try:
        job = store.put("job", {**job, "state": "running"})
        seed_companies()
        files, errors = ingest(job["source"], companies(), job["id"], job["period"])
        job["errors"] = errors
        for n, f in enumerate(files):
            issue = f.get("assignment_issue") or ""
            if issue == OUTSIDE_FOLDER:
                f.update(status="unassigned", issues=[OUTSIDE_FOLDER])
            elif issue:
                job["errors"].append(f["name"] + "：" + issue)
                f.update(status="failed", issues=[issue])
            elif re.search(r"(^|[\\/])BBB[-_ ]", f["name"], re.I):
                f.update(
                    status="historical_reference",
                    issues=["历史BBB仅作参考，不当作本期原始财报取数"],
                )
            elif not financial_file(f['name']):
                f.update(status="other_material", issues=[])
            elif f["ext"] in [".xlsx", ".xlsm", ".xls", ".pdf"]:
                parse_file(f, job)
            store.put("file", f)
            job.update(progress=n + 1, total=len(files))
            store.put("job", job)
        job.update(state="completed")
    except Exception as e:
        job.update(state="failed", errors=job.get("errors", []) + [str(e)])
    store.put("job", job)


def run_ocr_job(job, file, page):
    try:
        from .ocr import run_page

        store.put("job", {**job, "state": "running"})
        config = settings()
        lines = run_page(
            file, page, config.get("ocr_python", ""), config.get("ocr_models", "")
        )
        store.put(
            "ocr",
            {
                "id": file["id"] + "|" + str(page),
                "file_id": file["id"],
                "page": page,
                "lines": lines,
            },
        )
        job.update(state="completed", progress=1, total=1)
    except Exception as e:
        job.update(state="failed", errors=[str(e)])
    store.put("job", job)


def build_plan(kind, period, company=None, template=None):
    """One plan builder for the page, the command line and batch runs."""
    p = Period.parse(period)
    cs = companies()
    if company:
        cs = [c for c in cs if c["id"] == company or c["name"] == company]
        if not cs:
            raise ValueError("没有登记这家企业")
    elif kind == "control":
        included = {
            f.get("company")
            for f in [*store.all_records("file"), *store.all_records("fact")]
            if f.get("period") == p.label
        }
        cs = [c for c in cs if c["id"] in included]
    template = template or (
        settings().get("template") if kind == "control" else None
    )
    if kind == "control" and not template:
        raise ValueError("请先在设置中填写 Control List 路径")
    return reports.make_plan(
        kind,
        p.label,
        cs,
        store.all_records("fact"),
        settings()["fx"],
        recipes(),
        template,
        include_missing=kind == "control",
    )


def finalize_plan(plan):
    """Bind formulas, and for BBB bind the company template or build a generic one."""
    reports.prepare_formulas(plan)
    if plan["kind"] == "bbb":
        from .bbb import build

        selected = plan["companies"][0]
        recipe = recipes().get(selected["id"], {})
        if not reports.bind_bbb_template(plan, recipe):
            plan["bbb_sheets"] = build(
                selected, store.all_records("fact"), settings()["fx"], recipe
            )
    return plan


def approve(data):
    period = Period.parse(data["period"])
    company = data["company"]
    candidate = store.get("candidate", data["candidate_id"]) if data.get("candidate_id") else None
    if candidate:
        # 批量确认时只给候选 id 也应可用：缺的字段从候选值补齐。
        for key in ("field", "kind", "value", "currency", "unit", "scope", "start", "end"):
            if data.get(key) in (None, ""):
                data[key] = candidate.get(key)
    kinds=field_kinds()
    if data.get("field") not in kinds:
        raise ValueError("请选择已登记的标准字段")
    if data.get("kind") != kinds[data['field']]:
        raise ValueError("字段的时点／期间属性选择错误，请核对")
    if number(data.get("sign_multiplier", 1)) not in [1, -1]:
        raise ValueError("方向转换仅允许1或-1")
    if company not in {c["id"] for c in companies()}:
        raise ValueError("企业未注册")
    if data.get("candidate_id"):
        c = candidate or store.get("candidate", data["candidate_id"])
        if c["company"] != company:
            raise ValueError("候选值不属于这家企业")
        if (
            c.get("period")
            and c["period"] != period.label
            and not data.get("override_reason")
        ):
            raise ValueError("来源资料期间与目标期间不同；请先核实期间并填写调整依据")
        column = c.get("column_header", "")
        if re.search("年初余额|期初余额|上期|上年同期", column) and not data.get(
            "override_reason"
        ):
            raise ValueError(
                "选中的列包含期初／上期标识，不能直接作为本期值；请核对并填写调整依据"
            )
        if (
            c["kind"] == "flow"
            and re.search("本月|当月", column)
            and not data.get("segment")
            and not data.get("override_reason")
        ):
            raise ValueError("选中的是单月列，请选择本年累计列或先完成期间桥接")
        years = re.findall(r"20\d{2}", column)
        if years and str(period.year) not in years and not data.get("override_reason"):
            raise ValueError("所选列年份与目标期间不同，需核对实际报表期间")
        fact = {
            **c,
            **data,
            "source": c["source"],
            "sheet": c["sheet"],
            "cell": c["cell"],
            "file_id": c["file_id"],
            "sha256": c["sha256"],
        }
        if number(data["value"]) != number(c["value"]) and not data.get(
            "override_reason"
        ):
            raise ValueError("修改原数必须填写调整原因")
    else:
        fact = dict(data)
    fact["id"] = company + "|" + period.label + "|" + fact["field"]
    fact["period"] = period.label
    fact["state"] = "approved"
    if data.get("segment"):
        from datetime import date

        if fact["kind"] != "flow":
            raise ValueError("仅期间流量可保存为待拼接片段")
        if date.fromisoformat(fact["start"]) > date.fromisoformat(fact["end"]):
            raise ValueError("起止日期倒置")
        if (
            not fact.get("reason")
            or not fact.get("source")
            or not fact.get("scope")
            or fact["scope"] == "未知"
            or number(fact["value"]) is None
        ):
            raise ValueError("请确认金额、来源、范围和依据")
        issues = []
    else:
        basis = {"start": fact.get("start")} if fact.get("coverage_months") else None
        issues = validate_facts([fact], period, basis)
    if issues:
        raise ValueError("；".join(issues))
    if (
        fact.get("currency") not in settings()["fx"]
        or number(fact.get("unit")) is None
        or number(fact["unit"]) <= 0
    ):
        raise ValueError("币种或单位未确认")
    if data.get("segment"):
        fact["id"] = (
            company + "|" + fact["field"] + "|" + fact["start"] + "|" + fact["end"]
        )
    mapping = None
    if data.get("save_mapping") and data.get("candidate_id"):
        from .recipes import legacy, selector

        mapping = {
            **selector(c),
            "legacy": legacy(c),
            "currency": fact["currency"],
            "unit": fact["unit"],
            "scope": fact["scope"],
        }
    saved = store.put("segment" if data.get("segment") else "fact", fact, "approve")
    if mapping:
        r = recipes().get(
            company,
            {
                "id": company,
                "company": company,
                "components": DEFAULT_COMPONENTS,
                "version": 0,
                "note": "",
            },
        )
        r["mappings"] = [
            m for m in r.get("mappings", []) if m["field"] != fact["field"]
        ] + [mapping]
        r["version"] += 1
        store.put("recipe", r, "save-extraction-selector")
    return saved


def combine(data):
    segments = [store.get("segment", i) for i in data["ids"]]
    if not segments or len(data["ids"]) != len(set(data["ids"])):
        raise ValueError("请选择不同期间的片段")
    if {s["company"] for s in segments} != {data["company"]}:
        raise ValueError("片段属于不同企业")
    p = Period.parse(data["period"])
    value = bridge(segments, p.start, p.end)
    if not data.get("reason"):
        raise ValueError("请说明拼接依据")
    f = {
        **segments[0],
        "id": data["company"] + "|" + p.label + "|" + segments[0]["field"],
        "period": p.label,
        "start": p.start,
        "end": p.end,
        "value": str(value),
        "bridge_segments": segments,
        "source": "期间拼接（分段原始证据见取数明细）",
        "sheet": "",
        "cell": "",
        "reason": data["reason"],
        "state": "approved",
    }
    return store.put("fact", f, "combine-periods")


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass

    def local_host(self):
        if self.headers.get("Host", "").lower() not in [
            f"127.0.0.1:{self.server.server_port}",
            f"localhost:{self.server.server_port}",
        ]:
            raise ValueError("仅允许本机工作台地址")

    def send(self, value, status=200):
        data = json.dumps(value, ensure_ascii=False, default=str).encode()
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        try:
            self.local_host()
            url = urllib.parse.urlparse(self.path)
            q = urllib.parse.parse_qs(url.query)
            if url.path == "/api/state":
                return self.send(
                    {
                        "token": TOKEN,
                        "settings": settings(),
                        "companies": companies(),
                        "jobs": store.all_records("job"),
                        "files": store.all_records("file"),
                        "facts": store.all_records("fact"),
                        "segments": store.all_records("segment"),
                        "recipes": list(recipes().values()),
                        "reports": reports.REPORTS,
                        "fields": list(field_kinds()),
                        "field_kinds": field_kinds(),
                    }
                )
            if url.path == "/api/candidates":
                found = {}
                for c in store.all_records("candidate"):
                    if c.get("company") == q.get("company", [""])[0]:
                        found.setdefault(
                            (
                                c["company"],
                                c.get("period"),
                                c["sha256"],
                                c["sheet"],
                                c["cell"],
                                c["field"],
                            ),
                            c,
                        )
                values = list(found.values())
                for c in values:
                    c["field"] = readers.field_for(c["label"]) or c["field"]
                return self.send(values)
            if url.path == "/api/ocr":
                return self.send(
                    [r for r in store.all_records("ocr") if r["file_id"] == q["id"][0]]
                )
            if url.path == "/api/source":
                f = store.get("file", q["id"][0])
                cache = Path(f.get('cache') or store.DATA / "parsed" / (f["sha256"] + f"_v{readers.CACHE_VERSION}.json"))
                return self.send(
                    json.loads(cache.read_text(encoding="utf8"))
                    if cache.exists()
                    else {"tables": [], "issues": f.get("issues", [])}
                )
            if url.path == "/api/raw":
                f = store.get("file", q["id"][0])
                if f["ext"] not in [".pdf", ".png", ".jpg", ".jpeg"]:
                    raise ValueError("该文件请在原目录查看")
                return self.file(
                    store.source_path(f),
                    {
                        "pdf": "application/pdf",
                        "png": "image/png",
                        "jpg": "image/jpeg",
                        "jpeg": "image/jpeg",
                    }[f["ext"][1:]],
                )
            if url.path == "/api/download":
                name = Path(q["name"][0]).name
                path = store.ROOT / "outputs" / name
                return self.file(path, "application/octet-stream")
            name = {
                "/": "index.html",
                "/app.js": "app.js",
                "/style.css": "style.css",
            }.get(url.path)
            if not name:
                return self.send({"error": "找不到页面"}, 404)
            return self.file(
                store.ROOT / "web" / name,
                {"html": "text/html", "js": "text/javascript", "css": "text/css"}[
                    name.split(".")[-1]
                ]
                + "; charset=utf-8",
            )
        except Exception as e:
            self.send({"error": str(e)}, 400)

    def file(self, path, mime):
        data = path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", mime)
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_POST(self):
        try:
            self.local_host()
            if self.headers.get("X-Workbench-Token") != TOKEN:
                raise ValueError("请刷新本地页面后重试")
            origin = self.headers.get("Origin", "")
            if origin and origin not in [
                f"http://127.0.0.1:{self.server.server_port}",
                f"http://localhost:{self.server.server_port}",
            ]:
                raise ValueError("拒绝外部网站请求")
            size = int(self.headers.get("Content-Length", "0"))
            if size < 0 or size > 512 * 1024**2:
                raise ValueError("上传不超过512MB")
            if self.path.startswith("/api/upload"):
                path = store.DATA / "uploads" / (store.uid() + ".zip")
                path.parent.mkdir(exist_ok=True)
                remaining = size
                with path.open("xb") as output:
                    while remaining:
                        chunk = self.rfile.read(min(remaining, 8 * 1024**2))
                        if not chunk:
                            raise ValueError("上传未完成，请重试")
                        output.write(chunk)
                        remaining -= len(chunk)
                q = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
                return self.send(start_job(str(path), q["period"][0]))
            data = json.loads(self.rfile.read(size) or b"{}")
            if self.path == "/api/import":
                return self.send(start_job(data["path"], data["period"]))
            if self.path == "/api/clear-cache":
                if any(j["state"] in ("running", "queued") for j in store.all_records("job")):
                    raise ValueError("资料处理完成后即可清理解析缓存")
                return self.send(store.clear_parsed_cache())
            if self.path == "/api/ocr":
                f = store.get("file", data["file_id"])
                if f["ext"] != ".pdf":
                    raise ValueError("单页OCR目前支持PDF")
                job = store.put(
                    "job",
                    {
                        "source": f["name"] + " 第" + str(int(data["page"])) + "页",
                        "period": f["period"],
                        "state": "queued",
                        "progress": 0,
                        "total": 1,
                        "errors": [],
                        "kind": "ocr",
                    },
                )
                POOL.submit(run_ocr_job, job, f, int(data["page"]))
                return self.send(job)
            if self.path == "/api/approve":
                return self.send(approve(data))
            if self.path == "/api/combine":
                return self.send(combine(data))
            if self.path == "/api/apply-recipe":
                from .recipes import apply

                candidates = [
                    c
                    for c in store.all_records("candidate")
                    if c.get("company") == data["company"]
                    and c.get("period") == Period.parse(data["period"]).label
                ]
                return self.send(
                    apply(
                        candidates,
                        recipes().get(data["company"], {}).get("mappings", []),
                    )
                )
            if self.path == "/api/risk":
                from .risk import draft

                company = store.get("company", data["company"])
                mine = [
                    f for f in store.all_records("file")
                    if f.get("company") == company["id"] and f.get("period") == data["period"]
                ]
                from .materials import read_materials

                return self.send(
                    draft(
                        company,
                        data["period"],
                        store.all_records("fact"),
                        settings()["fx"],
                        recipes().get(data["company"], {}),
                        materials=read_materials(mine),
                    )
                )
            if self.path == "/api/company":
                if not data.get("name", "").strip():
                    raise ValueError("请输入企业简称")
                for c in companies():
                    if c["id"] != data.get("id") and normalized(
                        c["name"]
                    ) == normalized(data["name"]):
                        raise ValueError("企业已经存在")
                return self.send(store.put("company", data))
            if self.path == "/api/recipe":
                if not data.get("note"):
                    raise ValueError("请填写口径依据或变更原因")
                for key in ["funds", "expenses", "borrowings", "investments"]:
                    vals = data["components"].get(key)
                    if vals is not None and (not isinstance(vals,list) or len(vals) != len(set(vals))):
                        raise ValueError("请选择互不重复的组成科目")
                old = recipes().get(data["company"], {})
                note_rule=data.get("profit_note")
                if note_rule:
                    if not note_rule.get("label") or not (note_rule.get("field") or note_rule.get("adjustments")):
                        raise ValueError("请填写利润备注表述并选择对应字段")
                    if any(v not in (1,-1) for v in note_rule.get("adjustments",{}).values()):
                        raise ValueError("利润备注项目请选择减去或加回")
                period = Period.parse(data["period"]).label
                versions = {
                    **old.get("periods", {}),
                    period: {**old.get('periods',{}).get(period,{}),"components": data["components"], "note": data["note"],
                             "report_notes": data.get("report_notes", {}),
                             "profit_note": data.get("profit_note",old.get('periods',{}).get(period,{}).get("profit_note"))},
                }
                data = {**old, **data}
                data.update(
                    id=data["company"],
                    version=old.get("version", 0) + 1,
                    mappings=old.get("mappings", []),
                    periods=versions,
                )
                return self.send(store.put("recipe", data, "recipe-version"))
            if self.path == "/api/settings":
                for code, val in data["fx"].items():
                    if number(val) is None or number(val) <= 0:
                        raise ValueError("汇率必须大于0")
                if number(data["fx"].get("CNY")) != 1:
                    raise ValueError("人民币本币倍率必须为1")
                return self.send(store.put("settings", {**data, "id": "default"}))
            if self.path in ["/api/plan", "/api/export"]:
                plan = build_plan(
                    data["kind"], data["period"], data.get("company"), data.get("template")
                )
                finalize_plan(plan)
                if self.path == "/api/plan":
                    return self.send(plan)
                from .exporter import export

                if not EXPORT_LOCK.acquire(blocking=False):
                    raise ValueError("已有报表正在生成，请等待完成后重试")
                try:
                    return self.send(export(plan))
                finally:
                    EXPORT_LOCK.release()
            raise ValueError("未知操作")
        except Exception as e:
            self.send({"error": str(e)}, 400)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--port", type=int, default=8765)
    parser.add_argument("--no-browser", action="store_true")
    args = parser.parse_args()
    for j in store.all_records("job"):
        if j["state"] in ["running", "queued"]:
            store.put(
                "job",
                {
                    **j,
                    "state": "interrupted",
                    "errors": j.get("errors", [])
                    + ["上次运行中断；已完成解析缓存保留，请重新导入"],
                },
            )
    try:
        server = ThreadingHTTPServer(("127.0.0.1", args.port), Handler)
    except OSError:
        import urllib.request

        try:
            existing = json.load(
                urllib.request.urlopen(
                    f"http://127.0.0.1:{args.port}/api/state", timeout=2
                )
            )
            if "reports" not in existing or "companies" not in existing:
                raise ValueError("端口被其他程序占用")
        except Exception as e:
            raise RuntimeError("端口已占用且未检测到财务工作台，请更换端口") from e
        if not args.no_browser:
            webbrowser.open(f"http://127.0.0.1:{args.port}")
        print("财务工作台已经运行。")
        return
    if not args.no_browser:
        threading.Timer(
            0.8, lambda: webbrowser.open(f"http://127.0.0.1:{args.port}")
        ).start()
    print(f"本地工作台：http://127.0.0.1:{args.port}", flush=True)
    server.serve_forever()


if __name__ == "__main__":
    main()
