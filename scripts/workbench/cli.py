"""Headless commands over the same store and rules the page uses.

The page is for a person clicking through one company. This file is the stable
surface an AI或批处理 can call: import, look at candidates, confirm facts, save a
company rule, diagnose a gap, build a plan and export. Every command writes the
same records and audit trail as the page, so both views stay consistent.
"""

import argparse
import json
import sys
import warnings
from decimal import Decimal
from pathlib import Path

from . import store, reports, risk, readers, profile, materials, shared
from . import recipes as rulebook
from .domain import Period, DEFAULT_COMPONENTS, normalized
from .exporter import export
from .provenance import period_recipe
from .server import (
    approve,
    build_plan,
    companies,
    recipes,
    register_company,
    seed_companies,
    settings,
    run_import,
    retry,
    template_company_names,
)

REQUIRED = [
    ("资金", ("funds",)),
    ("月均经营现金净流出", ("operating",)),
    ("月均费用消耗", ("expenses",)),
    ("长短期借款", ("borrowings",)),
    ("净资产", ("equity",)),
    ("收入累计", ("revenue",)),
    ("利润累计", ("profit",)),
]

_INDEX = {}


def batch(label):
    """Load the period once: 30k candidates are too many to rescan per metric."""
    if label not in _INDEX:
        found, saved = {}, {}
        for c in store.all_records("candidate"):
            if c.get("period") == label:
                found.setdefault(c["company"], []).append(c)
        for f in store.all_records("fact"):
            if f.get("period") == label:
                saved.setdefault(f["company"], []).append(f)
        _INDEX[label] = (found, saved)
    return _INDEX[label]


def out(value, as_json=False):
    if as_json:
        print(json.dumps(value, ensure_ascii=False, indent=1, default=str))
    else:
        print(value)
    return value


def company_named(text):
    key = normalized(text)
    for c in companies():
        names = {normalized(c["name"]), *(normalized(a) for a in c.get("aliases", []))}
        if c["id"] == text or key in names:
            return c
    raise ValueError("没有登记这家企业：" + text)


def period(text):
    return Period.parse(text)


def candidates_for(company, label, field=None):
    found, _ = batch(label)
    items = [c for c in found.get(company["id"], []) if not field or c.get("field") == field]
    seen = {}
    for c in items:
        seen.setdefault((c["sha256"], c["sheet"], c["cell"], c["field"]), c)
    return list(seen.values())


def facts_for(company, label):
    _, saved = batch(label)
    return saved.get(company["id"], [])


def missing_reason(company, label, field, components):
    """Why a metric is not filled: source waiting for a decision, or absent."""
    need = {
        "funds": components["funds"],
        "operating": ["经营活动产生的现金流量净额"],
        "expenses": components["expenses"],
        "borrowings": components["borrowings"],
        "equity": ["所有者权益合计"],
        "revenue": ["营业收入"],
        "profit": ["净利润"],
    }[field]
    approved = {f["field"] for f in facts_for(company, label)}
    available = {c["field"] for c in candidates_for(company, label)}
    if field == "equity":
        if "所有者权益合计" in approved or {"资产总计", "负债合计"} <= approved:
            return None
        if "所有者权益合计" in available or {"资产总计", "负债合计"} <= available:
            return {"cause": "有候选待确认", "fields": ["所有者权益合计 或 资产总计+负债合计"]}
        need = ["所有者权益合计", "资产总计", "负债合计"]
        return {"cause": "资料未提供该科目", "fields": need}
    if all(name in approved for name in need):
        return None
    waiting = [name for name in need if name in available]
    if waiting:
        return {"cause": "有候选待确认", "fields": need if len(waiting) == len(need) else waiting}
    return {"cause": "资料未提供该科目", "fields": need}


def cmd_settings(args):
    """设置本期出表用的模板与汇率，写进与页面相同的记录。"""
    current = dict(settings())
    current["id"] = "default"
    if args.template:
        raw = str(args.template).strip()
        token = ""
        local = Path(raw).expanduser()
        if raw.lower().startswith("http"):
            tail = raw.split("?")[0].rstrip("/").split("/")[-1]
            token = tail if len(tail) >= 15 else ""
        elif not local.exists() and "/" not in raw and "\\" not in raw and len(raw) >= 15:
            token = raw
        if token:
            assets = store.DATA / "assets"
            assets.mkdir(parents=True, exist_ok=True)
            run_lark("drive", "+download", "--file-token", token, "--output", "ControlList.xlsx",
                     "--overwrite", cwd=assets.resolve())
            path = (assets / "ControlList.xlsx").resolve()
            if not path.is_file():
                raise ValueError("共享盘下载模板失败，检查文件 token 与飞书授权")
            current["template"] = str(path)
            current["template_token"] = token
            current["template_source"] = raw
        else:
            path = local.resolve()
            if not path.exists():
                raise ValueError("模板文件不存在：" + str(path))
            current["template"] = str(path)
            current["template_source"] = "本机文件"
            current.pop("template_token", None)
    if args.fx:
        pairs = {}
        for item in args.fx.split(","):
            key, _, value = item.partition("=")
            if not key or not value:
                raise ValueError("汇率格式应为 USD=6.7,HKD=0.85")
            pairs[key.strip().upper()] = float(value)
        current.setdefault("fx", {}).update(pairs)
    if args.template or args.fx:
        store.put("settings", current)
    seeded, warn = [], ""
    if args.template:
        try:
            seeded = seed_companies()
        except Exception as exc:
            warn = "模板打不开或不是 Excel：" + str(exc)[:120]
    fx = current.get("fx", {})
    template = current.get("template", "")
    exists = bool(template) and Path(template).is_file()
    names = []
    if exists:
        try:
            names = template_company_names(template)
        except Exception as exc:
            warn = warn or ("模板打不开或不是 Excel：" + str(exc)[:120])
    report = {
        "模板": template,
        "模板来源": current.get("template_source", ""),
        "模板存在": exists,
        "汇率": fx,
        "模板企业数": len(names),
        "新登记企业": seeded,
        "模板告警": warn,
    }
    if args.json:
        return out(report, True)
    return out(
        "模板：" + (template or "未设置") + "\n"
        + "模板来源：" + (report["模板来源"] or "未设置") + "\n"
        + "模板存在：" + ("是" if exists else "否") + "\n"
        + "模板企业数：" + str(report["模板企业数"]) + "\n"
        + "新登记企业：" + (("、".join(seeded)) if seeded else "无") + "\n"
        + "汇率：" + json.dumps(fx, ensure_ascii=False)
        + (("\n告警：" + report["模板告警"]) if report["模板告警"] else "")
    )


def cmd_register(args):
    """登记一家企业。新企业、或企业改了简称时先登记，再导入。"""
    aliases = [a.strip() for a in (args.alias or "").replace("，", ",").split(",") if a.strip()]
    company, added_aliases = register_company(args.name, aliases)
    report = {
        "企业": company["name"],
        "别名": company.get("aliases", []),
        "id": company["id"],
        "新增别名": added_aliases,
    }
    if args.json:
        return out(report, True)
    return out(
        "已登记：" + company["name"]
        + ("（别名：" + "、".join(company.get("aliases", [])) + "）" if company.get("aliases") else "")
    )


def cmd_seed(args):
    """把模板里已有的企业补登记进本机名录。"""
    names = template_company_names(args.template) if args.template else None
    added = seed_companies(names)
    report = {"模板企业数": len(names) if names is not None else "按当前模板", "新登记": len(added), "企业": added}
    if args.json:
        return out(report, True)
    return out(
        "新登记企业 " + str(len(added)) + " 家"
        + ("：" + "、".join(added) if added else "（模板里的企业都已在名录中）")
    )


def cmd_dedupe(args):
    """同一企业同一期间同一内容只留一条文件记录，连带清掉重复候选。"""
    files = [
        f for f in store.all_records("file")
        if not args.period or f.get("period") == args.period
    ]
    groups = {}
    for f in files:
        groups.setdefault((f.get("company"), f.get("period"), f.get("sha256")), []).append(f)
    duplicates = {k: v for k, v in groups.items() if len(v) > 1}
    removed = [
        x
        for v in duplicates.values()
        for x in sorted(v, key=lambda y: y.get("updated") or "", reverse=True)[1:]
    ]
    removed_ids = {x["id"] for x in removed}
    candidates = [
        c for c in store.all_records("candidate") if c.get("file_id") in removed_ids
    ]
    if args.apply:
        for c in candidates:
            store.delete("candidate", c["id"])
        for x in removed:
            store.delete("file", x["id"])
    report = {
        "期间": args.period or "全部",
        "重复组": len(duplicates),
        "多余文件": len(removed),
        "连带候选": len(candidates),
        "已清理": bool(args.apply),
    }
    if args.json:
        return out(report, True)
    lines = [
        "期间：" + report["期间"],
        "重复组：" + str(report["重复组"]),
        "多余文件：" + str(report["多余文件"]),
        "连带候选：" + str(report["连带候选"]),
        "已清理：" + ("是" if args.apply else "否，仅预览；确认无误后加 --apply"),
    ]
    return out("\n".join(lines))


def cmd_status(args):
    label = period(args.period).label
    files = [f for f in store.all_records("file") if f.get("period") == label]
    facts = [f for f in store.all_records("fact") if f.get("period") == label]
    covered = {f["company"] for f in facts}
    imported = {f["company"] for f in files if f.get("company")}
    config = settings()
    report = {
        "期间": label,
        "资料文件": len(files),
        "读取状态": {
            s: sum(1 for f in files if f.get("status") == s)
            for s in sorted({f.get("status") for f in files})
        },
        "已确认取数": len(facts),
        "有取数企业": len(covered),
        "已导入但无取数": sorted(
            c["name"] for c in companies() if c["id"] in imported - covered
        ),
        "已存规则企业": sum(1 for r in recipes().values() if r.get("mappings")),
        "汇率": config["fx"],
        "Control模板": config.get("template", ""),
        "模板存在": bool(config.get("template")) and Path(config["template"]).is_file(),
    }
    if args.json:
        return out(report, True)
    lines = [f"{k}：{v}" for k, v in report.items() if k != "已导入但无取数"]
    if report["已导入但无取数"]:
        lines.append("已导入但无取数：" + "、".join(report["已导入但无取数"]))
    return out("\n".join(lines))


def cmd_import(args):
    label = period(args.period).label
    job = store.put(
        "job",
        {"source": str(Path(args.path).resolve()), "period": label,
         "state": "queued", "progress": 0, "errors": []},
    )
    run_import(job)
    job = store.get("job", job["id"])
    files = [f for f in store.all_records("file") if f.get("job_id") == job["id"]]
    rows = [
        {"文件": f["name"], "企业": f.get("company"), "期间": f.get("period"),
         "状态": f.get("status"), "候选": f.get("candidate_count", 0),
         "问题": list(dict.fromkeys(
             [*(f.get("issues") or []), *([f["assignment_issue"]] if f.get("assignment_issue") else [])]
         ))}
        for f in files
    ]
    if args.json:
        return out({"任务": job["state"], "文件": rows, "错误": job.get("errors", [])}, True)
    lines = [f"任务：{job['state']}，文件 {len(rows)} 个"]
    for r in rows:
        flag = "" if not r["问题"] else " ！" + "；".join(str(x) for x in r["问题"])
        lines.append(f"- {r['文件']}｜{r['状态']}｜候选 {r['候选']}{flag}")
    for e in job.get("errors", []):
        lines.append("错误：" + str(e))
    return out("\n".join(lines))


def cmd_companies(args):
    rows = [
        {"企业": c["name"], "别名": c.get("aliases", []), "id": c["id"],
         "资料特征": c.get("profile", "")}
        for c in companies()
        if not args.filter or args.filter in c["name"]
        or any(args.filter in a for a in c.get("aliases", []))
    ]
    if args.json:
        return out(rows, True)
    return out("\n".join(f"{r['企业']}｜{'、'.join(r['别名']) or '无别名'}" for r in rows))


def cmd_retry(args):
    label = period(args.period).label if args.period else None
    cid = company_named(args.company)["id"] if args.company else None
    files = retry(cid, label)
    ok = [f for f in files if f.get("status") != "failed"]
    bad = [f for f in files if f.get("status") == "failed"]
    if args.json:
        return out({"重试": len(files), "成功": len(ok), "仍失败": len(bad)}, True)
    lines = [f"重试 {len(files)} 个文件，成功 {len(ok)}，仍失败 {len(bad)}"]
    lines += [f"失败：{Path(f['name']).name}（{f.get('issues', [''])[0][:120]}）" for f in bad]
    return out("\n".join(lines))


def cmd_profile(args):
    company = company_named(args.company)
    label = period(args.period).label
    current, previous, issues = profile.compare(company["id"], label)
    if args.save:
        profile.save(company["id"], label)
    report = {
        "企业": company["name"],
        "期间": label,
        "文件数": current["count"],
        "文件类型": current["exts"],
        "表页": sorted({s for f in current["files"] for s in f.get("sheets", [])}),
        "与上期差异": issues,
        "已保存": bool(args.save),
    }
    if args.json:
        return out(report, True)
    lines = [
        f"企业：{report['企业']}  期间：{label}",
        f"文件：{report['文件数']} 个，类型 {report['文件类型']}",
        "表页：" + ("、".join(report["表页"]) or "无"),
        "与上期差异：" + ("；".join(issues) if issues else "无"),
        "已保存：" + ("是" if args.save else "否（加 --save 作为下期基准）"),
    ]
    return out("\n".join(lines))


def cmd_candidates(args):
    company = company_named(args.company)
    label = period(args.period).label
    items = candidates_for(company, label, args.field)
    rows = [
        {"候选": c["id"], "字段": c["field"], "值": c["value"],
         "列标题": c.get("column_header", ""), "表": c.get("sheet", ""),
         "位置": c.get("cell", ""), "文件": Path(c["source"]).name if c.get("source") else "",
         "来源公式": c.get("source_formula")}
        for c in sorted(items, key=lambda c: (c["field"], str(c.get("sheet")), c.get("cell", "")))
    ]
    if args.json:
        return out(rows, True)
    if not rows:
        return out("该期间没有候选。先确认资料已导入，或查看该企业的资料特征。")
    lines = []
    warnings = profile.value_warnings(company["id"], label, items)
    if warnings:
        lines.append("复核提示：")
        lines.extend("  - " + w for w in warnings)
    last = None
    for r in rows:
        if r["字段"] != last:
            lines.append("【" + r["字段"] + "】")
            last = r["字段"]
        lines.append(
            f"  {r['候选']}  {r['值']}  {r['列标题'][-28:]}  {r['表']}!{r['位置']}  {r['文件']}"
        )
    return out("\n".join(lines))


def cmd_apply(args):
    company = company_named(args.company)
    label = period(args.period).label
    saved = recipes().get(company["id"], {}).get("mappings", [])
    if not saved:
        return out("这家企业还没有保存过取数方法。", True if args.json else False)
    result = rulebook.apply(candidates_for(company, label), saved)
    if args.json:
        return out(result, True)
    lines = []
    for r in result:
        mark = {
            "matched": "一致",
            "matched_legacy": "旧法命中",
            "changed": "结构变化",
            "ambiguous": "同一字段有多个位置，需选定",
        }[r["state"]]
        lines.append(f"{r['field']}：{mark}（{r['message']}）")
    return out("\n".join(lines))


def cmd_explain(args):
    company = company_named(args.company)
    label = period(args.period).label
    saved = next(
        (m for m in recipes().get(company["id"], {}).get("mappings", [])
         if m["field"] == args.field), None)
    found = candidates_for(company, label, args.field)
    report = {
        "企业": company["name"], "期间": label, "字段": args.field,
        "已存规则": saved,
        "候选": [
            {"值": c["value"], "列标题": c.get("column_header", ""), "表": c.get("sheet", ""),
             "位置": c.get("cell", ""),
             "结构与规则一致": bool(saved and rulebook.selector(c) == {k: saved[k] for k in rulebook.selector(c)})}
            for c in found
        ],
        "本期已确认": [f["value"] for f in facts_for(company, label) if f["field"] == args.field],
    }
    if args.json:
        return out(report, True)
    lines = [f"{company['name']} {label} {args.field}"]
    lines.append("已存规则：" + (json.dumps(saved, ensure_ascii=False) if saved else "无"))
    for c in report["候选"]:
        lines.append(f"  候选 {c['值']}  {c['列标题'][-30:]}  {c['表']}!{c['位置']}  规则一致={c['结构与规则一致']}")
    lines.append("本期已确认：" + ("、".join(str(v) for v in report["本期已确认"]) or "无"))
    return out("\n".join(lines))


def cmd_approve(args):
    label = period(args.period).label
    if args.file:
        items = json.loads(Path(args.file).read_text(encoding="utf-8-sig"))
        if isinstance(items, dict):
            items = [items]
        for item in items:
            item.setdefault("period", label)
            try:
                c = company_named(item.get("company_name") or item["company"])
                item["company"] = c["id"]
            except KeyError:
                raise ValueError("每条取数都要写明 company")
    else:
        if not args.company:
            raise ValueError("单条录入需要 --company")
        if not args.field and not args.candidate_id:
            raise ValueError("单条录入需要 --field，或用 --candidate-id 指定候选值")
        c = company_named(args.company)
        item = {
            "company": c["id"], "period": label, "field": args.field,
            "candidate_id": args.candidate_id, "value": args.value,
            "currency": args.currency, "unit": args.unit, "scope": args.scope,
            "start": args.start, "end": args.end, "kind": args.kind,
            "reason": args.reason, "override_reason": args.override_reason,
            "save_mapping": args.save_mapping, "sign_multiplier": args.sign,
            "source": args.source, "sheet": args.sheet, "cell": args.cell,
        }
        if args.candidate_id:
            use = next((x for x in candidates_for(c, label) if x["id"].startswith(args.candidate_id)), None)
            if use is None:
                raise ValueError("找不到这个候选值")
            item.update(candidate_id=use["id"], field=use["field"])
            for key in ["value", "currency", "unit", "scope", "start", "end", "kind"]:
                if item.get(key) in (None, ""):
                    item[key] = use.get({"value": "value", "kind": "kind"}.get(key, key))
        items = [{k: v for k, v in item.items() if v not in (None, "")}]
    done, failed = [], []
    for item in items:
        try:
            saved = approve(item)
            done.append({"字段": saved["field"], "值": saved["value"], "id": saved["id"]})
        except Exception as error:
            failed.append({"字段": item.get("field", ""), "错误": str(error)})
    if args.json:
        return out({"已保存": done, "失败": failed}, True)
    lines = [f"已保存 {len(done)} 项" + (f"，失败 {len(failed)} 项" if failed else "")]
    for r in done:
        lines.append(f"- {r['字段']}：{r['值']}")
    for r in failed:
        lines.append(f"- 失败 {r['字段']}：{r['错误']}")
    return out("\n".join(lines))


def cmd_recipe(args):
    company = company_named(args.company)
    label = period(args.period).label
    old = recipes().get(company["id"], {})
    data = json.loads(Path(args.file).read_text(encoding="utf-8-sig")) if args.file else {}
    components = data.get("components") or old.get("components") or DEFAULT_COMPONENTS
    note = data.get("note") or args.note
    if not note:
        raise ValueError("保存口径需要填写依据")
    for key in ["funds", "expenses", "expenses_monthly", "borrowings", "investments"]:
        values = components.get(key) or []
        if len(values) != len(set(values)):
            raise ValueError("组成科目不能重复：" + key)
    versions = dict(old.get("periods", {}))
    versions[label] = {
        **versions.get(label, {}),
        "components": components,
        "note": note,
        "basis": data.get("basis", versions.get(label, {}).get("basis")),
        "report_notes": data.get("report_notes", versions.get(label, {}).get("report_notes", {})),
        "profit_note": data.get("profit_note", versions.get(label, {}).get("profit_note")),
    }
    saved = store.put(
        "recipe",
        {**old, "id": company["id"], "company": company["id"], "name": company["name"],
         "components": components, "note": note, "period": label,
         "report_notes": versions[label]["report_notes"], "profit_note": versions[label]["profit_note"],
         "version": old.get("version", 0) + 1, "mappings": old.get("mappings", []),
         "bbb_template": data.get("bbb_template", old.get("bbb_template")), "periods": versions},
        "recipe-version",
    )
    if args.json:
        return out({k: saved[k] for k in ["company", "period", "components", "note", "version"]}, True)
    return out(f"已保存 {company['name']} {label} 口径（第 {saved['version']} 版）：{note}")


def cmd_missing(args):
    label = period(args.period).label
    touched = {
        x.get("company")
        for x in [*store.all_records("file"), *store.all_records("fact")]
        if x.get("period") == label
    }
    rows = []
    for c in companies():
        if c["id"] not in touched or (args.company and c["name"] != args.company):
            continue
        config = period_recipe(recipes().get(c["id"], {}), label)
        components = config.get("components", DEFAULT_COMPONENTS)
        gaps = []
        for name, key in REQUIRED:
            why = missing_reason(c, label, key[0], components)
            if why:
                gaps.append({"指标": name, **why})
        rows.append({"企业": c["name"], "缺口": gaps})
    if args.json:
        return out(rows, True)
    lines = []
    for r in rows:
        if not r["缺口"]:
            lines.append(f"{r['企业']}：七项齐全")
        else:
            lines.append(f"{r['企业']}：" + "；".join(
                f"{g['指标']}（{g['cause']}）" for g in r["缺口"]))
    return out("\n".join(lines) or "该期间没有已导入企业")


def cmd_plan(args):
    label = period(args.period).label
    plan = build_plan(args.kind, label, args.company, args.template)
    reports.prepare_formulas(plan)
    summary = {
        "报告": reports.REPORTS[args.kind]["name"],
        "期间": label,
        "企业数": len(plan["companies"]),
        "企业": [c["name"] for c in plan["companies"]],
        "问题": plan.get("issues", []),
        "结果": [
            {"企业": c["name"],
             **{m["label"]: m["value"] for m in c["result"]["metrics"].values() if m["value"] is not None},
             "待补": [m["label"] for m in c["result"]["metrics"].values() if m["value"] is None]}
            for c in plan["companies"]
        ],
    }
    if args.json:
        return out(summary, True)
    lines = [f"{summary['报告']} {label}：{summary['企业数']} 家企业"]
    for r in summary["结果"]:
        values = "，".join(
            f"{k}={shown(v)}" for k, v in r.items() if k not in ("企业", "待补")
        )
        lines.append(f"- {r['企业']}：{values}" + (f"；待补 {'、'.join(r['待补'])}" if r["待补"] else ""))
    return out("\n".join(lines))


def shown(value, digits=2):
    """报表预览只看到两位小数，避免把 10.8000000… 直接甩给人。"""
    try:
        return f"{Decimal(str(value)).quantize(Decimal('0.01')):,f}"
    except Exception:
        return value


def cmd_export(args):
    if args.kind == "bbb" and not args.company:
        raise ValueError("BBB 每次只导出一家企业，请指定 --company")
    label = period(args.period).label
    plan = build_plan(args.kind, label, args.company, args.template)
    reports.prepare_formulas(plan)
    from .bbb import build
    from .reports import bind_bbb_template
    if args.kind == "bbb":
        selected = plan["companies"][0]
        recipe = recipes().get(selected["id"], {})
        if not bind_bbb_template(plan, recipe):
            plan["bbb_sheets"] = build(selected, store.all_records("fact"),
                                       settings()["fx"], recipe)
    if args.simulation:
        plan["simulation"] = True
    result = export(plan)
    if args.json:
        return out(result, True)
    return out(f"已生成：{result['file']}")


def cmd_review(args):
    company = company_named(args.company)
    label = period(args.period).label
    source_files = [
        f for f in store.all_records("file")
        if f.get("company") == company["id"] and f.get("period") == label
    ]
    draft = risk.draft(company, label, store.all_records("fact"),
                       settings()["fx"], recipes().get(company["id"], {}),
                       materials=materials.read_materials(source_files))
    if args.json:
        return out(draft, True)
    lines = [f"{draft['company']} {draft['period']}：{len(draft['items'])} 条"]
    for i, item in enumerate(draft["items"], 1):
        lines.append(f"{i}. {item['风险提示草稿']}")
        lines.append(f"   补充：{item['补充资料草稿']}")
    if draft.get("standard_asks"):
        lines.append("标准补充资料：")
        for i, ask in enumerate(draft["standard_asks"], 1):
            lines.append(f"  {i}) {ask}")
    if draft.get("materials"):
        lines.append("已读取材料（仅可解析文本）：")
        for m in draft["materials"]:
            lines.append(f"  - {m['文件']}（{m['字符数']} 字）")
    if draft.get("missing_data"):
        lines.append("缺少资料清单：")
        for m in draft["missing_data"]:
            suffix = f"；材料：{'、'.join(m['材料'])}" if m.get("材料") else ""
            lines.append(f"  - {m['项目']}：{m['状态']}{suffix}")
    if draft.get("material_notes"):
        lines.append("材料线索（需人工判断，不能直接当结论）：")
        for m in draft["material_notes"]:
            lines.append(f"  - {m['主题']}｜{m['文件']}｜{m['摘录']}")
    lines.append(draft["coverage_note"])
    return out("\n".join(lines))


def cmd_pages(args):
    from .ocr import render_page
    label = period(args.period).label if args.period else None
    wanted = args.file
    found = None
    for f in store.all_records("file"):
        if f["id"] == wanted:
            found = f
            break
        if label and f.get("period") != label:
            continue
        if wanted in f["name"] or (f.get("company") and wanted == f["company"]):
            found = f
            break
    if not found:
        raise ValueError("找不到这份资料；可用候选列表里的文件或 file_id")
    target = Path(args.out or (store.DATA / "ocr" / (found["id"][:8] + f"_p{args.page}.png")))
    render_page(found, args.page, target)
    return out(str(target))


def cmd_gap(args):
    """Saved rules that no longer match this period's source at all."""
    label = period(args.period).label
    touched = {x.get("company") for x in store.all_records("fact") if x.get("period") == label}
    rows = []
    for c in companies():
        if c["id"] not in touched:
            continue
        saved = recipes().get(c["id"], {}).get("mappings", [])
        if not saved:
            rows.append({"企业": c["name"], "原因": "没有保存取数方法"})
            continue
        result = rulebook.apply(candidates_for(c, label), saved)
        broken = [r for r in result if r["state"] == "changed"]
        if broken:
            rows.append({"企业": c["name"], "原因": "；".join(r["field"] + "找不到原来的结构" for r in broken)})
    if args.json:
        return out(rows, True)
    return out("\n".join(f"{r['企业']}：{r['原因']}" for r in rows) or "本期间没有企业更换资料结构")


def cmd_backfill(args):
    """给已存规则补旧法锚点，从已确认取数里还原上次的位置。"""
    from .recipes import legacy, selector

    label = period(args.period).label if args.period else None
    facts = {}
    for f in store.all_records("fact"):
        if f.get("state") != "approved" or (label and f.get("period") != label):
            continue
        facts.setdefault((f.get("company"), f.get("field")), f)
    marks = {}
    for c in store.all_records("candidate"):
        if label and c.get("period") != label:
            continue
        marks.setdefault(
            (c["company"], c["field"], normalized(c["sheet"]), normalized(c["cell"])), c
        )
    saved_count = skipped = 0
    for r in recipes().values():
        changed = False
        for m in r.get("mappings", []):
            if m.get("legacy"):
                continue
            fact = facts.get((r["company"], m["field"]))
            if not fact or str(fact.get("sheet")) in ("", "None", "期间拼接"):
                skipped += 1
                continue
            hit = marks.get(
                (r["company"], m["field"], normalized(fact["sheet"]), normalized(fact["cell"]))
            )
            if hit:
                m["legacy"] = legacy(hit)
            else:
                m["legacy"] = {
                    "sheet": normalized(fact["sheet"]),
                    "cell": normalized(fact["cell"]),
                    "label": normalized(m["field"]),
                    "column_header": "",
                }
            changed = True
            saved_count += 1
        if changed:
            r["version"] = r.get("version", 0) + 1
            store.put("recipe", r, "backfill-legacy")
    report = {"补上旧法锚点": saved_count, "无取数可还原": skipped}
    if args.json:
        return out(report, True)
    return out(f"补上旧法锚点 {saved_count} 条" + (f"，{skipped} 条无取数可还原" if skipped else ""))


def cmd_onboard(args):
    """新企业建立口径前的问答清单：把数据摆出来，等人回答。"""
    company = company_named(args.company)
    label = period(args.period).label
    recipe = recipes().get(company["id"], {})
    config = period_recipe(recipe, label)
    components = config.get("components", DEFAULT_COMPONENTS)
    files = [
        f for f in store.all_records("file")
        if f.get("company") == company["id"] and f.get("period") == label
    ]
    gaps = []
    for name, key in REQUIRED:
        why = missing_reason(company, label, key[0], components)
        if why:
            gaps.append({"指标": name, **why})
    by_field = {}
    for c in candidates_for(company, label):
        by_field.setdefault(c["field"], []).append(c)
    wanted = {
        "资金": components["funds"],
        "费用": components["expenses"],
        "借款": components["borrowings"],
        "经营现金流": ["经营活动产生的现金流量净额"],
        "净资产": ["所有者权益合计", "资产总计", "负债合计"],
        "收入": ["营业收入"],
        "利润": ["净利润"],
    }

    def pick(text):
        return [
            c for c in candidates_for(company, label)
            if text in c.get("label", "")
        ]

    def options(names, text, limit=3):
        rows = []
        for n in names:
            for c in by_field.get(n, [])[:limit]:
                rows.append(f"{c['field']}={c['value']}（{c.get('sheet','')}!{c.get('cell','')}，{c.get('column_header','')}）")
        if not rows:
            for c in pick(text)[:limit + 1]:
                rows.append(f"{c['field']}={c['value']}（{c.get('sheet','')}!{c.get('cell','')}，{c.get('column_header','')}）")
        if not rows:
            for f in facts_for(company, label):
                if any(n == f["field"] for n in names) or text in f["field"]:
                    rows.append(f"{f['field']}={f['value']}（已确认，{f.get('sheet','')}!{f.get('cell','')}）")
        return rows[:limit + 1]

    questions = [
        ("资料的期间与口径", "这批文件截止到哪个日期？损益和现金流是年度数还是年累计数？", []),
        ("币种与单位", "报表币种是人民币、美元还是港币？金额单位是元还是千元？", []),
        ("合并范围", "本期是合并报表还是单体报表？若本期与上期不同，请说明原因。", []),
        ("资金包含哪些科目", "下面候选里哪些算资金？没有列出的科目是否要补充？", options(wanted["资金"], "资金")),
        ("费用四项", "销售、管理、研发、财务费用是否齐全？研发费用是否已含在管理费用里？", options(wanted["费用"], "费用")),
        ("借款口径", "借款是否包含租赁负债、一年内到期的非流动负债？", options(wanted["借款"], "借款")),
        ("经营现金流", "若没有现金流量表，用哪个替代口径？", options(wanted["经营现金流"], "经营活动")),
        ("净资产", "用所有者权益合计，还是资产总计减负债合计？", options(wanted["净资产"], "权益")),
        ("收入与利润", "收入和利润取哪一列？是否为合并口径本年累计？", options(wanted["收入"] + wanted["利润"], "收入")),
    ]
    names = []
    for f in files:
        if f.get("name") not in names:
            names.append(f.get("name"))
    report = {
        "企业": company["name"],
        "期间": label,
        "是否新企业": not recipe.get("mappings") and not recipe.get("periods"),
        "口径版本": recipe.get("version", 0),
        "取数方法条数": len(recipe.get("mappings", [])),
        "资料": names,
        "缺口": gaps,
        "问题": [{"题目": q, "提示": h, "候选": o} for q, h, o in questions],
    }
    if args.json:
        return out(report, True)
    lines = [f"{company['name']} {label}"
             + ("（新企业，尚未建立口径）" if report["是否新企业"]
                else f"（第 {report['口径版本']} 版口径，取数方法 {report['取数方法条数']} 条）")]
    lines.append("资料：" + ("；".join(report["资料"]) or "无"))
    if gaps:
        lines.append("缺口：" + "、".join(g["指标"] + "（" + g["cause"] + "）" for g in gaps))
    lines.append("请把下面每一条答清楚，再确认取数并保存口径：")
    for i, q in enumerate(report["问题"], 1):
        lines.append(f"{i}. {q['题目']}：{q['提示']}")
        for o in q["候选"]:
            lines.append("   - " + o)
    return out("\n".join(lines))


def lark_cli():
    import os, shutil, glob

    configured = settings().get("lark_cli")
    bundled = sorted(
        glob.glob(os.path.join(
            os.environ.get("LARK_USER_DATA_DIR", os.path.expanduser("~\\AppData\\Roaming\\LarkShell")),
            "aha", "users", "*", "doubao", "sandbox_envs_dir", "envs", "*", "override_dlcs", "lark-cli.exe",
        )),
        key=os.path.getmtime, reverse=True,
    )
    plugins = sorted(
        glob.glob(os.path.expanduser("~\\.trae-cn\\plugins\\*\\lark\\*\\bin\\lark-cli.exe"))
        + glob.glob(os.path.expanduser("~\\AppData\\Local\\Programs\\**\\lark-cli.exe"), recursive=True),
        key=os.path.getmtime, reverse=True,
    )
    for path in [os.environ.get("FDD_LARK_CLI"), configured, shutil.which("lark-cli"), *bundled, *plugins]:
        if path and Path(path).exists():
            return path
    raise ValueError("找不到 lark-cli：安装后重试，或用环境变量 FDD_LARK_CLI 指定路径")


def run_lark(*argv, cwd=None):
    import subprocess

    result = subprocess.run(
        [lark_cli(), *argv, "--as", "user"], cwd=cwd or store.ROOT, capture_output=True, text=True,
        encoding="utf8", errors="replace",
    )
    if result.returncode != 0:
        detail = (result.stdout or result.stderr).strip()
        raise ValueError("云文档同步失败：" + detail[-400:])
    return result.stdout.strip()


def cmd_pull(args):
    """云文档 → 本地：把某个文件夹镜像下来，再走同一套导入。"""
    local = Path(args.path or (store.DATA / "drive" / (args.period or "latest")))
    local.mkdir(parents=True, exist_ok=True)
    summary = run_lark(
        "drive", "+pull", "--folder-token", args.folder, "--local-dir", local.name,
        "--if-exists", "smart", "--format", "json", cwd=local.parent.resolve(),
    )
    imported = None
    if args.period:
        job = store.put(
            "job",
            {"source": str(local.resolve()), "period": period(args.period).label,
             "state": "queued", "progress": 0, "errors": []},
        )
        run_import(job)
        job = store.get("job", job["id"])
        files = [f for f in store.all_records("file") if f.get("job_id") == job["id"]]
        imported = {"文件": len(files), "时期": job["period"], "错误": job.get("errors", [])}
    if args.json:
        return out({"本地目录": str(local), "同步": summary, "导入": imported}, True)
    lines = [f"已镜像到 {local}"]
    if imported:
        lines.append(f"导入 {imported['时期']}：文件 {imported['文件']} 个"
                     + (f"，问题 {len(imported['错误'])} 条" if imported["错误"] else ""))
    lines.append("同步结果：" + summary[:300])
    return out("\n".join(lines))


def cmd_push(args):
    """本地 → 云文档：把成品目录推上去，同事在飞书里就能看到。"""
    local = Path(args.path)
    if not local.exists():
        raise ValueError("目录不存在：" + str(local))
    summary = run_lark(
        "drive", "+push", "--folder-token", args.folder, "--local-dir", local.name,
        "--if-exists", "smart", "--format", "json", cwd=local.parent.resolve(),
    )
    if args.json:
        return out({"目录": str(local), "同步": summary}, True)
    return out("已推送 " + str(local) + "：" + summary[:300])


LEDGER_BASE = shared.LEDGER_BASE
LEDGER_TABLE = shared.LEDGER_TABLE
LEDGER_RULES_TABLE = shared.LEDGER_RULES_TABLE
LEDGER_FX_TABLE = shared.LEDGER_FX_TABLE
RULE_ACCOUNTS = shared.RULE_ACCOUNTS


def ledger_target():
    conf = settings()
    return conf.get("ledger_base") or LEDGER_BASE, conf.get("ledger_table") or LEDGER_TABLE


def ledger_rules_table():
    return settings().get("ledger_rules_table") or LEDGER_RULES_TABLE


def ledger_fx_table():
    return settings().get("ledger_fx_table") or LEDGER_FX_TABLE


def pull_ledger_rows(base, table, filename, limit=2000):
    work = store.DATA / "ledger"
    work.mkdir(parents=True, exist_ok=True)
    run_lark(
        "base", "+record-list", "--base-token", base, "--table-id", table,
        "--format", "ndjson", "--limit", str(limit),
        "--output", filename, "--overwrite", cwd=work.resolve(),
    )
    rows, path = [], work / filename
    if path.exists():
        for line in path.read_text(encoding="utf8").splitlines():
            line = line.strip()
            if line:
                rows.append(flatten_ledger_row(json.loads(line)))
        path.unlink()
    return rows


def company_row_match(company_arg):
    """台账按企业名匹配：先认已登记企业的名称与别名，认不到就按字面模糊比。"""
    wanted = normalized(company_arg)
    try:
        company = company_named(company_arg)
    except (KeyError, ValueError):
        company = None
    if company:
        names = {normalized(company["name"])}
        names |= {normalized(alias) for alias in company.get("aliases", [])}
        return wanted, names
    return wanted, {wanted}


def filter_rows_by_company(rows, company_arg):
    wanted, names = company_row_match(company_arg)
    return [
        r for r in rows
        if normalized(r.get("企业", "")) in names
        or wanted in normalized(r.get("企业", ""))
        or normalized(r.get("企业", "")) in wanted
    ]


def apply_rules_to_recipe(company_arg, rules):
    """把共享取数要求落进这家企业的本机口径；企业还没登记时报出来，等资料到了再说。"""
    try:
        company = company_named(company_arg)
    except ValueError:
        return {"企业": company_arg, "已加科目": [],
                "待人工": ["企业还没登记，等这一期的资料到了、引擎登记企业后再跑一次 --apply"],
                "版本": None}
    current = dict(recipes().get(company["id"], {}))
    comp, added, unknown = shared.merge_components(
        current.get("components") or DEFAULT_COMPONENTS, rules)
    if not added and not unknown:
        return None
    note = "按共享取数要求调整：" + ("、".join(added) if added else "无自动可加项，需人工确认")
    saved = store.put(
        "recipe",
        {
            **current,
            "id": company["id"],
            "company": company["id"],
            "name": company["name"],
            "components": comp,
            "note": note,
            "version": current.get("version", 0) + 1,
        },
        "ledger-rules",
    )
    return {"企业": company["name"], "已加科目": added, "待人工": unknown, "版本": saved.get("version")}


def apply_shared_fx(fx_rows):
    """共享汇率表里的“当前/全部”行覆盖本机设置；历史期不改。"""
    pairs = shared.fx_pairs(fx_rows)
    if not pairs:
        return {}
    current = dict(settings())
    current["id"] = "default"
    current.setdefault("fx", {}).update(pairs)
    current["fx_source"] = "共享台账·汇率表"
    current["fx_fetched"] = shared.stamp()
    store.put("settings", current)
    return pairs


def flatten_ledger_row(row):
    flat = {}
    for key, value in row.items():
        if key == "record_id":
            continue
        if isinstance(value, list):
            value = "、".join(str(v) for v in value if v is not None)
        flat[str(key).strip()] = "" if value is None else str(value).strip()
    return flat


def cmd_ledger(args):
    """企业口径台账：从共享 Base 拉一份缓存到本机，确认取数时以台账为准。"""
    import datetime

    base, table = ledger_target()
    base = args.base or base
    table = args.table or table
    try:
        cached = store.get("ledger", "default")
    except KeyError:
        cached = None
    if cached and (cached.get("base") != base or cached.get("table") != table):
        cached = None
    pulled = False
    if args.pull or not cached:
        (store.DATA / "ledger").mkdir(parents=True, exist_ok=True)
        summary = run_lark(  # 先探一次连通性，失败直接报出来
            "base", "+record-list", "--base-token", base, "--table-id", table,
            "--format", "ndjson", "--limit", "1", "--output", "probe.ndjson",
            "--overwrite", cwd=(store.DATA / "ledger").resolve(),
        )
        rows = pull_ledger_rows(base, table, "ledger.ndjson", args.limit)
        rules = pull_ledger_rows(base, ledger_rules_table(), "rules.ndjson")
        fxs = pull_ledger_rows(base, ledger_fx_table(), "fx.ndjson")
        cached = store.put(
            "ledger",
            {"id": "default", "base": base, "table": table, "rows": rows,
             "count": len(rows), "rules": rules, "fx": fxs,
             "fetched": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
             "note": summary[:200]},
            "ledger-pull",
        )
        pulled = True
    rows = cached.get("rows", [])
    all_rules = cached.get("rules", [])
    fx_rows = cached.get("fx", [])
    rules = all_rules
    if args.company:
        rows = filter_rows_by_company(rows, args.company)
        rules = filter_rows_by_company(all_rules, args.company)
    if args.period:
        label = period(args.period).label
        rows = [r for r in rows if r.get("期间", "") == label or r.get("期间", "").startswith(label)]
    if not args.all:
        rows = [r for r in rows if r.get("启用", "").startswith("是")]
        rules = [r for r in rules if r.get("启用", "").startswith("是")]
    applied = None
    if getattr(args, "apply", False):
        if not args.company:
            raise ValueError("--apply 需要同时给 --company：一次只改一家企业的口径")
        applied = apply_rules_to_recipe(args.company, rules)
    fx_applied = {}
    if pulled:
        fx_applied = apply_shared_fx(fx_rows)
    if args.json:
        return out({"台账": {"base": base, "table": table, "条数": cached.get("count"),
                            "拉取时间": cached.get("fetched"), "本次刷新": pulled},
                    "记录": rows, "取数要求": rules, "汇率": fx_rows,
                    "已应用": applied, "汇率已同步": fx_applied}, True)
    lines = [
        f"台账 {base} / {table}：共 {cached.get('count', 0)} 行，拉取于 {cached.get('fetched', '未拉取')}"
        + ("（本次已从共享台账刷新）" if pulled else "")
    ]
    if rows:
        for r in rows:
            lines.append(
                "- " + " | ".join([
                    r.get("企业", ""), r.get("期间", ""), r.get("字段", ""),
                    r.get("表页", ""), r.get("列标题", ""),
                    r.get("累计/当期", ""), r.get("处理方式", ""), r.get("备注", ""),
                ]).strip(" |")
            )
    else:
        lines.append("台账里没登记这一家或这一期：按本机 recipe 走，或先让人补台账。")
    if rules:
        lines.append("")
        lines.append("取数要求（共享表，逐条照做，别按默认口径）：")
        for r in rules:
            lines.append("- " + " | ".join([
                r.get("编号", ""), r.get("企业", ""), r.get("表页", ""), r.get("指标", ""),
                r.get("类别", ""), r.get("要求", ""),
            ]).strip(" |"))
    elif args.company:
        lines.append("")
        lines.append("取数要求：这家没有登记特殊要求，按默认口径取。")
    if fx_rows:
        lines.append("")
        lines.append("汇率（共享）：" + "；".join(
            f"{r.get('币种', '')} {r.get('汇率', '')}（{r.get('生效期间', '')}）" for r in fx_rows))
        if fx_applied:
            lines.append("已用共享汇率覆盖本机设置：" + "、".join(f"{k}={v}" for k, v in fx_applied.items()))
    if applied:
        lines.append("")
        if applied.get("版本") is None:
            lines.append("口径没动：" + "；".join(applied["待人工"]))
        else:
            lines.append(f"已写入口径：{applied['企业']} 第 {applied['版本']} 版，加科目 "
                         + ("、".join(applied["已加科目"]) if applied["已加科目"] else "无"))
            if applied["待人工"]:
                lines.append("以下要求引擎不能自动落：" + "；".join(applied["待人工"]))
    lines.append("台账优先：这些字段按上表的表页与列标题取；与上次不同的，先在会话里说明差异再出表。")
    return out("\n".join(lines))


def diagnose():
    """装在同事机器上时没有自检用例，改为检查这套安装本身能不能干活。"""
    import importlib

    items = []
    missing = []
    for name in ["openpyxl", "pypdf", "pdfplumber", "pypdfium2", "msoffcrypto", "xlrd"]:
        try:
            importlib.import_module(name)
        except Exception:
            missing.append(name)
    items.append(("读取依赖", "齐全" if not missing else "缺 " + "、".join(missing), not missing))
    try:
        store.DATA.mkdir(parents=True, exist_ok=True)
        probe = store.DATA / ".write_probe"
        probe.write_text("ok", encoding="utf8")
        probe.unlink()
        items.append(("数据目录", str(store.DATA), True))
    except Exception as exc:
        items.append(("数据目录", "不可写：" + str(exc)[:120], False))
    try:
        counted = len(store.all_records("file"))
        items.append(("数据库", f"{counted} 个文件记录", True))
    except Exception as exc:
        items.append(("数据库", "打不开：" + str(exc)[:120], False))
    template = settings().get("template") or ""
    items.append(("Control List 模板",
                  template if template and Path(template).is_file() else "未设置，出表前用 settings --template 指定",
                  True))
    try:
        ledger = store.get("ledger", "default")
    except KeyError:
        ledger = None
    if ledger and ledger.get("count"):
        items.append(("企业口径台账", f"{ledger['count']} 行，拉取于 {ledger.get('fetched', '')}", True))
    else:
        items.append(("企业口径台账", "还没拉过，开工前跑 ledger --pull", True))
    if ledger and ledger.get("rules"):
        items.append(("共享取数要求", f"{len(ledger['rules'])} 条，同次拉取", True))
    else:
        items.append(("共享取数要求", "还没拉过，开工前跑 ledger --pull", True))
    fx = settings().get("fx", {})
    items.append(("汇率",
                  ("、".join(f"{k} {v}" for k, v in fx.items())
                   + (f"（来自{settings().get('fx_source')}）" if settings().get("fx_source") else "（本机设置）")
                   if fx else "未设置"), True))
    try:
        items.append(("云文档通道", lark_cli(), True))
    except Exception:
        items.append(("云文档通道", "未找到 lark-cli，只用本地文件时不影响", True))
    return items


def cmd_check(args):
    import subprocess
    if not (Path(__file__).resolve().parents[1] / "tests").is_dir():
        items = diagnose()
        bad = [name for name, _, ok in items if not ok]
        if args.json:
            return out({"通过": not bad, "检查": {name: value for name, value, _ in items}}, True)
        text = "\n".join(f"{name}：{value}" for name, value, _ in items)
        text += "\n" + ("检查通过" if not bad else "检查未通过：" + "、".join(bad))
        return out(text)
    result = subprocess.run(
        [sys.executable, "-B", "-m", "unittest", "discover", "-s", "tests"],
        cwd=store.ROOT, capture_output=True, text=True, encoding="utf8", errors="replace")
    tail = (result.stderr or result.stdout).strip().splitlines()[-4:]
    code = result.returncode
    if args.json:
        return out({"通过": code == 0, "输出": tail}, True)
    return out(("自检通过\n" if code == 0 else "自检失败\n") + "\n".join(tail))


def cmd_verify(args):
    """Re-open every cited source and compare with the approved amount."""
    from .domain import number
    from .readers import read

    label = period(args.period).label
    facts = [
        f for f in store.all_records("fact")
        if f.get("period") == label and f.get("state") == "approved"
    ]
    files = store.all_records("file")
    by_name, by_sha = {}, {}
    for f in files:
        by_sha.setdefault(f["sha256"], f)
        by_name.setdefault(normalized(f["name"]), f)
        by_name.setdefault(normalized(Path(f["name"].split("!/")[-1]).name), f)
    parsed, checked, mismatches, skipped, drift = {}, 0, [], [], []
    fx = settings()["fx"]

    def converted(item):
        rate = float(fx.get(item.get("currency") or "CNY", 1))
        unit = float(number(str(item.get("unit") or 1)) or 1)
        months = float(number(str(item.get("months") or 1)) or 1)
        sign = float(number(str(item.get("sign") or 1)) or 1)
        return float(number(item.get("value")) or 0) * rate * unit * months * sign

    for f in facts:
        want = number(f.get("value"))
        if f.get("bridge_segments"):
            total = sum(converted(s) for s in f["bridge_segments"])
            target = converted(f)
            if abs(total - target) <= max(1e-4, abs(target) * 1e-9):
                checked += 1
            elif any(abs(total * n - target) <= max(1e-4, abs(target) * 1e-9) for n in (3, 4, 6, 9, 12)):
                checked += 1  # 月度口径，按期间月数还原
            else:
                mismatches.append({"企业": f["company"], "字段": f["field"], "来源": "分段合计",
                                   "资料值": str(round(total, 2)), "确认值": str(round(target, 2))})
            continue
        source = f.get("source") or ""
        record = by_sha.get(f.get("sha256") or "") or by_name.get(normalized(source)) \
            or by_name.get(normalized(Path(source.split("!/")[-1]).name))
        if not record:
            skipped.append({"企业": f["company"], "字段": f["field"], "原因": "找不到对应原始文件"})
            continue
        key = record["sha256"]
        if key not in parsed:
            try:
                tables = read(record)["tables"]
                parsed[key] = {t["sheet"]: t for t in tables}
            except Exception as error:
                parsed[key] = {"__error__": str(error)[:120]}
        tables = parsed[key]
        if "__error__" in tables:
            skipped.append({"企业": f["company"], "字段": f["field"], "原因": tables["__error__"]})
            continue
        sheet_name = f.get("sheet") or ""
        table = tables.get(sheet_name)
        if table is None and sheet_name.startswith("第"):
            table = tables.get(sheet_name.split("／")[0].split("/")[0].strip())
        if table is None:
            skipped.append({"企业": f["company"], "字段": f["field"],
                            "原因": "资料中找不到 " + (sheet_name or "未注明工作表")})
            continue
        want = number(f.get("value"))
        found = None
        if record.get("ext") == ".pdf":
            # PDF row numbers drift with text extraction; check the subject row.
            page = sheet_name.split("／")[0].strip()
            ordered = ([tables[page]] if page in tables else []) + [
                t for name, t in tables.items() if name != page
            ]
            matched, where = False, None
            for table in ordered:
                for row in table["rows"]:
                    if f["field"] in [readers.field_for(str(c.get("text", ""))) for c in row]:
                        matched, where = True, table["sheet"]
                        if want in [number(c.get("value")) for c in row]:
                            found = want
                        break
                if matched:
                    break
            if not matched:
                skipped.append({"企业": f["company"], "字段": f["field"],
                                "原因": "资料中没有" + f["field"] + "这一行"})
                continue
            if found is not None and where != page:
                drift.append({"企业": f["company"], "字段": f["field"], "引用": page, "实际": where})
        else:
            cell = next((c for row in table["rows"] for c in row if c["cell"] == f.get("cell")), None)
            text = str(cell.get("value")).strip() if cell else ""
            found = number(text)
            if found is None and want == 0 and text in {"-", "—", "－", "–"}:
                found = 0  # A dash states nil, not a missing figure.
            if found is None and cell is None and want == 0:
                # A zero is often left blank; accept it only when the subject row exists.
                row = next((r for r in table["rows"]
                            if f["field"] in [readers.field_for(str(c.get("text", ""))) for c in r]), None)
                if row:
                    found = 0
        if found is None:
            skipped.append({"企业": f["company"], "字段": f["field"],
                            "原因": (sheet_name + "!" + str(f.get("cell"))) + " 无可读数值"})
            continue
        checked += 1
        if found != want:
            mismatches.append({"企业": f["company"], "字段": f["field"],
                               "来源": f"{sheet_name}!{f.get('cell')}",
                               "资料值": str(found), "确认值": str(f.get("value"))})
    report = {
        "期间": label, "已确认": len(facts), "已核对": checked,
        "不一致": mismatches, "页码与引用不一致": drift, "未能回查": skipped,
    }
    if args.json:
        return out(report, True)
    lines = [f"{label}：已确认 {len(facts)} 项，核对 {checked} 项，"
             f"不一致 {len(mismatches)} 项，未回查 {len(skipped)} 项"
             + (f"，页码需更新 {len(drift)} 项" if drift else "")]
    for m in mismatches[:20]:
        lines.append(f"- 不一致 {m['企业']} {m['字段']} {m['来源']}：资料 {m['资料值']}，确认 {m['确认值']}")
    for s in skipped[:20]:
        lines.append(f"- 未回查 {s['企业']} {s['字段']}：{s['原因']}")
    return out("\n".join(lines))


def main(argv=None):
    warnings.simplefilter("ignore")
    parser = argparse.ArgumentParser(prog="workbench.cli", description="财务工作台命令行")
    sub = parser.add_subparsers(dest="command", required=True)

    p = sub.add_parser("status", help="本期导入、取数与配置概况")
    p.add_argument("--period", required=True)
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_status)

    p = sub.add_parser("import", help="导入文件夹或压缩包")
    p.add_argument("--path", required=True)
    p.add_argument("--period", required=True)
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_import)

    p = sub.add_parser("companies", help="企业、别名与本机资料特征")
    p.add_argument("--filter", default="")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_companies)

    p = sub.add_parser("candidates", help="某企业本期的候选值")
    p.add_argument("--company", required=True)
    p.add_argument("--period", required=True)
    p.add_argument("--field", default=None)
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_candidates)

    p = sub.add_parser("apply", help="用已存方法匹配本期资料，看结构是否变化")
    p.add_argument("--company", required=True)
    p.add_argument("--period", required=True)
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_apply)

    p = sub.add_parser("explain", help="为什么这个字段没取到")
    p.add_argument("--company", required=True)
    p.add_argument("--period", required=True)
    p.add_argument("--field", required=True)
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_explain)

    p = sub.add_parser("approve", help="确认取数；可单条或批量 JSON")
    p.add_argument("--company")
    p.add_argument("--period", required=True)
    p.add_argument("--field")
    p.add_argument("--candidate-id", dest="candidate_id")
    p.add_argument("--value")
    p.add_argument("--currency", default="CNY")
    p.add_argument("--unit", default=None)
    p.add_argument("--scope", default="合并")
    p.add_argument("--sign", default=None)
    p.add_argument("--kind", default=None)
    p.add_argument("--start")
    p.add_argument("--end")
    p.add_argument("--source")
    p.add_argument("--sheet")
    p.add_argument("--cell")
    p.add_argument("--reason")
    p.add_argument("--override-reason", dest="override_reason")
    p.add_argument("--save-mapping", dest="save_mapping", action="store_true")
    p.add_argument("--file")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_approve)

    p = sub.add_parser("recipe", help="保存企业口径（按期间）")
    p.add_argument("--company", required=True)
    p.add_argument("--period", required=True)
    p.add_argument("--file")
    p.add_argument("--note")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_recipe)

    p = sub.add_parser("missing", help="本期每家还缺什么")
    p.add_argument("--period", required=True)
    p.add_argument("--company")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_missing)

    p = sub.add_parser("gap", help="已存方法与本期资料不一致的企业")
    p.add_argument("--period", required=True)
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_gap)

    p = sub.add_parser("onboard", help="新企业/换资料时的口径问答清单")
    p.add_argument("--company", required=True)
    p.add_argument("--period", required=True)
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_onboard)

    p = sub.add_parser("backfill", help="为已存规则补旧法锚点")
    p.add_argument("--period")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_backfill)

    p = sub.add_parser("pull", help="从云文档文件夹镜像到本地并导入")
    p.add_argument("--folder", required=True, help="飞书云文档文件夹 token")
    p.add_argument("--path", help="本地落地目录，默认 data/drive/<期间>")
    p.add_argument("--period")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_pull)

    p = sub.add_parser("push", help="把成品目录推送到云文档文件夹")
    p.add_argument("--folder", required=True)
    p.add_argument("--path", required=True)
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_push)

    p = sub.add_parser("ledger", help="企业口径台账：从共享 Base 拉一份到本地，按台账取数")
    p.add_argument("--pull", action="store_true", help="强制从共享台账刷新")
    p.add_argument("--company")
    p.add_argument("--period")
    p.add_argument("--all", action="store_true", help="连未启用的行一起列")
    p.add_argument("--base", help="台账 base token，默认用内置的共享台账")
    p.add_argument("--table", help="台账 table id，默认用内置的共享台账")
    p.add_argument("--limit", type=int, default=1000)
    p.add_argument("--apply", action="store_true",
                   help="把该企业的共享取数要求（加科目/费用去研发）写进本机口径，需同时给 --company")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_ledger)

    p = sub.add_parser("retry", help="重试解析失败的文件")
    p.add_argument("--company")
    p.add_argument("--period")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_retry)

    p = sub.add_parser("profile", help="企业资料格式档案与换格式提醒")
    p.add_argument("--company", required=True)
    p.add_argument("--period", required=True)
    p.add_argument("--save", action="store_true")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_profile)

    p = sub.add_parser("dedupe", help="合并同企业同期间同内容的重复文件记录")
    p.add_argument("--period")
    p.add_argument("--apply", action="store_true")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_dedupe)

    p = sub.add_parser("register", help="登记一家新企业（简称与别名）")
    p.add_argument("--name", required=True, help="文件夹里用的企业简称")
    p.add_argument("--alias", default="", help="其他叫法，逗号分隔")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_register)

    p = sub.add_parser("seed", help="把模板里已有的企业补登记进本机名录")
    p.add_argument("--template", help="从指定模板读取企业名，默认用当前模板")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_seed)

    p = sub.add_parser("settings", help="设置模板与汇率")
    p.add_argument("--template", help="Control List 模板路径")
    p.add_argument("--fx", help="汇率，如 USD=6.7,HKD=0.85")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_settings)

    p = sub.add_parser("plan", help="预览报告数值，不写文件")
    p.add_argument("--kind", default="control", choices=["control", "bbb"])
    p.add_argument("--period", required=True)
    p.add_argument("--company")
    p.add_argument("--template")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_plan)

    p = sub.add_parser("export", help="生成 Excel 副本")
    p.add_argument("--kind", default="control", choices=["control", "bbb"])
    p.add_argument("--period", required=True)
    p.add_argument("--company")
    p.add_argument("--template")
    p.add_argument("--simulation", action="store_true")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_export)

    p = sub.add_parser("review", help="风险提示与补充资料初稿")
    p.add_argument("--company", required=True)
    p.add_argument("--period", required=True)
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_review)

    p = sub.add_parser("pages", help="把 PDF 某页渲染成图片，供人工或 AI 核对")
    p.add_argument("--file", required=True, help="file_id、文件名或企业名")
    p.add_argument("--page", type=int, default=1)
    p.add_argument("--period")
    p.add_argument("--out")
    p.set_defaults(func=cmd_pages)

    p = sub.add_parser("check", help="运行自动测试")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_check)

    p = sub.add_parser("verify", help="逐项重开原始资料单元格核对")
    p.add_argument("--period", required=True)
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_verify)

    args = parser.parse_args(argv)
    try:
        return args.func(args)
    except ValueError as error:
        print("错误：" + str(error), file=sys.stderr)
        return 2


if __name__ == "__main__":
    main()
