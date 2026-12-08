"""Execute a reviewed export plan on a new file using Excel's native insertion engine."""

import json, subprocess, os, hashlib, re, shutil
from datetime import datetime
from pathlib import Path
from .store import ROOT


def clear_outline_residue(path):
    """Excel can retain outline attributes on blank columns beyond UsedRange."""
    from zipfile import ZipFile
    changes = {}
    with ZipFile(path) as source:
        for name in source.namelist():
            if not re.fullmatch(r'xl/worksheets/sheet\d+\.xml', name):
                continue
            original = source.read(name)
            cleaned = re.sub(rb'<(?:row|col)\b[^>]*>',
                             lambda match: re.sub(rb' (?:outlineLevel|collapsed)="[^"]*"', b'', match[0]), original)
            if cleaned != original:
                changes[name] = cleaned
        if not changes:
            return
        temporary = path.with_suffix('.view.xlsx')
        try:
            with ZipFile(temporary, 'w') as target:
                for item in source.infolist():
                    target.writestr(item, changes.get(item.filename, source.read(item.filename)))
                target.comment = source.comment
        except Exception:
            temporary.unlink(missing_ok=True)
            raise
    temporary.replace(path)


def export(plan):
    if os.name != "nt":
        raise ValueError(
            "保持Control List原格式的导出需要Windows桌面Excel；其他平台可导出预览计划"
        )
    out = ROOT / "outputs"
    out.mkdir(exist_ok=True)
    label = "Control List" if plan["kind"] == "control" else "BBB " + plan["companies"][0]["name"]
    label = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", label)
    base = ("模拟 " if plan.get("simulation") else "") + f'{label} {plan["period"]} ver{datetime.now():%m%d}'
    exports = ROOT / "data" / "exports"
    exports.mkdir(parents=True, exist_ok=True)
    sequence = 1
    while True:
        stem = base + (f"_{sequence}" if sequence > 1 else "")
        work = exports / stem
        if (out / (stem + ".xlsx")).exists():
            sequence += 1
            continue
        try:
            work.mkdir()
            break
        except FileExistsError:
            sequence += 1
    plan_path = work / "plan.json"
    output = out / (stem + ".xlsx")
    plan.update(output=str(output.resolve()))
    # Bind a workbook opened by an isolated real Excel process. WPS can hijack Excel.Application.
    from openpyxl import Workbook

    bootstrap = work / "bootstrap.xlsx"
    boot = Workbook()
    boot.save(bootstrap)
    boot.close()
    plan["bootstrap"] = str(bootstrap.resolve())
    addon = work / "calculations.xlsx"
    definitions = plan.get("bbb_sheets", [])
    book = Workbook() if definitions else None
    if book:
        book.remove(book.active)
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    from .reports import update_record
    record = update_record(plan)
    if record:
        (work / "updates.json").write_text(json.dumps(record["rows"], ensure_ascii=False), encoding="utf8")
    for definition in definitions:
        sheet = book.create_sheet(definition["name"])
        for row in definition["rows"]:
            sheet.append(row)
        for row in sheet:
            for cell in row:
                if isinstance(cell.value, str):
                    cell.data_type = "s"
                cell.font = Font(name="等线", size=11, bold=cell.row == 1)
        for address, formula in definition["formulas"].items():
            sheet[address] = formula
        for col in range(1, sheet.max_column + 1):
            sheet.column_dimensions[get_column_letter(col)].width = 18
    if book:
        book.save(addon)
        book.close()
        plan["addon"] = str(addon.resolve())
    plan_path.write_text(json.dumps(plan, ensure_ascii=False), encoding="utf8")
    original = Path(plan["template"]) if plan.get("template") else None
    before = hashlib.sha256(original.read_bytes()).hexdigest() if original else None
    if plan.get("template_check", {}).get("sha256", before) != before:
        raise ValueError("模板自预览后发生变化，请重新预览")
    try:
        shell = shutil.which("powershell.exe") or r"C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe"
        proc = subprocess.Popen(
            [
                shell,
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                str(Path(__file__).with_name("excel_export.ps1")),
                "-PlanPath",
                str(plan_path),
            ],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf8",
            errors="replace",
            creationflags=0x08000000,
        )
        try:
            stdout, stderr = proc.communicate(timeout=600)
        except subprocess.TimeoutExpired:
            subprocess.run(
                ["taskkill", "/PID", str(proc.pid), "/T", "/F"],
                capture_output=True,
                creationflags=0x08000000,
            )
            proc.communicate(timeout=15)
            output.unlink(missing_ok=True)
            raise RuntimeError(
                "副本导出超过4分钟，已停止本次独立导出进程；未交付未完成文件"
            )
    finally:
        try:
            bootstrap.unlink(missing_ok=True)
        except PermissionError:
            pass
        try:
            addon.unlink(missing_ok=True)
        except PermissionError:
            pass
    if original and hashlib.sha256(original.read_bytes()).hexdigest() != before:
        raise RuntimeError("源文件发生变化，停止交付，请核对原文件")
    if proc.returncode or not output.exists():
        output.unlink(missing_ok=True)
        raise RuntimeError("Excel副本导出失败：" + (stderr or stdout)[-1500:])
    clear_outline_residue(output)
    return {
        "file": output.name,
        "download": "/api/download?name=" + output.name,
        "audit": plan_path.name,
        "message": "报表已生成",
    }
