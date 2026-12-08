"""Prepare readable copies of financial sources and expose every spreadsheet row."""

import io
import json
import re
import zipfile
from pathlib import Path
from .store import DATA, all_records


def financial_file(name):
    """Explicitly unrelated documents stay outside financial-table extraction."""
    base = re.split(r"[\\/]", name)[-1]
    if re.search(r'(^BBB[-_ ]|^~\$|^\._)', base, re.I):
        return False
    if re.search(r'财务|财报|报表|资产负债|利润表|现金流|financial|balance.sheet|cash.?flow|profit|P[&＆]L', base, re.I):
        return True
    return not re.search(r'白皮书|月刊|董事会|决议|报价|购置|关键业务进展|投后信息披露|运营数据|股权结构|cap.?table|specification|quotation|合同|营业执照|投资协议', name, re.I)


def usable(target, ext):
    """A cached prepared copy is only reused when it is actually readable."""
    if not target.exists():
        return False
    try:
        if ext in ('.xlsx', '.xlsm'):
            return zipfile.is_zipfile(target)
        if ext == '.pdf':
            from pypdf import PdfReader
            return not PdfReader(str(target)).is_encrypted
    except Exception:
        return False
    return True


def quarter_label(period):
    from .domain import Period
    p = Period.parse(period)
    return f"FY{str(p.year)[-2:]}Q{(p.month - 1) // 3 + 1}"


def passwords_for(file, rules):
    """按企业名或文件名匹配密码；支持按期填写，如 {"FY26.9": "202609"}。"""
    company = str(file.get('company') or '')
    name = file.get('name', '')
    period = str(file.get('period') or '')
    keys = []
    for owner, entry in rules.items():
        if owner.casefold() not in (company + ' ' + name).casefold():
            continue
        if isinstance(entry, dict):
            value = entry.get(period) or entry.get(quarter_label(period)) or entry.get('default')
        else:
            value = entry
        if value:
            keys.append(str(value))
    return keys


def prepare(file):
    path = Path(file['snapshot'])
    ext = file['ext']
    target = DATA / 'prepared' / (file['sha256'] + ext)
    if usable(target, ext):
        return target
    target.parent.mkdir(parents=True, exist_ok=True)
    passwords = DATA / 'passwords.json'
    rules = json.loads(passwords.read_text(encoding='utf8')) if passwords.exists() else {}
    company_name = next((c["name"] for c in all_records("company") if c["id"] == file.get("company")), "")
    keys = passwords_for(dict(file, company=company_name), rules)
    # 文件名不含企业名时，用全部已知密码兜底；密码错误只会失败，不会读出错误内容。
    extra = [str(v) for entry in rules.values() for v in ([entry] if not isinstance(entry, dict) else list(entry.values())) if v]
    keys = keys + [k for k in extra if k not in keys]
    data = path.read_bytes()
    if ext in ('.xlsx', '.xlsm') and not zipfile.is_zipfile(io.BytesIO(data)):
        import msoffcrypto
        errors = []
        for password in keys:
            try:
                office = msoffcrypto.OfficeFile(io.BytesIO(data))
                office.load_key(password=password)
                output = io.BytesIO()
                office.decrypt(output)
                data = output.getvalue()
                break
            except Exception as error:
                errors.append(type(error).__name__)
        if not zipfile.is_zipfile(io.BytesIO(data)):
            raise ValueError('请提供该Excel的打开密码')
    if ext in ('.xlsx', '.xlsm'):
        with zipfile.ZipFile(io.BytesIO(data)) as source, zipfile.ZipFile(target, 'w', zipfile.ZIP_DEFLATED) as dest:
            for item in source.infolist():
                body = source.read(item)
                if re.fullmatch(r'xl/(worksheets/sheet\d+|tables/table\d+)\.xml', item.filename):
                    xml = body.decode('utf8')
                    xml = re.sub(r'<(?:\w+:)?autoFilter\b[^>]*(?:/>|>.*?</(?:\w+:)?autoFilter>)', '', xml, flags=re.S)
                    xml = re.sub(r'<(?:\w+:)?pane\b[^>]*/>', '', xml)
                    xml = re.sub(r'\s(?:pane|outlineLevel|collapsed|hidden)="[^"]*"', '', xml)
                    body = xml.encode('utf8')
                dest.writestr(item, body)
    elif ext == '.pdf':
        from pypdf import PdfReader, PdfWriter
        reader = PdfReader(io.BytesIO(data))
        if reader.is_encrypted:
            for password in ['', *keys]:
                if reader.decrypt(password):
                    break
            else:
                raise ValueError('请提供该PDF的打开密码')
            writer = PdfWriter()
            writer.append_pages_from_reader(reader)
            with target.open('wb') as output:
                writer.write(output)
        else:
            target.write_bytes(data)
    else:
        target.write_bytes(data)
    return target
