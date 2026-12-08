"""Local folder / ZIP adapter; exact registered folder identity, never depth heuristics."""

from pathlib import Path, PurePosixPath
import zipfile, io, stat, hashlib
from .domain import assign_company
from .store import save_blob, put

MAX_FILE = 64 * 1024**2
MAX_TOTAL = 2 * 1024**3
MAX_FILES = 5000
SUPPORTED = {".xlsx", ".xlsm", ".xls", ".pdf", ".png", ".jpg", ".jpeg", ".docx", ".zip"}


def safe_member(name):
    name = name.replace("\\", "/")
    p = PurePosixPath(name)
    if p.is_absolute() or ".." in p.parts or any(":" in x for x in p.parts):
        raise ValueError("压缩包包含不安全路径")
    return list(p.parts)


def decode_name(info):
    name = info.filename
    if not info.flag_bits & 0x800:
        for encoding in ["utf8", "gb18030"]:
            try:
                name = name.encode("cp437").decode(encoding)
                break
            except UnicodeError:
                pass
    return name


def ingest(source, registry, job_id, default_period=None):
    budget = {"count": 0, "bytes": 0}
    files = []
    errors = []

    def visit(name, data, parts, depth=0):
        budget["count"] += 1
        budget["bytes"] += data.stat().st_size if isinstance(data, Path) else len(data)
        if budget["count"] > MAX_FILES or budget["bytes"] > MAX_TOTAL:
            raise ValueError("文件数量或解压总量达到上限")
        ext = Path(name).suffix.lower()
        company, period, error = assign_company(parts, registry)
        if ext == ".zip":
            if depth >= 4:
                raise ValueError("压缩包嵌套超过4层")
            with zipfile.ZipFile(
                data if isinstance(data, Path) else io.BytesIO(data)
            ) as z:
                infos = z.infolist()
                if (
                    len(infos) > MAX_FILES
                    or sum(i.file_size for i in infos) + budget["bytes"] > MAX_TOTAL
                ):
                    raise ValueError("压缩包解压体积超过上限")
                for info in infos:
                    if info.is_dir():
                        continue
                    if stat.S_ISLNK(info.external_attr >> 16):
                        raise ValueError("压缩包符号链接不支持")
                    member = decode_name(info)
                    child = safe_member(member)
                    if "__MACOSX" in child or child[-1].startswith(("._", ".~", "~$")):
                        continue
                    if info.file_size > MAX_FILE:
                        errors.append(name + "!/" + member + "：单文件超过64MB")
                        continue
                    if (
                        info.compress_size
                        and info.file_size / info.compress_size > 1000
                    ):
                        raise ValueError("压缩比异常")
                    visit(
                        name + "!/" + member,
                        z.read(info),
                        parts + child[:-1],
                        depth + 1,
                    )
            return
        digest, path = save_blob(data, ext)
        # 同一企业同一期间同一内容的文件只保留一条记录，重复导入与压缩包内重复副本自然合并。
        identity = hashlib.sha256(
            f"{company}|{period or default_period}|{digest}".encode()
        ).hexdigest()[:24]
        record = put(
            "file",
            {
                "id": identity,
                "job_id": job_id,
                "name": name,
                "sha256": digest,
                "snapshot": path,
                "company": company,
                "period": period or default_period,
                "folder_period": period,
                "assignment_issue": error,
                "ext": ext,
                "size": len(data),
                "status": "pending" if ext in SUPPORTED else "unsupported",
            },
        )
        files.append(record)

    root = Path(source).resolve()
    if not root.exists():
        raise ValueError("资料路径不存在")
    if root.is_file():
        if root.stat().st_size > MAX_TOTAL:
            raise ValueError("上传文件超过2GB")
        if root.suffix.lower() != ".zip" and root.stat().st_size > MAX_FILE:
            raise ValueError("单文件超过64MB")
        visit(
            root.name,
            root if root.suffix.lower() == ".zip" else root.read_bytes(),
            list(root.parent.parts),
        )
    else:
        for p in sorted(root.rglob("*")):
            if p.is_symlink():
                continue
            if (
                p.is_file()
                and not p.name.startswith(("~$", "._", ".~"))
                and "__MACOSX" not in p.parts
            ):
                if p.stat().st_size > MAX_FILE:
                    errors.append(str(p) + "：单文件超过64MB")
                    continue
                visit(str(p.relative_to(root)), p.read_bytes(), list(p.parent.parts))
    return files, errors
