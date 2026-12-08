"""Optional, explicit page OCR. No model imports in the app; original PDFs remain read-only."""

import json, hashlib, subprocess, os, shutil, tempfile, math
from pathlib import Path
from .store import DATA, ROOT, source_path


def render_page(file, page, image):
    """Render one page at a readable size; used by OCR and by manual/AI review."""
    import pypdfium2 as pdfium

    image = Path(image)
    image.parent.mkdir(parents=True, exist_ok=True)
    doc = pdfium.PdfDocument(str(source_path(file)))
    try:
        if page < 1 or page > len(doc):
            raise ValueError("页码超出范围")
        pdfpage = doc[page - 1]
        width, height = pdfpage.get_size()
        scale = min(150 / 72, 1600 / max(width, height))
        bitmap = pdfpage.render(scale=scale)
        pil = bitmap.to_pil()
        pil.save(image)
        pil.close()
        bitmap.close()
        pdfpage.close()
    finally:
        doc.close()
    return image


def run_page(file, page, python_path, model_root):
    from .limits import available_memory_mb

    available = available_memory_mb()
    if available is not None and available < 6144:
        raise ValueError("可用内存不足6GB，OCR暂不启动，请关闭其他大型任务后重试")
    if not Path(python_path).is_file():
        raise ValueError("请在设置中填写已安装PaddleOCR的Python路径")
    root = Path(model_root).resolve()
    manifest = root / "model-bundle.json"
    if not manifest.is_file():
        raise ValueError("缺少已校验的本地模型清单")
    digest = hashlib.sha256(manifest.read_bytes()).hexdigest()
    cache = DATA / "ocr"
    cache.mkdir(exist_ok=True)
    key = hashlib.sha256(
        f'{file["sha256"]}|{page}|{digest}|1600px|v2'.encode()
    ).hexdigest()
    output = cache / (key + ".json")
    if output.exists():
        return json.loads(output.read_text(encoding="utf8"))
    # Paddle Windows model paths must be ASCII. Copy only declared verified model files.
    ascii_root = Path(tempfile.gettempdir()) / "FDDOCR" / digest[:16]
    if not str(ascii_root).isascii():
        raise ValueError("系统临时目录含非ASCII字符，请配置ASCII模型目录")
    for entry in json.loads(manifest.read_text(encoding="utf8"))["files"]:
        rel = Path(entry["path"])
        source = (root / rel).resolve()
        if not source.is_relative_to(root):
            raise ValueError("模型清单路径无效")
        if hashlib.sha256(source.read_bytes()).hexdigest() != entry["sha256"]:
            raise ValueError("模型文件校验失败")
        target = ascii_root / rel
        target.parent.mkdir(parents=True, exist_ok=True)
        if (
            not target.exists()
            or hashlib.sha256(target.read_bytes()).hexdigest() != entry["sha256"]
        ):
            shutil.copyfile(source, target)
    image = cache / (key + ".png")
    render_page(file, page, image)
    proc = subprocess.run(
        [
            python_path,
            "-B",
            "-X",
            "utf8",
            str(ROOT / "workbench" / "ocr_page_worker.py"),
            str(image),
            str(ascii_root),
            str(output),
        ],
        capture_output=True,
        text=True,
        encoding="utf8",
        errors="replace",
        timeout=180,
        creationflags=0x08000000 if os.name == "nt" else 0,
    )
    if proc.returncode or not output.exists():
        raise ValueError(
            f"单页OCR失败（退出码{proc.returncode}，可能达到内存限制）："
            + (proc.stderr or proc.stdout)[-800:]
        )
    return json.loads(output.read_text(encoding="utf8"))
