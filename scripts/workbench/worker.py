"""One-file parsing subprocess. No model is loaded in the web process."""

import sys, json, hashlib, os
from pathlib import Path
from .readers import read


def main():
    from .limits import memory_limit

    if not memory_limit(1536):
        raise RuntimeError("无法设置读取进程的内存上限，已停止；请人工查看此文件")
    path, ext, out = sys.argv[1:4]
    p = Path(path)
    payload = read(
        {
            "snapshot": str(p),
            "ext": ext,
            "sha256": hashlib.sha256(p.read_bytes()).hexdigest(),
            "id": "cache",
            "name": sys.argv[4] if len(sys.argv) > 4 else p.name,
        }
    )
    target = Path(out)
    tmp = target.with_suffix(".tmp")
    tmp.write_text(
        json.dumps(payload, ensure_ascii=False, default=str), encoding="utf8"
    )
    os.replace(tmp, target)


if __name__ == "__main__":
    main()
