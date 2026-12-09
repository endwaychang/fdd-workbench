"""技能入口：设定数据目录后调用同一套命令行。"""

import os
import sys
from pathlib import Path

for stream in (sys.stdout, sys.stderr):
    try:
        stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
os.environ.setdefault("FDD_HOME", str(Path.home() / "FDD工作台"))

# 打包成 exe 后，读取子进程用 "__parse__" 回到自己，参数与 -m workbench.worker 一致。
if len(sys.argv) > 1 and sys.argv[1] == "__parse__":
    from workbench.worker import main as parse_main

    sys.argv = [sys.argv[0], *sys.argv[2:]]
    parse_main()
    raise SystemExit(0)

from workbench.cli import main

if __name__ == "__main__":
    main()
