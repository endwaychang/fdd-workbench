"""技能入口：设定数据目录后调用同一套命令行。"""

import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
os.environ.setdefault("FDD_HOME", str(Path.home() / "FDD工作台"))

from workbench.cli import main

if __name__ == "__main__":
    main()
