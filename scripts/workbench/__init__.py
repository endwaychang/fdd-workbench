"""Local financial workbench: reviewed extraction, traceable formulas, Excel export."""

import sys
from pathlib import Path

# Pure-python fallbacks (xlrd, msoffcrypto) live beside the package in the
# delivery folder; installed packages take precedence when they exist.
for _candidate in [
    Path(__file__).resolve().parents[1] / "vendor",
    Path(__file__).resolve().parents[2] / "vendor",
]:
    if _candidate.is_dir() and str(_candidate) not in sys.path:
        sys.path.append(str(_candidate))

__version__ = "0.2.0"
