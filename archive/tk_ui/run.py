# -*- coding: utf-8 -*-
"""Явный запуск tk UI из архива: py -3 -m archive.tk_ui.run"""

from __future__ import annotations

import os
import sys
from pathlib import Path

_ROOT = Path(__file__).resolve().parents[2]
if str(_ROOT) not in sys.path:
    sys.path.insert(0, str(_ROOT))

os.environ["PROTOCOL_UI"] = "tk"

# main.py сам выставит path и запустит ProtocolApp
def main() -> int:
    from main import main as app_main

    return int(app_main() or 0)


if __name__ == "__main__":
    raise SystemExit(main())
