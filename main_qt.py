# -*- coding: utf-8 -*-
"""Точка входа Qt MVP (параллельно main.py на tkinter).

Запуск:
  py -3 main_qt.py
  запуск_qt.bat
"""

from __future__ import annotations

import sys
from pathlib import Path

_ROOT = Path(__file__).resolve().parent
_NEXT = _ROOT / "ProtocolOHT_next"
for _p in (str(_ROOT), str(_NEXT)):
    while _p in sys.path:
        sys.path.remove(_p)
sys.path.insert(0, str(_NEXT))
sys.path.insert(1, str(_ROOT))

from ui_pyside6.app.__main__ import main

if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except SystemExit:
        raise
    except Exception:
        import traceback

        traceback.print_exc()
        try:
            input("\nPress Enter to close...")
        except EOFError:
            pass
        raise SystemExit(1)
