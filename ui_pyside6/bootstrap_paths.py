# -*- coding: utf-8 -*-
"""Подключение корня репозитория и ProtocolOHT_next (как main.py)."""

from __future__ import annotations

import sys
from pathlib import Path

_UI_ROOT = Path(__file__).resolve().parent
_ROOT = _UI_ROOT.parent
_NEXT = _ROOT / "ProtocolOHT_next"


def setup_project_paths() -> Path:
    """Вставить ProtocolOHT_next и корень в ``sys.path``. Возвращает корень проекта."""
    for path in (str(_ROOT), str(_NEXT)):
        while path in sys.path:
            sys.path.remove(path)
    sys.path.insert(0, str(_NEXT))
    sys.path.insert(1, str(_ROOT))
    return _ROOT
