# -*- coding: utf-8 -*-
"""Загрузка реализации модуля из ``archive/tk_ui/modules/``."""

from __future__ import annotations

import importlib.util
import sys
from pathlib import Path
from types import ModuleType

MODULES_DIR = Path(__file__).resolve().parent / "modules"
_ROOT = Path(__file__).resolve().parents[2]
_NEXT = _ROOT / "ProtocolOHT_next"


def _ensure_import_paths() -> None:
    """Как main.py: ProtocolOHT_next, затем корень (шимы + домен)."""
    for path in (str(_NEXT), str(_ROOT)):
        if path in sys.path:
            sys.path.remove(path)
    sys.path.insert(0, str(_NEXT))
    sys.path.insert(1, str(_ROOT))


def impl_path(module_basename: str) -> Path:
    """Путь к файлу реализации (без пакета)."""
    name = module_basename.rsplit(".", 1)[-1]
    return MODULES_DIR / f"{name}.py"


def load_impl(module_basename: str) -> ModuleType:
    """Загрузить модуль из archive/tk_ui/modules/<name>.py."""
    _ensure_import_paths()
    path = impl_path(module_basename)
    if not path.is_file():
        raise ImportError(
            f"Архивная реализация не найдена: {path}\n"
            "Восстановление: py -3 tools/tk_ui_archive.py restore"
        )
    # Регистрируем под «живым» именем, чтобы import ui_theme / protocol_ui
    # из архивных модулей попадал в уже загруженный шим/реализацию.
    live_name = path.stem
    key = f"_archive_tk_ui_{live_name}"
    if key in sys.modules:
        return sys.modules[key]
    if live_name in sys.modules and getattr(
        sys.modules[live_name], "__archived_impl__", None
    ):
        # уже подтянут через шим — вернём архивную копию из key при наличии
        pass
    spec = importlib.util.spec_from_file_location(key, path)
    if spec is None or spec.loader is None:
        raise ImportError(f"Не удалось загрузить: {path}")
    mod = importlib.util.module_from_spec(spec)
    sys.modules[key] = mod
    spec.loader.exec_module(mod)
    return mod


def reexport(module_basename: str, target_globals: dict) -> ModuleType:
    """Прокинуть публичные имена архивного модуля в globals шима."""
    mod = load_impl(module_basename)
    for key, value in vars(mod).items():
        if key.startswith("_") and key not in ("__all__",):
            continue
        target_globals[key] = value
    if hasattr(mod, "__all__"):
        target_globals["__all__"] = list(mod.__all__)  # type: ignore[attr-defined]
    target_globals["__archived_impl__"] = str(impl_path(module_basename))
    return mod
