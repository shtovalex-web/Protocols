# -*- coding: utf-8 -*-
"""Значок приложения Qt: icon.ico / icon.png / protocoloot.png."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtGui import QIcon
from PySide6.QtWidgets import QApplication, QWidget

from app_paths import application_exe_dir, find_bundle_file


def resolve_app_icon_path() -> Path | None:
    """Путь к значку из комплекта (ICO/PNG), иначе None."""
    names = (
        "protocoloot.png",
        "icon.png",
        "icon.ico",
    )
    for name in names:
        found = find_bundle_file(name)
        if found is not None:
            return found
    exe = application_exe_dir()
    candidates: list[Path] = []
    for name in names:
        candidates.extend(
            [
                exe / name,
                exe / "data" / name,
                exe / "data" / "templates" / name,
            ]
        )
    root = Path(__file__).resolve().parents[2]
    for name in names:
        candidates.extend(
            [
                root / "bundle" / name,
                root / "data" / name,
                root / name,
            ]
        )
    seen: set[str] = set()
    for path in candidates:
        try:
            key = str(path.resolve())
        except OSError:
            key = str(path)
        if key in seen:
            continue
        seen.add(key)
        if path.is_file():
            return path
    return None


def load_app_icon() -> QIcon:
    """QIcon из ICO/PNG; пустой, если файла нет."""
    path = resolve_app_icon_path()
    if path is None:
        return QIcon()
    return QIcon(str(path))


def apply_app_icon(
    app: QApplication | None = None,
    window: QWidget | None = None,
) -> bool:
    """
    Выставить значок приложения и окна (заголовок + панель задач).

    На Linux в меню приложений нужен ещё ProtocolOOT.desktop + protocoloot.png.
    """
    icon = load_app_icon()
    if icon.isNull():
        return False
    target_app = app if app is not None else QApplication.instance()
    if isinstance(target_app, QApplication):
        target_app.setWindowIcon(icon)
    if window is not None:
        window.setWindowIcon(icon)
    return True
