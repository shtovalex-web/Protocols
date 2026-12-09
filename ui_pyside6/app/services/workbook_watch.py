# -*- coding: utf-8 -*-
"""Метки mtime/size для Data_base и Programs_base — опрос при обновлении файла."""

from __future__ import annotations

from pathlib import Path


def workbook_stamp(path: Path | str | None) -> str:
    """Строка-метка файла: resolve|mtime_ns|size. Пусто, если файла нет."""
    if path is None:
        return ""
    p = Path(path)
    try:
        if not p.is_file():
            return ""
        st = p.stat()
        return f"{p.resolve()}|{st.st_mtime_ns}|{st.st_size}"
    except OSError:
        return ""


def workbook_needs_update_prompt(path: Path | str | None, saved_stamp: str) -> bool:
    """
    Нужен ли опрос при старте: файл изменился с прошлой сессии.

    Без сохранённой метки (первый запуск) — False: просто загрузить и запомнить.
    Файл пропал при непустой метке — True.
    """
    saved = (saved_stamp or "").strip()
    if not saved:
        return False
    current = workbook_stamp(path)
    if not current:
        return True
    return current != saved
