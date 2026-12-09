# -*- coding: utf-8 -*-
"""Рабочие книги рядом с exe и копия в forms_qt/."""

from __future__ import annotations

import shutil
from dataclasses import dataclass
from pathlib import Path

from app_paths import application_user_dir
from employees_io import (
    EMPLOYEES_EXCEL_FILENAME,
    PROGRAMS_EXCEL_FILENAME,
    ensure_employees_workbook_for_edit,
)

_PROGRAMS_STEM = "Programs_base"
_EMPLOYEES_STEM = "Data_base"


@dataclass(frozen=True)
class WorkbookExportResult:
    """Итог выгрузки книги в каталог программы и forms_qt."""

    source: Path
    beside_exe: Path
    forms_qt_copy: Path | None


def default_employees_path_beside_exe() -> Path:
    """Канонический путь сотрудников рядом с .exe / корнем проекта."""
    return application_user_dir() / EMPLOYEES_EXCEL_FILENAME


def default_programs_path_beside_exe() -> Path:
    """Канонический путь программ рядом с .exe / корнем проекта."""
    return application_user_dir() / PROGRAMS_EXCEL_FILENAME


def _forms_qt_dir() -> Path:
    from ui_pyside6.app.services.forms_catalog import ensure_qt_forms_workdir

    return ensure_qt_forms_workdir()


def _copy_file(src: Path, dest: Path) -> Path:
    dest.parent.mkdir(parents=True, exist_ok=True)
    if dest.exists() and dest.resolve() == src.resolve():
        return dest
    shutil.copy2(src, dest)
    return dest


def export_employees_workbook(source: Path | str) -> WorkbookExportResult:
    """
    Выгрузить текущую базу сотрудников:
    1) рядом с исполняемым файлом как Data_base.xlsx (правки удобны в Excel);
    2) копия в forms_qt/<версия>/.
    """
    src = Path(source)
    if not src.is_file():
        raise FileNotFoundError(f"Нет файла сотрудников:\n{src}")
    # Для ODS/XLS — рабочий xlsx; для xlsx — он же (или копия содержимого)
    editable = ensure_employees_workbook_for_edit(src)
    if not editable.is_file():
        raise FileNotFoundError(f"Не удалось подготовить книгу для выгрузки:\n{src}")
    beside = default_employees_path_beside_exe()
    _copy_file(editable, beside)
    forms_copy: Path | None = None
    try:
        forms_copy = _copy_file(beside, _forms_qt_dir() / beside.name)
        # если исходник ODS — положить и его рядом в forms_qt
        if src.suffix.lower() == ".ods" and src.is_file():
            _copy_file(src, _forms_qt_dir() / f"{_EMPLOYEES_STEM}.ods")
    except OSError:
        forms_copy = None
    return WorkbookExportResult(source=src, beside_exe=beside, forms_qt_copy=forms_copy)


def export_programs_workbook(source: Path | str) -> WorkbookExportResult:
    """Выгрузить справочник программ рядом с exe и в forms_qt/."""
    src = Path(source)
    if not src.is_file():
        raise FileNotFoundError(f"Нет файла программ:\n{src}")
    suf = src.suffix.lower()
    if suf in {".xlsx", ".xlsm", ".ods"}:
        dest_name = f"{_PROGRAMS_STEM}{suf if suf == '.ods' else '.xlsx'}"
    else:
        dest_name = PROGRAMS_EXCEL_FILENAME
    if suf == ".ods":
        beside = application_user_dir() / dest_name
        _copy_file(src, beside)
        # xlsx-зеркало не обязательно; копия ODS достаточна
    else:
        beside = default_programs_path_beside_exe()
        _copy_file(src, beside)
    forms_copy: Path | None = None
    try:
        forms_copy = _copy_file(beside, _forms_qt_dir() / beside.name)
    except OSError:
        forms_copy = None
    return WorkbookExportResult(source=src, beside_exe=beside, forms_qt_copy=forms_copy)


def bind_settings_to_beside_exe(settings: object) -> tuple[Path | None, Path | None]:
    """
    Если рядом с exe есть Data_base / Programs_base — прописать эти пути в настройках
    (рабочая ссылка у исполняемого файла, без поиска по другим папкам).
    """
    emp_dest = default_employees_path_beside_exe()
    prog_dest = default_programs_path_beside_exe()
    emp_out: Path | None = None
    prog_out: Path | None = None
    set_emp = getattr(settings, "set_employees_workbook_override", None)
    set_prog = getattr(settings, "set_programs_workbook_override", None)
    if callable(set_emp) and emp_dest.is_file():
        set_emp(str(emp_dest))
        emp_out = emp_dest
    if callable(set_prog) and prog_dest.is_file():
        set_prog(str(prog_dest))
        prog_out = prog_dest
    return emp_out, prog_out
