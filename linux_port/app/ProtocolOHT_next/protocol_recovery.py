# -*- coding: utf-8 -*-
"""Выгрузка комплекта файлов для восстановления рабочей среды."""

from __future__ import annotations

import json
import shutil
from pathlib import Path

from app_paths import (
    application_bundle_dir,
    application_exe_dir,
    application_resource_data_subdir_name,
)
from employees_io import (
    EMPLOYEES_EXCEL_FILENAME,
    PROGRAMS_EXCEL_FILENAME,
    write_template_data_base_workbook,
    write_template_programs_workbook,
)
from protocol_db import init_protocols_db_file
from protocol_docx import PROTOCOL_TEMPLATE_FILENAME
from protocol_paths import DATABASE_FILENAME, LAST_PROTOCOL_NO_STATE_FILENAME

# Основной комплект (Linux/Qt): ODT + таблицы. Отсутствие Word-инструкций не ошибка.
RECOVERY_TEMPLATE_COPY_FILENAMES: tuple[str, ...] = (
    "default_protocol.odt",
    "default_protocol_tehnicheskiy.odt",
    PROTOCOL_TEMPLATE_FILENAME,
    "default_protocol_tehnicheskiy.docx",
    "FAQ.txt",
    "FAQ.md",
    "icon.ico",
    "Data_base.ods",
    "Programs_base.ods",
    "Шаблон_Минтруд_XSD_УМН.xlsx",
    "Шаблон_Минтруд_XSD_УМН.ods",
    "!! Шаблон_Минтруд_XSD_УМН _ общ+.xlsx",
    "Шаблон_Минтруд_XSD_УМН _ общ+.xlsx",
)

# Word-инструкции и прочие файлы Windows-комплекта — копируем при наличии, не ругаемся.
RECOVERY_OPTIONAL_WORD_FILENAMES: tuple[str, ...] = (
    "ПОДРОБНАЯ_ИНСТРУКЦИЯ_для_пользователя.docx",
    "ИНСТРУКЦИЯ_оформление_протоколов_Минтруд.docx",
    "icon.ico",
)

RECOVERY_README_FILENAME = "ВОССТАНОВЛЕНИЕ_ДАННЫХ.txt"

_OPTIONAL_SOFT_MISSING = frozenset(
    {
        *RECOVERY_OPTIONAL_WORD_FILENAMES,
        PROTOCOL_TEMPLATE_FILENAME,
        "default_protocol_tehnicheskiy.docx",
        "FAQ.md",
        "icon.ico",
        "Шаблон_Минтруд_XSD_УМН.ods",
        "!! Шаблон_Минтруд_XSD_УМН _ общ+.xlsx",
        "Шаблон_Минтруд_XSD_УМН _ общ+.xlsx",
    }
)


def _recovery_bundle_readme_text() -> str:
    data = application_resource_data_subdir_name()
    return f"""Шаблоны для восстановления работы программы
{'=' * 50}

Скопируйте нужные файлы, заменив утерянные или повреждённые. Перед заменой закройте программу.

При запуске из исходников — в каталог с main.py / ui_pyside6.
При запуске собранного приложения:
  • шаблоны протокола, XSD Минтруда, справка — в подпапку «{data}» рядом с программой
    (или в forms_qt / «Формы» для Qt);
  • рабочие файлы ({DATABASE_FILENAME}, {EMPLOYEES_EXCEL_FILENAME}, {PROGRAMS_EXCEL_FILENAME},
    {LAST_PROTOCOL_NO_STATE_FILENAME}) — в корень рядом с программой, не в «{data}».

Основной формат бланка на Linux / Qt — ODT (LibreOffice / AlterOffice), без установленного Word:
  • default_protocol.odt, default_protocol_tehnicheskiy.odt — рабочие шаблоны;
  • default_protocol.docx (при наличии) — запасной бланк: сохранение «как DOCX» заполняет его
    через python-docx, даже если Word не установлен; при наличии LibreOffice возможен
    экспорт ODT→DOCX.

Файлы в этой выгрузке:
  • {DATABASE_FILENAME} — пустая база: журнал, настройки приказа/комиссии, реквизиты Минтруда.
  • {EMPLOYEES_EXCEL_FILENAME} / {PROGRAMS_EXCEL_FILENAME} — шаблоны книг сотрудников и программ.
  • {LAST_PROTOCOL_NO_STATE_FILENAME} — сброшенный последний номер (можно не копировать).
  • default_protocol.odt (+ .docx при наличии) — бланки протокола.
  • FAQ.txt (или FAQ.md) — справка в меню «Справка».
  • Шаблон_Минтруд*.xlsx — при наличии; официальный шаблон — с портала Минтруда.

Инструкции .docx из Windows-комплекта необязательны на Linux.
"""


def _recovery_search_roots() -> list[Path]:
    """Каталоги, где ищем шаблоны: bundle, data, forms_qt, «Формы»."""
    root = application_exe_dir()
    bundle = application_bundle_dir()
    data_subdir = application_resource_data_subdir_name()
    roots: list[Path] = [
        bundle,
        root / data_subdir,
        root,
        root / "forms_qt",
        root / "Формы",
        root / "ui_pyside6" / "Формы",
        root / "ui_pyside6" / "import" / "data",
    ]
    # Версии forms_qt / Формы
    for base in (root / "forms_qt", root / "Формы", root / "ui_pyside6" / "Формы"):
        if not base.is_dir():
            continue
        try:
            children = sorted(
                (p for p in base.iterdir() if p.is_dir()),
                key=lambda p: p.stat().st_mtime,
                reverse=True,
            )
        except OSError:
            continue
        roots.extend(children)
    # Уникальные существующие
    seen: set[Path] = set()
    out: list[Path] = []
    for p in roots:
        try:
            key = p.resolve()
        except OSError:
            continue
        if key in seen or not p.is_dir():
            continue
        seen.add(key)
        out.append(p)
    return out


def _find_recovery_source(name: str) -> Path | None:
    """Найти файл комплекта по имени; для FAQ.txt допускается FAQ.md."""
    for folder in _recovery_search_roots():
        candidate = folder / name
        if candidate.is_file():
            return candidate
    if name == "FAQ.txt":
        for folder in _recovery_search_roots():
            faq_md = folder / "FAQ.md"
            if faq_md.is_file():
                return faq_md
    return None


def export_recovery_templates_to_folder(dest: Path) -> tuple[list[str], list[str]]:
    """
    Пишет в dest пустой protocols.db, шаблоны книг, last_protocol_no.json,
    копирует файлы комплекта (ODT/DOCX, FAQ, XSD) и текстовую инструкцию.

    Возвращает (созданные/скопированные, отсутствующие обязательные).
    Необязательные Word-файлы при отсутствии не попадают в «missing».
    """
    dest = Path(dest).resolve()
    dest.mkdir(parents=True, exist_ok=True)
    data_subdir = application_resource_data_subdir_name()
    kit_dir = dest / data_subdir
    kit_dir.mkdir(parents=True, exist_ok=True)
    done: list[str] = []
    missing: list[str] = []

    init_protocols_db_file(dest / DATABASE_FILENAME)
    done.append(DATABASE_FILENAME)

    write_template_data_base_workbook(dest / EMPLOYEES_EXCEL_FILENAME)
    done.append(EMPLOYEES_EXCEL_FILENAME)

    write_template_programs_workbook(dest / PROGRAMS_EXCEL_FILENAME)
    done.append(PROGRAMS_EXCEL_FILENAME)

    lp = dest / LAST_PROTOCOL_NO_STATE_FILENAME
    lp.write_text(
        json.dumps({"last_protocol_no": ""}, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
    done.append(LAST_PROTOCOL_NO_STATE_FILENAME)

    names = list(
        dict.fromkeys(
            (
                *RECOVERY_TEMPLATE_COPY_FILENAMES,
                *RECOVERY_OPTIONAL_WORD_FILENAMES,
            )
        )
    )
    for name in names:
        src = _find_recovery_source(name)
        if src is None:
            if name not in _OPTIONAL_SOFT_MISSING:
                missing.append(name)
            continue
        out_name = "FAQ.txt" if src.name == "FAQ.md" and name == "FAQ.txt" else name
        target = kit_dir / out_name
        if target.is_file() and name != out_name:
            # уже скопировали под каноническим именем
            continue
        shutil.copy2(src, target)
        rel = f"{data_subdir}/{out_name}"
        if rel not in done:
            done.append(rel)

    (dest / RECOVERY_README_FILENAME).write_text(
        _recovery_bundle_readme_text(),
        encoding="utf-8",
    )
    done.append(RECOVERY_README_FILENAME)
    return done, missing
