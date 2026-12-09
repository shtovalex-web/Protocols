# -*- coding: utf-8 -*-
"""Раскладка готового комплекта Windows/Linux: понятные папки, меньше соблазна лезть внутрь.

Вызывать после копирования файлов в ``data/`` и рядом с бинарником.
"""

from __future__ import annotations

import shutil
from pathlib import Path

# Справка и инструкции — в data/docs/
DOC_FILENAMES: tuple[str, ...] = (
    "FAQ.md",
    "FAQ.txt",
    "ЖУРНАЛ_ДОРАБОТОК.md",
    "ИНСТРУКЦИЯ_для_пользователя.md",
    "ПОДРОБНАЯ_ИНСТРУКЦИЯ_для_пользователя.md",
    "ПОДРОБНАЯ_ИНСТРУКЦИЯ_для_пользователя.docx",
    "ИНСТРУКЦИЯ_оформление_протоколов_Минтруд.md",
    "ИНСТРУКЦИЯ_оформление_протоколов_Минтруд.docx",
)

# Шаблоны Минтруда / иконка — в data/templates/ (формы Qt остаются в forms_qt/)
TEMPLATE_FILENAMES: tuple[str, ...] = (
    "icon.ico",
    "icon.png",
    "protocoloot.png",
    "Шаблон_Минтруд_XSD_УМН.xlsx",
    "Шаблон_Минтруд_XSD_УМН.ods",
    "!! Шаблон_Минтруд_XSD_УМН _ общ+.xlsx",
    "Шаблон_Минтруд_XSD_УМН _ общ+.xlsx",
    "default_protocol.docx",
    "default_protocol.odt",
    "default_protocol_tehnicheskiy.docx",
    "default_protocol_tehnicheskiy.odt",
    "Data_base.xlsx",
    "Data_base.ods",
    "Programs_base.xlsx",
    "Programs_base.ods",
)

_INTERNAL_README = """Не изменяйте и не удаляйте содержимое этой папки.

Здесь библиотеки Python и Qt, без которых программа не запустится.
Переносите комплект целиком: программа + _internal + data.
"""

_DATA_README = """Каталог комплекта (не рабочие данные пользователя)

  docs/       — FAQ, инструкции, журнал доработок (меню «Справка»)
  forms_qt/   — шаблоны ODS/ODT (сотрудники, программы, бланк протокола)
  templates/  — шаблон Минтруда, иконка, запасные бланки

Правьте базы сотрудников и программы через интерфейс программы
или выгрузку в корень рядом с исполняемым файлом — не копируйте вручную
из forms_qt без необходимости.
"""

_DOCS_README = """Справка для пользователя. Открывается также из меню «Справка» в программе."""

_FORMS_README = """Шаблоны форм текущей версии Qt.

Не удаляйте папку. Рабочую копию программа держит в forms_qt рядом с данными
пользователя; при старте недостающее копируется отсюда.
"""

_TEMPLATES_README = """Служебные шаблоны (Минтруд, иконка, запасные бланки). Обычно не требуют правок."""

_PROTOKOL_README = """Сюда сохраняются готовые протоколы (ODT/DOCX/PDF)."""

_MINTRUD_README = """Сюда сохраняются выгрузки для портала Минтруда и файлы реестра (по желанию)."""


def _move_into(src: Path, dest_dir: Path) -> bool:
    if not src.is_file():
        return False
    dest_dir.mkdir(parents=True, exist_ok=True)
    target = dest_dir / src.name
    if target.resolve() == src.resolve():
        return False
    if target.exists():
        target.unlink()
    shutil.move(str(src), str(target))
    return True


def organize_data_dir(data_dir: Path | str) -> dict[str, int]:
    """Разложить файлы ``data/`` по docs/ / templates/; формы Qt не трогать."""
    root = Path(data_dir)
    root.mkdir(parents=True, exist_ok=True)
    docs = root / "docs"
    templates = root / "templates"
    moved_docs = 0
    moved_tpl = 0
    for name in DOC_FILENAMES:
        if _move_into(root / name, docs):
            moved_docs += 1
    for name in TEMPLATE_FILENAMES:
        if _move_into(root / name, templates):
            moved_tpl += 1
    (root / "README.txt").write_text(_DATA_README, encoding="utf-8", newline="\n")
    docs.mkdir(parents=True, exist_ok=True)
    (docs / "README.txt").write_text(_DOCS_README, encoding="utf-8", newline="\n")
    templates.mkdir(parents=True, exist_ok=True)
    (templates / "README.txt").write_text(
        _TEMPLATES_README, encoding="utf-8", newline="\n"
    )
    forms = root / "forms_qt"
    if forms.is_dir():
        (forms / "README.txt").write_text(_FORMS_README, encoding="utf-8", newline="\n")
    return {"docs": moved_docs, "templates": moved_tpl}


def finalize_release_root(out_dir: Path | str) -> None:
    """Папки пользователя + предупреждение в ``_internal``; упорядочить ``data/``."""
    root = Path(out_dir)
    root.mkdir(parents=True, exist_ok=True)
    organize_data_dir(root / "data")
    internal = root / "_internal"
    if internal.is_dir():
        (internal / "README.txt").write_text(
            _INTERNAL_README, encoding="utf-8", newline="\n"
        )
    protokol = root / "Protokol"
    protokol.mkdir(parents=True, exist_ok=True)
    (protokol / "README.txt").write_text(
        _PROTOKOL_README, encoding="utf-8", newline="\n"
    )
    mintrud = root / "Mintrud"
    mintrud.mkdir(parents=True, exist_ok=True)
    (mintrud / "README.txt").write_text(_MINTRUD_README, encoding="utf-8", newline="\n")


def resource_search_subdirs() -> tuple[str, ...]:
    """Подпапки data/ для поиска FAQ, журнала, шаблонов."""
    return ("docs", "templates", "forms_qt")
