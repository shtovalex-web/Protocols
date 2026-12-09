# -*- coding: utf-8 -*-
"""Каталог шаблонов Qt: ``ui_pyside6/Формы/<версия>/``.

Каждая версия каркаса (`APP_PACKAGE_VERSION`) имеет свой комплект файлов.
Рабочая копия — ``forms_qt/<версия>/`` рядом с данными пользователя
(не пересекается с tk ``Data_base.xlsx``).

Протоколы — ``.odt`` / ``.docx`` (сборка ODT, Word — конвертация).
Сотрудники/программы — ``.ods`` или ``.xlsx`` (при нескольких — более новый по mtime).
Шаблон Минтруда — ``.xlsx``; выгрузка на портал — ``.xlsx``+``.xml``.
"""

from __future__ import annotations

import shutil
from pathlib import Path

from app_paths import application_user_dir
from bundle_integration import resolve_openpyxl_workbook_path

from ui_pyside6.app import APP_PACKAGE_VERSION

# Имя каталога с кириллицей — каноническое для репозитория.
FORMS_DIRNAME = "Формы"
USER_FORMS_DIRNAME = "forms_qt"

_EMPLOYEES_STEM = "Data_base"
_PROGRAMS_STEM = "Programs_base"
# Новая OT-матрица (с «программой А»); при наличии предпочитаем её.
_PROGRAMS_OT_STEM = "Programs_base_OT"
_MINTRUD_STEM = "Шаблон_Минтруд_XSD_УМН"
_PROTOCOL_OT_STEM = "default_protocol"
_PROTOCOL_TECH_STEM = "default_protocol_tehnicheskiy"

# Двойной формат: AlterOffice (.ods) и Excel (.xlsx); при наличии обоих — ODS.
_SPREADSHEET_EXTS = (".ods", ".xlsx", ".xlsm")
# Шаблон Минтруда — Excel (maps/XSD портала).
_MINTRUD_EXTS = (".xlsx", ".xlsm")
# Двойной формат шаблона протокола: AlterOffice (.odt) и Word (.docx).
_PROTOCOL_EXTS = (".odt", ".docx")


class FormsCatalogError(FileNotFoundError):
    """В каталоге Формы нет нужного шаблона."""


def forms_root() -> Path:
    """Корень ``ui_pyside6/Формы`` (рядом с пакетом)."""
    return Path(__file__).resolve().parents[2] / FORMS_DIRNAME


def _list_version_dirs(root: Path) -> list[Path]:
    """Подкаталоги версий (не README и не скрытые)."""
    if not root.is_dir():
        return []
    out: list[Path] = []
    for child in root.iterdir():
        if not child.is_dir():
            continue
        name = child.name
        if name.startswith(".") or name.lower() == "__pycache__":
            continue
        out.append(child)
    # новее по mtime первыми — удобно брать «предыдущий» комплект
    out.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return out


def _dir_has_forms_assets(folder: Path) -> bool:
    """Есть ли в каталоге комплект (ODF и/или Word/Excel)."""
    return (
        (folder / f"{_EMPLOYEES_STEM}.ods").is_file()
        or (folder / f"{_EMPLOYEES_STEM}.xlsx").is_file()
        or any(folder.glob("*.odt"))
        or any(folder.glob("*.ods"))
        or any(folder.glob("*.docx"))
        or any(folder.glob("*.xlsx"))
    )


def ensure_bundled_forms_version(
    version: str | None = None,
    *,
    forms_root_path: Path | str | None = None,
    source_version: str | None = None,
) -> Path:
    """Создать ``Формы/<версия>/``, скопировав из предыдущего комплекта.

    Если каталог уже есть и не пуст — вернуть его.
    Источник: ``source_version`` или самый свежий соседний подкаталог /
    плоские файлы в корне ``Формы/``.
    """
    ver = (version or APP_PACKAGE_VERSION).strip() or APP_PACKAGE_VERSION
    root = Path(forms_root_path) if forms_root_path is not None else forms_root()
    root.mkdir(parents=True, exist_ok=True)
    dest = root / ver
    if dest.is_dir() and _dir_has_forms_assets(dest):
        return dest.resolve()

    src: Path | None = None
    if source_version:
        candidate = root / source_version.strip()
        if candidate.is_dir() and _dir_has_forms_assets(candidate):
            src = candidate
    if src is None:
        for sibling in _list_version_dirs(root):
            if sibling.name == ver:
                continue
            if _dir_has_forms_assets(sibling):
                src = sibling
                break
    if src is None and _dir_has_forms_assets(root):
        # старый плоский каталог — копируем только файлы комплекта
        dest.mkdir(parents=True, exist_ok=True)
        for pattern in ("*.ods", "*.odt", "*.xlsx", "*.xlsm"):
            for file in root.glob(pattern):
                if file.is_file():
                    shutil.copy2(file, dest / file.name)
        if _dir_has_forms_assets(dest):
            return dest.resolve()
        raise FormsCatalogError(
            f"Не удалось собрать комплект Формы/{ver} из плоского каталога:\n{root}"
        )
    if src is None:
        raise FormsCatalogError(
            f"Нет исходного комплекта для Формы/{ver}.\n"
            f"Положите ODS/ODT/XLSX в {root} или укажите source_version."
        )
    if dest.exists():
        shutil.rmtree(dest)
    shutil.copytree(src, dest)
    return dest.resolve()


def bundled_forms_dir(
    version: str | None = None,
    *,
    auto_create: bool = True,
) -> Path:
    """Комплект файлов для версии Qt: ``Формы/<APP_PACKAGE_VERSION>/``.

    При ``auto_create=True`` отсутствующий каталог версии создаётся копированием
    предыдущего комплекта (см. ``ensure_bundled_forms_version``).
    """
    ver = (version or APP_PACKAGE_VERSION).strip() or APP_PACKAGE_VERSION
    root = forms_root()
    versioned = root / ver
    if versioned.is_dir() and _dir_has_forms_assets(versioned):
        return versioned.resolve()
    if auto_create:
        try:
            return ensure_bundled_forms_version(ver, forms_root_path=root)
        except FormsCatalogError:
            pass
    if root.is_dir() and _dir_has_forms_assets(root):
        return root.resolve()
    raise FormsCatalogError(
        f"Нет комплекта Формы для версии «{ver}»:\n{versioned}"
    )


def qt_forms_user_dir(
    *,
    user_root: Path | str | None = None,
    version: str | None = None,
) -> Path:
    """Рабочий каталог пользователя: ``<user>/forms_qt/<версия>/``."""
    ver = (version or APP_PACKAGE_VERSION).strip() or APP_PACKAGE_VERSION
    base = Path(user_root) if user_root is not None else application_user_dir()
    return (base / USER_FORMS_DIRNAME / ver).resolve()


def ensure_qt_forms_workdir(
    *,
    user_root: Path | str | None = None,
    version: str | None = None,
    source: Path | str | None = None,
) -> Path:
    """Создать рабочую копию комплекта версии (без Excel tk).

    При первом запуске копирует из bundled ``Формы/<версия>/``.
    Повторный вызов возвращает существующий каталог.
    """
    dest = qt_forms_user_dir(user_root=user_root, version=version)
    if dest.is_dir() and any(dest.iterdir()):
        return dest
    src = Path(source) if source is not None else bundled_forms_dir(version)
    if not src.is_dir():
        raise FormsCatalogError(f"Нет комплекта Формы для Qt:\n{src}")
    dest.parent.mkdir(parents=True, exist_ok=True)
    if dest.exists():
        shutil.rmtree(dest)
    shutil.copytree(src, dest)
    return dest.resolve()


def default_forms_dir() -> Path:
    """Каталог Формы по умолчанию: bundled ``Формы/<версия>/`` (не Excel tk)."""
    return bundled_forms_dir()


class FormsCatalog:
    """Поиск шаблонов в комплекте версии Qt (ODS/XLSX, ODT/DOCX; приоритет ODF)."""

    def __init__(self, forms_dir: Path | str | None = None) -> None:
        if forms_dir is not None:
            self._forms_dir = Path(forms_dir)
        else:
            self._forms_dir = default_forms_dir()

    @classmethod
    def for_user_workdir(
        cls,
        *,
        user_root: Path | str | None = None,
        version: str | None = None,
    ) -> FormsCatalog:
        """Рабочая копия комплекта версии (правка ODS без затрагивания bundled)."""
        return cls(ensure_qt_forms_workdir(user_root=user_root, version=version))

    @property
    def forms_dir(self) -> Path:
        return self._forms_dir

    @property
    def version(self) -> str:
        return APP_PACKAGE_VERSION

    def find_raw(self, stem: str, *extensions: str) -> Path:
        """Найти файл по stem.

        Если есть несколько расширений — берётся файл с наибольшим mtime
        (свежая правка Excel не перекрывается старым ODS и наоборот).
        При одинаковом mtime сохраняется порядок ``extensions`` (ODF раньше).
        """
        if not extensions:
            raise FormsCatalogError(f"Не указаны расширения для «{stem}».")
        folder = self._forms_dir
        found: list[Path] = []
        for ext in extensions:
            e = ext if ext.startswith(".") else f".{ext}"
            path = folder / f"{stem}{e}"
            if path.is_file():
                found.append(path)
        if not found:
            wanted = ", ".join(extensions)
            raise FormsCatalogError(
                f"В каталоге шаблонов Qt ({APP_PACKAGE_VERSION}) нет «{stem}» "
                f"({wanted}):\n{folder}"
            )
        if len(found) == 1:
            return found[0].resolve()

        def _rank(p: Path) -> tuple[int, float]:
            # Сначала порядок extensions (ODF раньше Excel/Word), затем свежесть.
            try:
                mtime = p.stat().st_mtime
            except OSError:
                mtime = 0.0
            order = next(
                (
                    i
                    for i, ext in enumerate(extensions)
                    if p.suffix.lower()
                    == (ext if ext.startswith(".") else f".{ext}").lower()
                ),
                99,
            )
            return (-order, mtime)

        return max(found, key=_rank).resolve()

    # === Сырые пути (ODF) ===

    def employees_workbook_raw(self) -> Path:
        return self.find_raw(_EMPLOYEES_STEM, *_SPREADSHEET_EXTS)

    def programs_workbook_raw(self) -> Path:
        """Programs_base_OT.* предпочтительнее Programs_base.* (форма OT с программой А)."""
        try:
            return self.find_raw(_PROGRAMS_OT_STEM, *_SPREADSHEET_EXTS)
        except FormsCatalogError:
            return self.find_raw(_PROGRAMS_STEM, *_SPREADSHEET_EXTS)

    def mintrud_template_raw(self) -> Path:
        """Шаблон Минтруда — ``.xlsx`` (не ODS)."""
        return self.find_raw(_MINTRUD_STEM, *_MINTRUD_EXTS)

    def protocol_template_raw(self, *, technical: bool = False) -> Path:
        stem = _PROTOCOL_TECH_STEM if technical else _PROTOCOL_OT_STEM
        return self.find_raw(stem, *_PROTOCOL_EXTS)

    # === Пути после подготовки для openpyxl (внутренний кэш, не файл пользователя) ===

    def employees_workbook_for_openpyxl(self) -> Path:
        """ODS→временный XLSX-кэш через AlterOffice/LibreOffice при необходимости."""
        return resolve_openpyxl_workbook_path(self.employees_workbook_raw())

    def programs_workbook_for_openpyxl(self) -> Path:
        return resolve_openpyxl_workbook_path(self.programs_workbook_raw())

    def mintrud_template_for_openpyxl(self) -> Path:
        """Уже Excel — без конвертации ODS."""
        path = self.mintrud_template_raw()
        if path.suffix.lower() in {".xlsx", ".xlsm"}:
            return path.resolve()
        return resolve_openpyxl_workbook_path(path)

    def protocol_template_for_docx(self, *, technical: bool = False) -> Path:
        """Устарело: возвращает сырой ``.odt``."""
        return self.protocol_template_raw(technical=technical)
