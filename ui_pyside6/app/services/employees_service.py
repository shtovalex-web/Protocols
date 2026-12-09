# -*- coding: utf-8 -*-
"""Сервис сотрудников Excel/ODS: load / add / archive / restore без UI.

Обёртка над ``employees_io`` для tk и PySide6. Исключения —
``EmployeeExcelError`` (без messagebox).

При каноне Qt (``Data_base.ods``) правки идут в соседний ``.xlsx``:
сначала копируется содержимое ODS, затем запись. Чтение берёт xlsx после правок,
но если соседний xlsx беднее ODS (двойной комплект) — читается ODS.
"""

from __future__ import annotations

import logging
from dataclasses import dataclass
from pathlib import Path

from employees_io import (
    ArchivedEmployeeEntry,
    EmployeeRecord,
    add_employee_to_excel,
    archive_employees_in_excel,
    employees_workbook_read_path,
    employees_workbook_writable_path,
    ensure_employees_workbook_for_edit,
    load_archived_employee_entries_from_excel,
    load_employees_from_excel,
    restore_archived_employee_entries,
    restore_employees_from_archive,
)

from .forms_catalog import FormsCatalog

_logger = logging.getLogger(__name__)


@dataclass(frozen=True)
class ArchiveMoveResult:
    """Итог переноса в архив (в т.ч. частичный)."""

    moved: int
    requested: int

    @property
    def partial(self) -> bool:
        return self.moved < self.requested

    @property
    def missing(self) -> int:
        return max(0, self.requested - self.moved)


class EmployeesService:
    """Операции с книгой сотрудников (Data_base.ods / .xlsx, лист rabotnik)."""

    def __init__(self, workbook_path: Path | str) -> None:
        from employees_io import remap_qt_bundled_forms_path

        self._path = remap_qt_bundled_forms_path(Path(workbook_path))

    @classmethod
    def from_forms_catalog(cls, catalog: FormsCatalog | None = None) -> EmployeesService:
        """Шаблон сотрудников из ``Формы/Data_base.ods`` (LibreOffice вместо Excel)."""
        cat = catalog or FormsCatalog()
        return cls(cat.employees_workbook_raw())

    @property
    def path(self) -> Path:
        """Путь, с которым создан сервис (может указывать на ODS/bundle)."""
        return self._path

    def writable_path(self) -> Path:
        """Куда реально пишутся правки (не bundle, не .office_cache)."""
        return employees_workbook_writable_path(self._path)

    def _read_path(self) -> Path:
        """Актуальный файл для чтения (xlsx после правок, иначе исходник)."""
        return employees_workbook_read_path(self._path)

    def _edit_path(self) -> Path:
        """Подготовить и вернуть xlsx для записи."""
        return ensure_employees_workbook_for_edit(self._path)

    def _sync_ods_mirror(self, xlsx: Path) -> None:
        """Обновить исходный ODS после правок xlsx (канон Qt), если возможно."""
        if self._path.suffix.lower() != ".ods":
            return
        if xlsx.resolve() == self._path.resolve():
            return
        try:
            from bundle_integration import BundleOfficeConvertError, export_workbook_as_ods
        except ImportError:
            return
        try:
            export_workbook_as_ods(xlsx, self._path)
        except (BundleOfficeConvertError, OSError) as err:
            _logger.warning(
                "Не удалось обновить ODS после правки сотрудников (%s): %s",
                self._path.name,
                err,
            )

    # === Этап 1: чтение ===

    def load(self, *, sheet_name: str | None = None) -> list[EmployeeRecord]:
        """Загрузить сотрудников с листа rabotnik (или указанного листа)."""
        path = self._read_path()
        if sheet_name is None:
            return load_employees_from_excel(path)
        return load_employees_from_excel(path, sheet_name=sheet_name)

    def list_archived(self) -> list[ArchivedEmployeeEntry]:
        """Записи листа архива с номерами строк Excel."""
        return load_archived_employee_entries_from_excel(self._read_path())

    # === Этап 2: запись ===

    def add(self, record: EmployeeRecord, *, backup: bool = True) -> int:
        """Добавить сотрудника; при profession2 — две строки. Возвращает число строк."""
        xlsx = self._edit_path()
        n = add_employee_to_excel(xlsx, record, backup=backup)
        self._sync_ods_mirror(xlsx)
        return n

    def archive(
        self,
        records: list[EmployeeRecord],
        *,
        backup: bool = True,
    ) -> ArchiveMoveResult:
        """Перенести выбранных на лист rabotnik_archive."""
        requested = len(records)
        if requested == 0:
            return ArchiveMoveResult(moved=0, requested=0)
        xlsx = self._edit_path()
        moved = archive_employees_in_excel(xlsx, records, backup=backup)
        self._sync_ods_mirror(xlsx)
        return ArchiveMoveResult(moved=moved, requested=requested)

    def restore_entries(
        self,
        entries: list[ArchivedEmployeeEntry],
        *,
        backup: bool = True,
    ) -> int:
        """Восстановить по номерам строк архива (как диалог «Архив…»)."""
        xlsx = self._edit_path()
        n = restore_archived_employee_entries(xlsx, entries, backup=backup)
        self._sync_ods_mirror(xlsx)
        return n

    def restore_by_records(
        self,
        records: list[EmployeeRecord],
        *,
        backup: bool = True,
    ) -> int:
        """Восстановить по совпадению ФИО + должность."""
        xlsx = self._edit_path()
        n = restore_employees_from_archive(xlsx, records, backup=backup)
        self._sync_ods_mirror(xlsx)
        return n
