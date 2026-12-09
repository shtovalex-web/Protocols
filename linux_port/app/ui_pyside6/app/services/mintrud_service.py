# -*- coding: utf-8 -*-
"""Сервис выгрузки Минтруда: выбранные id журнала → Excel + XML без UI.

Шаблон Минтруда остаётся **Excel (.xlsx) + .xml** (XSD/maps). В ODS не переводим.
Протоколы Qt по-прежнему только ODT.
"""

from __future__ import annotations

from collections.abc import Callable, Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from employees_io import EmployeeRecord
from mintrud_export import (
    build_export_rows,
    dedupe_export_data_rows,
    mintrud_template_path,
    write_mintrud_template_xlsx,
)
from protocol_docx import v_program_merged_parts_for_raw_employee
from protocol_journal import PROTOCOL_JOURNAL_KIND_OT

from .forms_catalog import FormsCatalog
from .journal_service import JournalService


class MintrudServiceError(ValueError):
    """Ошибка выбора записей или параметров выгрузки Минтруда."""


@dataclass(frozen=True)
class MintrudExportResult:
    """Итог выгрузки шаблона (xlsx + xml для портала)."""

    xlsx_path: Path
    xml_path: Path
    journal_records_used: int
    data_rows_count: int


class MintrudService:
    """Выгрузка «Шаблон для сайта Минтруда» по id записей журнала."""

    def __init__(
        self,
        db_path: Path | str | None = None,
        *,
        forms: FormsCatalog | None = None,
    ) -> None:
        self._journal = JournalService(db_path)
        self._forms = forms

    @classmethod
    def from_forms_catalog(
        cls,
        catalog: FormsCatalog | None = None,
        *,
        db_path: Path | str | None = None,
    ) -> MintrudService:
        """Исходник шаблона может быть ODS в ``Формы``; выгрузка пользователю — xlsx+xml."""
        return cls(db_path, forms=catalog or FormsCatalog())

    @property
    def journal(self) -> JournalService:
        return self._journal

    # === Этап 1: выбор записей журнала ===

    def records_by_ids(
        self,
        record_ids: Sequence[int],
        *,
        protocol_kind: str = PROTOCOL_JOURNAL_KIND_OT,
    ) -> list[dict[str, Any]]:
        """Вернуть строки журнала в порядке ``record_ids`` (только найденные)."""
        ids = [int(x) for x in record_ids]
        if not ids:
            raise MintrudServiceError("Не выбраны записи журнала для выгрузки.")
        by_id = {
            int(r["id"]): r
            for r in self._journal.list_display(protocol_kind)
            if r.get("id") is not None
        }
        missing = [i for i in ids if i not in by_id]
        if missing:
            raise MintrudServiceError(
                "В журнале не найдены записи с id: "
                + ", ".join(str(i) for i in missing[:10])
                + ("…" if len(missing) > 10 else "")
            )
        return [by_id[i] for i in ids]

    def build_rows(
        self,
        records: list[dict[str, Any]],
        *,
        inn_employer: str = "",
        employer_name: str = "",
        inn_org2: str = "",
        org2_name: str = "",
        employees: list[EmployeeRecord] | None = None,
        employees_excel_path: Path | None = None,
        programs_excel_path: Path | None = None,
        v_parts_for_employee: Callable[[Path, EmployeeRecord], list[str]] | None = None,
    ) -> list[dict[str, Any]]:
        """Построить и дедуплицировать строки данных (без записи файлов)."""
        raw = build_export_rows(
            records,
            inn_employer=inn_employer,
            employer_name=employer_name,
            inn_org2=inn_org2,
            org2_name=org2_name,
            employees=employees,
            employees_excel_path=employees_excel_path,
            programs_excel_path=programs_excel_path,
            v_parts_for_employee=v_parts_for_employee,
        )
        return dedupe_export_data_rows(raw)

    # === Этап 2–3: преобразование → запись xlsx/xml ===

    def export_selected(
        self,
        out_xlsx: Path | str,
        record_ids: Sequence[int],
        *,
        protocol_kind: str = PROTOCOL_JOURNAL_KIND_OT,
        inn_employer: str = "",
        employer_name: str = "",
        inn_org2: str = "",
        org2_name: str = "",
        employees: list[EmployeeRecord] | None = None,
        employees_excel_path: Path | None = None,
        programs_excel_path: Path | None = None,
        template_path: Path | None = None,
        v_parts_for_employee: Callable[[Path, EmployeeRecord], list[str]] | None = None,
    ) -> MintrudExportResult:
        """Выгрузить выбранные id журнала в Excel и одноимённый XML (не ODS)."""
        records = self.records_by_ids(record_ids, protocol_kind=protocol_kind)
        v_cb = (
            v_parts_for_employee
            if v_parts_for_employee is not None
            else v_program_merged_parts_for_raw_employee
        )
        data_preview = self.build_rows(
            records,
            inn_employer=inn_employer,
            employer_name=employer_name,
            inn_org2=inn_org2,
            org2_name=org2_name,
            employees=employees,
            employees_excel_path=employees_excel_path,
            programs_excel_path=programs_excel_path,
            v_parts_for_employee=v_cb,
        )
        out = Path(out_xlsx)
        if out.suffix.lower() not in {".xlsx", ".xlsm"}:
            out = out.with_suffix(".xlsx")
        out.parent.mkdir(parents=True, exist_ok=True)
        if template_path is not None:
            tpl: Path | None = Path(template_path)
        elif self._forms is not None:
            tpl = self._forms.mintrud_template_for_openpyxl()
        else:
            found = mintrud_template_path()
            tpl = Path(found) if found is not None else None
        write_mintrud_template_xlsx(
            out,
            records,
            template_path=tpl,
            inn_employer=inn_employer,
            employer_name=employer_name,
            inn_org2=inn_org2,
            org2_name=org2_name,
            employees=employees,
            employees_excel_path=employees_excel_path,
            programs_excel_path=programs_excel_path,
            v_parts_for_employee=v_cb,
        )
        resolved = out.expanduser().resolve()
        return MintrudExportResult(
            xlsx_path=resolved,
            xml_path=resolved.with_suffix(".xml"),
            journal_records_used=len(records),
            data_rows_count=len(data_preview),
        )

    def load_employer_from_settings(self) -> tuple[str, str, str, str]:
        """ИНН/название работодателя и организации 2 из настроек БД приложения."""
        from .settings_service import SettingsService

        data = SettingsService().get_mintrud_employer()
        return (
            data["inn_employer"],
            data["employer_name"],
            data["inn_org2"],
            data["org2_name"],
        )
