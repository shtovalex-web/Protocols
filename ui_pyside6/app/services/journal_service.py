# -*- coding: utf-8 -*-
"""Сервис журнала протоколов (SQLite) без UI.

Обёртка над ``protocol_journal``. Опциональный ``db_path`` для тестов и
изолированных запусков (временно подменяет ``database_path``).
"""

from __future__ import annotations

from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path
from typing import Any

from employees_io import EmployeeRecord
from protocol_db import init_db, init_protocols_db_file
from protocol_journal import (
    PROTOCOL_JOURNAL_KIND_OT,
    PROTOCOL_JOURNAL_KIND_TECH,
    build_protocol_export_meta_json,
    clear_protocol_journal,
    delete_protocol_journal_rows_by_ids,
    format_journal_list_line,
    get_all_protocols,
    get_protocols_journal_display,
    purge_duplicate_protocol_journal_rows,
    save_protocol,
)
import protocol_journal as _protocol_journal


class JournalService:
    """CRUD журнала protocols для tk / Qt без messagebox."""

    KIND_OT = PROTOCOL_JOURNAL_KIND_OT
    KIND_TECH = PROTOCOL_JOURNAL_KIND_TECH

    def __init__(self, db_path: Path | str | None = None) -> None:
        self._db_path = Path(db_path) if db_path is not None else None

    @property
    def db_path(self) -> Path | None:
        """Явный путь к БД или None (тогда путь приложения по умолчанию)."""
        return self._db_path

    def _ensure_schema(self) -> None:
        """Создать таблицу protocols, если БД появилась без неё (например после SettingsService)."""
        if self._db_path is not None:
            init_protocols_db_file(self._db_path)
        else:
            init_db()

    @contextmanager
    def _database_scope(self) -> Iterator[None]:
        # === Этап: привязка к файлу БД + схема ===
        self._ensure_schema()
        if self._db_path is None:
            yield
            return
        path = self._db_path
        original = _protocol_journal.database_path
        _protocol_journal.database_path = lambda: path  # type: ignore[assignment]
        try:
            yield
        finally:
            _protocol_journal.database_path = original  # type: ignore[assignment]

    # === Этап 1: запись ===

    def save(
        self,
        *,
        fio: str,
        topic: str,
        date: str,
        grade: str,
        content: str,
        export_meta_json: str | None = None,
        protocol_kind: str = PROTOCOL_JOURNAL_KIND_OT,
    ) -> int:
        """Сохранить или обновить запись (upsert по правилам журнала). Возвращает id."""
        with self._database_scope():
            return save_protocol(
                fio,
                topic,
                date,
                grade,
                content,
                export_meta_json,
                protocol_kind=protocol_kind,
            )

    def build_export_meta(
        self,
        program_keys: list[str],
        program_titles: list[str],
        *,
        protocol_no_formatted: str,
        persons_raw: list[EmployeeRecord] | None = None,
        persons_row_source: list[EmployeeRecord] | None = None,
        face_sheet_profession: str | None = None,
        v_prof_enabled_by_fio: dict[str, frozenset[str]] | None = None,
        v_prof_main_by_fio: dict[str, str] | None = None,
    ) -> str:
        """JSON метаданных для Минтруда / upsert-ключа."""
        return build_protocol_export_meta_json(
            program_keys,
            program_titles,
            protocol_no_formatted=protocol_no_formatted,
            persons_raw=persons_raw,
            persons_row_source=persons_row_source,
            face_sheet_profession=face_sheet_profession,
            v_prof_enabled_by_fio=v_prof_enabled_by_fio,
            v_prof_main_by_fio=v_prof_main_by_fio,
        )

    # === Этап 2: чтение ===

    def list_display(self, protocol_kind: str | None = None) -> list[dict[str, Any]]:
        """Строки для UI-списка (без дублей)."""
        with self._database_scope():
            return get_protocols_journal_display(protocol_kind)

    def list_all(self, protocol_kind: str | None = None) -> list[dict[str, Any]]:
        """Все строки журнала (включая технические дубли до purge)."""
        with self._database_scope():
            return get_all_protocols(protocol_kind)

    def format_list_line(self, row: dict[str, Any]) -> str:
        """Подпись строки для Listbox / QListWidget."""
        return format_journal_list_line(row)

    # === Этап 3: удаление / обслуживание ===

    def records_by_ids(self, ids: list[int]) -> list[dict[str, Any]]:
        """Записи журнала по id (порядок как в ids; отсутствующие пропускаются)."""
        want = [int(i) for i in ids]
        with self._database_scope():
            all_rows = get_all_protocols(None)
        by_id = {int(r["id"]): r for r in all_rows}
        return [by_id[i] for i in want if i in by_id]

    def delete_by_ids(self, ids: list[int]) -> int:
        """Удалить записи по id. Возвращает число удалённых."""
        with self._database_scope():
            return delete_protocol_journal_rows_by_ids(ids)

    def clear(self, protocol_kind: str | None = None) -> int:
        """Очистить журнал (вид или все)."""
        with self._database_scope():
            return clear_protocol_journal(protocol_kind)

    def purge_duplicates(self) -> int:
        """Удалить старые дубликаты, оставить запись с наибольшим id."""
        with self._database_scope():
            return purge_duplicate_protocol_journal_rows(
                self._db_path if self._db_path is not None else None
            )
