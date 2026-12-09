# -*- coding: utf-8 -*-
"""Путь к реестру обученных Минтруда и подбор регистрационных номеров (без UI)."""

from __future__ import annotations

import re
from pathlib import Path

from employees_io import EmployeeRecord
from mintrud_trained_registry import (
    TrainedRegistryIndex,
    TrainedRegistryPathStatus,
    check_trained_registry_file_access,
    filter_candidates_for_program_block,
    load_trained_registry_index,
    normalize_trained_registry_path,
    trained_registry_status_user_message,
)
from protocol_docx import format_protocol_number_for_template

from .settings_service import SETTING_MINTRUD_TRAINED_REGISTRY, SettingsService


def format_grade_with_registry(grade: str, registry_no: str) -> str:
    """Оценка + номера реестра (как в DOCX-ячейке результата)."""
    g = (grade or "").strip()
    if not g:
        return ""
    titled = g[:1].upper() + g[1:] if len(g) > 1 else g.upper()
    raw = (registry_no or "").strip()
    if not raw:
        return f"{titled},"
    parts = [p.strip() for p in re.split(r"[\n,;]+", raw) if p.strip()]
    lines = [f"{titled},"]
    for part in parts:
        if re.match(r"^№\s*", part):
            lines.append(part)
        else:
            lines.append(f"№ {part}")
    return "\n".join(lines)


class TrainedRegistryService:
    """Настройка пути и разбор выгрузки «Реестр обученных» (.xlsx)."""

    def __init__(self, settings: SettingsService) -> None:
        self._settings = settings
        # Путь только на текущий запуск (без записи в настройки).
        self._session_path: str = ""

    def get_path_raw(self) -> str:
        """Сохранённый путь в настройках (без session)."""
        return self._settings.get(SETTING_MINTRUD_TRAINED_REGISTRY, "").strip()

    def effective_path_raw(self) -> str:
        """Session-путь, иначе сохранённый в настройках."""
        session = (self._session_path or "").strip()
        if session:
            return session
        return self.get_path_raw()

    def set_path(self, path: Path | str | None) -> None:
        """Сохранить путь к .xlsx в настройках (пустая строка — сброс)."""
        raw = str(path or "").strip()
        self._settings.set(SETTING_MINTRUD_TRAINED_REGISTRY, raw)
        if raw:
            self._session_path = ""

    def set_session_path(self, path: Path | str | None) -> None:
        """Путь только для этой сессии — в настройки не пишется."""
        self._session_path = str(path or "").strip()

    def clear_session_path(self) -> None:
        """Сбросить одноразовый путь сессии."""
        self._session_path = ""

    def clear_path(self) -> None:
        """Убрать путь реестра из настроек и сессии."""
        self._session_path = ""
        self.set_path("")

    def path_status(self) -> TrainedRegistryPathStatus:
        """not_set / ok / not_found / inaccessible."""
        return check_trained_registry_file_access(self.effective_path_raw())

    def status_message(self) -> str:
        """Текст для UI о состоянии файла реестра."""
        raw = self.effective_path_raw()
        return trained_registry_status_user_message(
            check_trained_registry_file_access(raw), raw
        )

    def usable_path(self) -> Path | None:
        """Путь только если файл читается; иначе None."""
        raw = self.effective_path_raw()
        if check_trained_registry_file_access(raw) != "ok":
            return None
        return normalize_trained_registry_path(raw)

    def load_index(self) -> TrainedRegistryIndex | None:
        """Индекс строк реестра или None при ошибке разбора."""
        return load_trained_registry_index(self.usable_path())

    def resolve_numbers_text(
        self,
        employees: list[EmployeeRecord],
        *,
        protocol_no: str,
        date_str: str,
        program_titles: list[str],
        program_keys: list[str] | None = None,
    ) -> str:
        """
        Подобрать номера реестра для сотрудников и программ.
        Возвращает строку через запятую (для ячейки результата / ODT).
        """
        idx = self.load_index()
        if idx is None or not employees:
            return ""
        queries = _protocol_queries(protocol_no, date_str)
        titles = [t for t in (program_titles or []) if (t or "").strip()]
        keys = list(program_keys or [])
        require_prof = bool(keys) and any(k.upper() == "B" for k in keys)
        found: list[str] = []
        seen: set[str] = set()
        for emp in employees:
            cands = idx.candidates_for_employee(
                emp,
                queries,
                apply_profession_filter_for_registry=require_prof,
            )
            cands = filter_candidates_for_program_block(cands, titles)
            hints = titles if titles else [""]
            nums = idx.registry_numbers_for_hints(
                cands,
                hints,
                emp=emp,
                require_profession_for_registry=require_prof,
            )
            for n in nums:
                n = (n or "").strip()
                if n and n not in seen:
                    seen.add(n)
                    found.append(n)
        return ", ".join(found)


def _protocol_queries(protocol_no: str, date_str: str) -> list[str]:
    raw = (protocol_no or "").strip()
    out: list[str] = []
    if raw:
        out.append(raw)
    fmt = format_protocol_number_for_template(raw, date_str or "")
    if fmt and fmt not in out:
        out.append(fmt)
    return out
