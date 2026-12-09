# -*- coding: utf-8 -*-
"""Сервис настроек приложения (таблица app_settings) без UI.

Прямой доступ к SQLite — без ``commission_admin`` / tkinter.
Ключи совместимы с существующей БД ``protocols.db``.
"""

from __future__ import annotations

import sqlite3
from collections.abc import Iterable, Iterator, Mapping
from pathlib import Path

from app_paths import application_user_dir

DATABASE_FILENAME = "protocols.db"

# === Ключи (совпадают с commission_admin / ui_theme) ===
SETTING_TECH_PROTOCOL_TEMPLATE_DOCX = "tech_protocol_template_docx"
SETTING_PROTECT_BUNDLE_TEMPLATES = "protect_bundle_protocol_templates"
SETTING_UI_COLOR_SCHEME = "ui_color_scheme"
SETTING_COMMISSION_ORDER_NO = "commission_order_no"
SETTING_COMMISSION_ORDER_DATE = "commission_order_date"
SETTING_COMMISSION_VENUE_SUBDIVISION = "commission_venue_subdivision"
SETTING_COMMISSION_ORDER_APPROVER = "commission_order_approver"
SETTING_MINTRUD_INN_EMPLOYER = "mintrud_inn_employer"
SETTING_MINTRUD_EMPLOYER_NAME = "mintrud_employer_name"
SETTING_MINTRUD_INN_ORG2 = "mintrud_inn_org2"
SETTING_MINTRUD_ORG2_NAME = "mintrud_org2_name"
SETTING_MINTRUD_TRAINED_REGISTRY = "mintrud_trained_registry_xlsx_path"
# Переопределения путей (в tk — сессия; в Qt сохраняем в app_settings)
SETTING_EMPLOYEES_WORKBOOK = "employees_workbook_path"
SETTING_PROGRAMS_WORKBOOK = "programs_workbook_path"
SETTING_PROTOCOL_TEMPLATE_OT = "protocol_template_ot_path"
# Метки mtime|size последнего успешного чтения (опрос при изменении файла)
SETTING_EMPLOYEES_SEEN_STAMP = "employees_workbook_seen_stamp"
SETTING_PROGRAMS_SEEN_STAMP = "programs_workbook_seen_stamp"


def _default_database_path() -> Path:
    return application_user_dir() / DATABASE_FILENAME


def ensure_app_settings_table(conn: sqlite3.Connection) -> None:
    """Создать таблицу app_settings при отсутствии."""
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS app_settings (
            key TEXT PRIMARY KEY,
            value TEXT NOT NULL
        )
        """
    )


class SettingsService:
    """get/set строковых настроек в ``app_settings``."""

    def __init__(self, db_path: Path | str | None = None) -> None:
        self._db_path = (
            Path(db_path) if db_path is not None else _default_database_path()
        )

    @property
    def db_path(self) -> Path:
        """Путь к файлу БД настроек."""
        return self._db_path

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self._db_path))
        ensure_app_settings_table(conn)
        return conn

    # === Этап 1: чтение / запись ===

    def get(self, key: str, default: str = "") -> str:
        """Вернуть значение настройки или default."""
        conn = self._connect()
        try:
            row = conn.execute(
                "SELECT value FROM app_settings WHERE key = ?",
                (key,),
            ).fetchone()
            return str(row[0]) if row and row[0] is not None else default
        finally:
            conn.close()

    def set(self, key: str, value: str) -> None:
        """Записать или обновить настройку."""
        conn = self._connect()
        try:
            conn.execute(
                """
                INSERT INTO app_settings (key, value) VALUES (?, ?)
                ON CONFLICT(key) DO UPDATE SET value = excluded.value
                """,
                (key, value),
            )
            conn.commit()
        finally:
            conn.close()

    def get_many(self, keys: Iterable[str]) -> dict[str, str]:
        """Несколько ключей; отсутствующие → пустая строка."""
        result: dict[str, str] = {}
        key_list = list(keys)
        if not key_list:
            return result
        conn = self._connect()
        try:
            placeholders = ",".join("?" * len(key_list))
            rows = conn.execute(
                f"SELECT key, value FROM app_settings WHERE key IN ({placeholders})",
                key_list,
            ).fetchall()
        finally:
            conn.close()
        found = {str(k): str(v) if v is not None else "" for k, v in rows}
        for key in key_list:
            result[key] = found.get(key, "")
        return result

    def items(self) -> Iterator[tuple[str, str]]:
        """Все пары key/value из таблицы."""
        conn = self._connect()
        try:
            rows = conn.execute(
                "SELECT key, value FROM app_settings ORDER BY key"
            ).fetchall()
        finally:
            conn.close()
        for key, value in rows:
            yield str(key), str(value) if value is not None else ""

    def as_dict(self) -> dict[str, str]:
        """Снимок всех настроек."""
        return dict(self.items())

    def update(self, mapping: Mapping[str, str]) -> None:
        """Пакетная запись нескольких ключей в одной транзакции."""
        conn = self._connect()
        try:
            for key, value in mapping.items():
                conn.execute(
                    """
                    INSERT INTO app_settings (key, value) VALUES (?, ?)
                    ON CONFLICT(key) DO UPDATE SET value = excluded.value
                    """,
                    (key, value),
                )
            conn.commit()
        finally:
            conn.close()

    # === Этап 2: часто используемые хелперы ===

    def get_tech_protocol_template_path(self) -> str:
        return self.get(SETTING_TECH_PROTOCOL_TEMPLATE_DOCX, "")

    def set_tech_protocol_template_path(self, path: str) -> None:
        self.set(SETTING_TECH_PROTOCOL_TEMPLATE_DOCX, (path or "").strip())

    def get_employees_workbook_override(self) -> str:
        return self.get(SETTING_EMPLOYEES_WORKBOOK, "").strip()

    def set_employees_workbook_override(self, path: str) -> None:
        self.set(SETTING_EMPLOYEES_WORKBOOK, (path or "").strip())

    def get_programs_workbook_override(self) -> str:
        return self.get(SETTING_PROGRAMS_WORKBOOK, "").strip()

    def set_programs_workbook_override(self, path: str) -> None:
        self.set(SETTING_PROGRAMS_WORKBOOK, (path or "").strip())

    def get_employees_workbook_seen_stamp(self) -> str:
        return self.get(SETTING_EMPLOYEES_SEEN_STAMP, "").strip()

    def set_employees_workbook_seen_stamp(self, stamp: str) -> None:
        self.set(SETTING_EMPLOYEES_SEEN_STAMP, (stamp or "").strip())

    def get_programs_workbook_seen_stamp(self) -> str:
        return self.get(SETTING_PROGRAMS_SEEN_STAMP, "").strip()

    def set_programs_workbook_seen_stamp(self, stamp: str) -> None:
        self.set(SETTING_PROGRAMS_SEEN_STAMP, (stamp or "").strip())

    def get_protocol_template_ot_override(self) -> str:
        return self.get(SETTING_PROTOCOL_TEMPLATE_OT, "").strip()

    def set_protocol_template_ot_override(self, path: str) -> None:
        self.set(SETTING_PROTOCOL_TEMPLATE_OT, (path or "").strip())

    def get_protect_bundle_templates(self) -> bool:
        return self.get(SETTING_PROTECT_BUNDLE_TEMPLATES, "1").strip() != "0"

    def set_protect_bundle_templates(self, enabled: bool) -> None:
        self.set(SETTING_PROTECT_BUNDLE_TEMPLATES, "1" if enabled else "0")

    def get_ui_color_scheme(self, default: str = "nordic") -> str:
        raw = self.get(SETTING_UI_COLOR_SCHEME, default).strip()
        return raw or default

    def set_ui_color_scheme(self, scheme_id: str) -> None:
        self.set(SETTING_UI_COLOR_SCHEME, (scheme_id or "").strip())

    def get_commission_ot(self) -> dict[str, str]:
        return {
            "order_no": self.get(SETTING_COMMISSION_ORDER_NO, ""),
            "order_date": self.get(SETTING_COMMISSION_ORDER_DATE, ""),
            "venue": self.get(SETTING_COMMISSION_VENUE_SUBDIVISION, ""),
            "approver": self.get(SETTING_COMMISSION_ORDER_APPROVER, ""),
        }

    def set_commission_ot(
        self,
        *,
        order_no: str,
        order_date: str,
        venue: str,
        approver: str,
    ) -> None:
        self.update(
            {
                SETTING_COMMISSION_ORDER_NO: (order_no or "").strip(),
                SETTING_COMMISSION_ORDER_DATE: (order_date or "").strip(),
                SETTING_COMMISSION_VENUE_SUBDIVISION: (venue or "").strip(),
                SETTING_COMMISSION_ORDER_APPROVER: (approver or "").strip(),
            }
        )

    def get_mintrud_employer(self) -> dict[str, str]:
        return {
            "inn_employer": self.get(SETTING_MINTRUD_INN_EMPLOYER, ""),
            "employer_name": self.get(SETTING_MINTRUD_EMPLOYER_NAME, ""),
            "inn_org2": self.get(SETTING_MINTRUD_INN_ORG2, ""),
            "org2_name": self.get(SETTING_MINTRUD_ORG2_NAME, ""),
            "registry_path": self.get(SETTING_MINTRUD_TRAINED_REGISTRY, ""),
        }

    def set_mintrud_employer(
        self,
        *,
        inn_employer: str,
        employer_name: str,
        inn_org2: str = "",
        org2_name: str = "",
        registry_path: str = "",
    ) -> None:
        self.update(
            {
                SETTING_MINTRUD_INN_EMPLOYER: (inn_employer or "").strip(),
                SETTING_MINTRUD_EMPLOYER_NAME: (employer_name or "").strip(),
                SETTING_MINTRUD_INN_ORG2: (inn_org2 or "").strip(),
                SETTING_MINTRUD_ORG2_NAME: (org2_name or "").strip(),
                SETTING_MINTRUD_TRAINED_REGISTRY: (registry_path or "").strip(),
            }
        )
