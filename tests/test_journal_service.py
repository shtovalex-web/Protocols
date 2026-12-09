# -*- coding: utf-8 -*-
"""JournalService: журнал протоколов SQLite без tkinter."""

from __future__ import annotations

import ast
import tempfile
import unittest
from pathlib import Path

try:
    from _bootstrap import (
        ROOT,
        close_tracked_sqlite_connections,
        enable_sqlite_test_tracking,
        setup_main_project_paths,
    )
except ImportError:
    from tests._bootstrap import (
        ROOT,
        close_tracked_sqlite_connections,
        enable_sqlite_test_tracking,
        setup_main_project_paths,
    )

setup_main_project_paths()

from employees_io import EmployeeRecord  # noqa: E402
from protocol_db import init_protocols_db_file  # noqa: E402
from protocol_journal import PROTOCOL_JOURNAL_KIND_OT  # noqa: E402


class TestJournalService(unittest.TestCase):
    def setUp(self) -> None:
        enable_sqlite_test_tracking()
        self._tmp = tempfile.TemporaryDirectory()
        self.db_path = Path(self._tmp.name) / "protocols.db"
        init_protocols_db_file(self.db_path)

    def tearDown(self) -> None:
        close_tracked_sqlite_connections()
        self._tmp.cleanup()

    def test_module_has_no_tkinter_import(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "services" / "journal_service.py").read_text(
            encoding="utf-8"
        )
        tree = ast.parse(src)
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    self.assertFalse(
                        alias.name == "tkinter" or alias.name.startswith("tkinter."),
                    )
            if isinstance(node, ast.ImportFrom) and node.module:
                self.assertFalse(
                    node.module == "tkinter" or node.module.startswith("tkinter."),
                )

    def test_save_list_upsert_delete(self) -> None:
        from ui_pyside6.app.services.journal_service import JournalService

        svc = JournalService(self.db_path)
        meta = svc.build_export_meta(
            ["B"],
            ["Базовая"],
            protocol_no_formatted="5-06-2026",
            persons_raw=[EmployeeRecord(fio="Иванов И.И.", profession="Слесарь")],
            face_sheet_profession="Слесарь",
        )
        id1 = svc.save(
            fio="Иванов И.И.",
            topic="Базовая",
            date="09.06.2026",
            grade="удовлетворительно",
            content="текст1",
            export_meta_json=meta,
            protocol_kind=PROTOCOL_JOURNAL_KIND_OT,
        )
        id2 = svc.save(
            fio="Иванов И.И.",
            topic="Базовая обновлено",
            date="09.06.2026",
            grade="неудовлетворительно",
            content="текст2",
            export_meta_json=meta,
            protocol_kind=PROTOCOL_JOURNAL_KIND_OT,
        )
        self.assertEqual(id1, id2)
        rows = svc.list_display(PROTOCOL_JOURNAL_KIND_OT)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["grade"], "неудовлетворительно")
        line = svc.format_list_line(rows[0])
        self.assertIn("Иванов", line)

        deleted = svc.delete_by_ids([id1])
        self.assertEqual(deleted, 1)
        self.assertEqual(svc.list_display(PROTOCOL_JOURNAL_KIND_OT), [])

    def test_clear_kind(self) -> None:
        from ui_pyside6.app.services.journal_service import JournalService

        svc = JournalService(self.db_path)
        meta = svc.build_export_meta(
            ["B"],
            ["Базовая"],
            protocol_no_formatted="1-01-2026",
            persons_raw=[EmployeeRecord(fio="А А А", profession="П")],
        )
        svc.save(
            fio="А А А",
            topic="t",
            date="01.01.2026",
            grade="удовлетворительно",
            content="",
            export_meta_json=meta,
        )
        n = svc.clear(PROTOCOL_JOURNAL_KIND_OT)
        self.assertGreaterEqual(n, 1)
        self.assertEqual(svc.list_all(PROTOCOL_JOURNAL_KIND_OT), [])

    def test_list_display_creates_schema_if_settings_only_db(self) -> None:
        """Как в Qt: SettingsService создаёт protocols.db без таблицы protocols."""
        import sqlite3

        from ui_pyside6.app.services.journal_service import JournalService
        from ui_pyside6.app.services.settings_service import SettingsService

        bare = Path(self._tmp.name) / "bare_protocols.db"
        settings = SettingsService(bare)
        settings.set("ui_color_scheme", "nordic")
        with sqlite3.connect(bare) as conn:
            tables = {
                row[0]
                for row in conn.execute(
                    "SELECT name FROM sqlite_master WHERE type='table'"
                ).fetchall()
            }
        self.assertIn("app_settings", tables)
        self.assertNotIn("protocols", tables)

        rows = JournalService(bare).list_display()
        self.assertEqual(rows, [])
        with sqlite3.connect(bare) as conn:
            tables2 = {
                row[0]
                for row in conn.execute(
                    "SELECT name FROM sqlite_master WHERE type='table'"
                ).fetchall()
            }
        self.assertIn("protocols", tables2)


if __name__ == "__main__":
    unittest.main()
