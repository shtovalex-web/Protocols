# -*- coding: utf-8 -*-
"""ProtocolMvpController: вертикальный срез без виджетов."""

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


class TestProtocolMvpController(unittest.TestCase):
    def setUp(self) -> None:
        enable_sqlite_test_tracking()
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)
        self.db_path = self.root / "protocols.db"
        init_protocols_db_file(self.db_path)
        self.out_dir = self.root / "out"
        self.out_dir.mkdir()

    def tearDown(self) -> None:
        close_tracked_sqlite_connections()
        self._tmp.cleanup()

    def test_module_has_no_tkinter_import(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "mvp_controller.py"
        ).read_text(encoding="utf-8")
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

    def test_filter_select_preview_save_journal(self) -> None:
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.journal_service import JournalService
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService

        persons = [
            EmployeeRecord(fio="Иванов Иван Иванович", profession="Слесарь"),
            EmployeeRecord(fio="Петров Пётр Петрович", profession="Электрик"),
        ]
        ctrl = ProtocolMvpController(
            employees=persons,
            build_service=ProtocolBuildService.from_forms_catalog(),
            journal_service=JournalService(self.db_path),
        )
        ctrl.set_filter("петров")
        filtered = ctrl.filtered_employees()
        self.assertEqual(len(filtered), 1)
        self.assertIn("Петров", filtered[0].fio)

        ctrl.clear_filter()
        ctrl.select_employees([persons[0]])
        ctrl.set_protocol_no("7")
        ctrl.set_date("15.06.2026")
        ctrl.set_program_keys(["B"])
        ctrl.set_grade("удовлетворительно")

        preview = ctrl.build_preview()
        self.assertIn("Иванов", preview)
        self.assertTrue(ctrl.last_preview_text)

        out = self.out_dir / "protocol.odt"
        saved = ctrl.save_odt(out)
        self.assertTrue(saved.is_file())
        self.assertEqual(saved.suffix.lower(), ".odt")
        self.assertGreater(saved.stat().st_size, 500)

        jid = ctrl.save_journal()
        self.assertIsInstance(jid, int)
        self.assertGreater(jid, 0)
        rows = ctrl.journal_service.list_display()
        self.assertEqual(len(rows), 1)
        self.assertIn("Иванов", rows[0]["fio"])

    def test_build_preview_requires_selection_and_programs(self) -> None:
        from ui_pyside6.app.mvp_controller import (
            ProtocolMvpController,
            ProtocolMvpError,
        )
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService

        ctrl = ProtocolMvpController(
            employees=[EmployeeRecord(fio="Сидоров", profession="Токарь")],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        with self.assertRaises(ProtocolMvpError):
            ctrl.build_preview()
        ctrl.select_employees(ctrl.employees)
        with self.assertRaises(ProtocolMvpError):
            ctrl.build_preview()

    def test_loads_and_persists_last_protocol_no(self) -> None:
        """Как в tk: номер из last_protocol_no.json и запись после изменения."""
        from unittest.mock import patch

        import protocol_paths
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService

        state = self.root / "last_protocol_no.json"
        with patch.object(
            protocol_paths, "last_protocol_no_state_path", return_value=state
        ):
            protocol_paths.save_last_protocol_no("42")
            ctrl = ProtocolMvpController(
                employees=[EmployeeRecord(fio="Сидоров", profession="Токарь")],
                build_service=ProtocolBuildService.from_forms_catalog(),
            )
            self.assertEqual(ctrl.protocol_no, "42")
            ctrl.set_protocol_no("99")
            ctrl.persist_protocol_no()
            self.assertEqual(protocol_paths.load_last_protocol_no(), "99")
            self.assertTrue(state.is_file())


if __name__ == "__main__":
    unittest.main()
