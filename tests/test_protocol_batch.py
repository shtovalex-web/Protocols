# -*- coding: utf-8 -*-
"""Партия «по одному»: ODT (+ опц. журнал) на каждого выбранного."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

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

import protocol_paths  # noqa: E402
from employees_io import EmployeeRecord  # noqa: E402
from protocol_db import init_protocols_db_file  # noqa: E402


class TestProtocolBatch(unittest.TestCase):
    def setUp(self) -> None:
        enable_sqlite_test_tracking()
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)
        self.db_path = self.root / "protocols.db"
        init_protocols_db_file(self.db_path)
        self.out_dir = self.root / "out"
        self.out_dir.mkdir()
        # не трогать корневой last_protocol_no.json
        state = self.root / "last_protocol_no.json"
        self._path_patch = patch.object(
            protocol_paths, "last_protocol_no_state_path", return_value=state
        )
        self._path_patch.start()

    def tearDown(self) -> None:
        self._path_patch.stop()
        close_tracked_sqlite_connections()
        self._tmp.cleanup()

    def test_batch_writes_one_odt_per_employee_and_journal(self) -> None:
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
        ctrl.select_employees(persons)
        ctrl.set_protocol_no("10")
        ctrl.set_date("15.06.2026")
        ctrl.set_program_keys(["B"])
        ctrl.set_grade("удовлетворительно")

        result = ctrl.run_batch_to_folder(self.out_dir, allow_overwrite=True)
        self.assertEqual(result.ok_count, 2)
        self.assertEqual(len(result.items), 2)
        for item in result.items:
            self.assertIsNone(item.error)
            assert item.odt_path is not None
            self.assertTrue(item.odt_path.is_file())
            self.assertEqual(item.odt_path.suffix.lower(), ".odt")
            self.assertIsNotNone(item.journal_id)
        self.assertEqual(len(list(self.out_dir.glob("*.odt"))), 2)
        rows = ctrl.journal_service.list_display()
        self.assertEqual(len(rows), 2)

    def test_batch_requires_selection(self) -> None:
        from ui_pyside6.app.mvp_controller import (
            ProtocolMvpController,
            ProtocolMvpError,
        )
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService

        ctrl = ProtocolMvpController(
            employees=[EmployeeRecord(fio="А", profession="Б")],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        ctrl.set_program_keys(["B"])
        ctrl.set_date("01.01.2026")
        with self.assertRaises(ProtocolMvpError):
            ctrl.run_batch_to_folder(self.out_dir)

    def test_main_window_has_batch_action(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py").read_text(
            encoding="utf-8"
        )
        self.assertIn("По одному", src)
        self.assertIn("run_batch_to_folder", src)


if __name__ == "__main__":
    unittest.main()
