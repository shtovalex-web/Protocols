# -*- coding: utf-8 -*-
"""Имя файла протокола Qt: № + фамилия И.О. + дата, папка Protokol/."""

from __future__ import annotations

import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtProtocolSaveName(unittest.TestCase):
    def test_suggested_name_has_number_fio_date_in_protokol(self) -> None:
        try:
            from PySide6.QtWidgets import QApplication
        except ImportError:
            self.skipTest("PySide6 не установлен")

        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from employees_io import EmployeeRecord
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService
        from ui_pyside6.app.windows.main_window import MainWindow

        app = QApplication.instance() or QApplication([])
        ctrl = ProtocolMvpController(
            employees=[
                EmployeeRecord(fio="Иванов Иван Петрович", profession="Слесарь"),
            ],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        ctrl.select_employees(ctrl.employees)
        ctrl.set_protocol_no("42")
        ctrl.set_date("25.11.2026")

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            with patch(
                "ui_pyside6.app.windows.main_window.protocols_output_dir",
                return_value=root / "Protokol",
            ):
                (root / "Protokol").mkdir()
                win = MainWindow(controller=ctrl)
                # панель сотрудников при старте может сбросить выбор контроллера
                ctrl.select_employees(ctrl.employees)
                suggested = Path(win._suggested_protocol_path(".odt"))
                win.close()

        self.assertEqual(suggested.parent.name, "Protokol")
        name = suggested.name
        self.assertIn("42", name)
        self.assertIn("25.11.2026", name)
        self.assertIn("Иванов", name)
        self.assertRegex(name, r"И\.П\.")
        self.assertTrue(name.endswith(".odt"))
        _ = app

    def test_main_window_source_uses_fio_helper(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py"
        ).read_text(encoding="utf-8")
        self.assertIn("format_fio_filename_surname_initials", src)
        self.assertIn("person_suffix", src)


if __name__ == "__main__":
    unittest.main()
