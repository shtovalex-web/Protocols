# -*- coding: utf-8 -*-
"""Паритет «Тип проверки знаний»: Combobox плановая/внеплановая (не константа)."""

from __future__ import annotations

import os
import unittest

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtCheckType(unittest.TestCase):
    def test_main_window_has_check_type_combo(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py").read_text(
            encoding="utf-8"
        )
        self.assertIn("check_type_combo", src)
        self.assertIn("Проверка знаний", src)
        self.assertIn("CHECK_TYPE_OPTIONS", src)

    def test_controller_check_type_defaults_and_request(self) -> None:
        from employees_io import EmployeeRecord
        from ui_pyside6.app.mvp_controller import (
            CHECK_TYPE_OPTIONS,
            ProtocolMvpController,
        )
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService

        self.assertEqual(CHECK_TYPE_OPTIONS, ("плановая", "внеплановая"))

        ctrl = ProtocolMvpController(
            employees=[EmployeeRecord(fio="Иванов Иван", profession="Слесарь")],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        self.assertEqual(ctrl.check_type, "плановая")
        ctrl.select_employees(ctrl.employees)
        ctrl.set_program_keys(["B"])
        ctrl.set_date("01.01.2026")
        ctrl.set_check_type("внеплановая")
        self.assertEqual(ctrl.check_type, "внеплановая")
        req = ctrl._make_request()
        self.assertEqual(req.check_type, "внеплановая")

    def test_combo_syncs_to_controller(self) -> None:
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
            employees=[EmployeeRecord(fio="Петров Пётр", profession="Токарь")],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        win = MainWindow(controller=ctrl)
        self.assertEqual(win.check_type_combo.count(), 2)
        self.assertEqual(win.check_type_combo.itemText(0), "плановая")
        self.assertEqual(win.check_type_combo.itemText(1), "внеплановая")

        win.check_type_combo.setCurrentText("внеплановая")
        win._apply_form_to_controller()
        self.assertEqual(ctrl.check_type, "внеплановая")

        win.close()
        self.assertIsNotNone(app)


if __name__ == "__main__":
    unittest.main()
