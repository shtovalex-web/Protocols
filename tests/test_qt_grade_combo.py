# -*- coding: utf-8 -*-
"""Паритет «Оценка»: Combobox readonly (удовлетворительно / неудовлетворительно)."""

from __future__ import annotations

import os
import unittest

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtGradeCombo(unittest.TestCase):
    def test_main_window_has_grade_combo_not_line_edit(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py").read_text(
            encoding="utf-8"
        )
        self.assertIn("grade_combo", src)
        self.assertIn("GRADE_OPTIONS", src)
        self.assertNotIn("grade_edit", src)

    def test_grade_options_match_tk(self) -> None:
        from ui_pyside6.app.mvp_controller import GRADE_OPTIONS

        self.assertEqual(
            GRADE_OPTIONS,
            ("удовлетворительно", "неудовлетворительно"),
        )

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
            employees=[EmployeeRecord(fio="Сидоров Сидор", profession="Маляр")],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        win = MainWindow(controller=ctrl)
        self.assertEqual(win.grade_combo.count(), 2)
        self.assertEqual(win.grade_combo.itemText(0), "удовлетворительно")
        self.assertFalse(win.grade_combo.isEditable())

        win.grade_combo.setCurrentText("неудовлетворительно")
        win._apply_form_to_controller()
        self.assertEqual(ctrl.grade, "неудовлетворительно")

        win.close()
        self.assertIsNotNone(app)


if __name__ == "__main__":
    unittest.main()
