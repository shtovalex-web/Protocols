# -*- coding: utf-8 -*-
"""Паритет Ctrl+F: фокус в поле поиска сотрудников (Qt)."""

from __future__ import annotations

import os
import unittest

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtShortcutCtrlF(unittest.TestCase):
    def test_main_window_source_binds_ctrl_f(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py").read_text(
            encoding="utf-8"
        )
        self.assertIn("_focus_employee_search", src)
        self.assertIn("shortcut_focus_employee_search", src)
        self.assertTrue(
            "Ctrl+F" in src or "StandardKey.Find" in src or "QKeySequence.Find" in src,
            "ожидалась привязка Ctrl+F / StandardKey.Find",
        )

    def test_ctrl_f_focuses_employee_search(self) -> None:
        try:
            from PySide6.QtCore import Qt
            from PySide6.QtGui import QKeySequence, QShortcut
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
                EmployeeRecord(fio="Тестов Тест Тестович", profession="Инженер"),
            ],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        win = MainWindow(controller=ctrl)
        win.show()
        app.processEvents()
        win.employee_panel.filter_edit.setText("инж")
        # Сбросить фокус с поля поиска, чтобы проверить Ctrl+F
        win.protocol_no_edit.setFocus()
        app.processEvents()

        find_seq = QKeySequence(QKeySequence.StandardKey.Find)
        shortcuts = [
            s
            for s in win.findChildren(QShortcut)
            if s.objectName() == "shortcut_focus_employee_search"
            or s.key().matches(find_seq) == QKeySequence.SequenceMatch.ExactMatch
            or "Ctrl+F" in s.key().toString().replace(" ", "")
        ]
        self.assertTrue(shortcuts, "ожидался QShortcut на Ctrl+F")

        shortcuts[0].activated.emit()
        app.processEvents()
        focused = app.focusWidget()
        self.assertIs(
            focused,
            win.employee_panel.filter_edit,
            f"ожидался фокус на поиске, сейчас: {focused!r}",
        )
        selected = win.employee_panel.filter_edit.selectedText()
        self.assertEqual(selected, "инж")

        win.close()
        self.assertIsNotNone(app)


if __name__ == "__main__":
    unittest.main()
