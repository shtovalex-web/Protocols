# -*- coding: utf-8 -*-
"""Паритет: кнопка «В архив…» у списка сотрудников на главном окне."""

from __future__ import annotations

import os
import unittest
from unittest.mock import patch

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtArchiveButton(unittest.TestCase):
    def test_main_window_has_archive_buttons_near_list(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py").read_text(
            encoding="utf-8"
        )
        self.assertIn('btn_archive_selected', src)
        self.assertIn('В архив…', src)
        self.assertIn("_archive_selected_employees", src)
        # Ряд у списка, как в tk
        self.assertIn("Добавить…", src)
        self.assertIn("Архив…", src)

    def test_archive_button_calls_handler(self) -> None:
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
        emp = EmployeeRecord(
            fio="Тестов Архив Архивович",
            profession="Слесарь",
            subdivision="Цех",
        )
        ctrl = ProtocolMvpController(
            employees=[emp],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        win = MainWindow(controller=ctrl)
        self.assertIsNotNone(win.btn_archive_selected)
        self.assertEqual(win.btn_archive_selected.text(), "В архив…")

        # Выбрать сотрудника в списке (не заголовок)
        for i in range(win.employee_panel.list_widget.count()):
            item = win.employee_panel.list_widget.item(i)
            if item is not None and not win.employee_panel.is_header_item(item):
                item.setSelected(True)
                break

        with patch.object(win, "_archive_selected_employees") as mocked:
            win.btn_archive_selected.click()
            mocked.assert_called_once()

        win.close()
        self.assertIsNotNone(app)

    def test_archive_handler_requires_selection(self) -> None:
        try:
            from PySide6.QtWidgets import QApplication, QMessageBox
        except ImportError:
            self.skipTest("PySide6 не установлен")

        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from employees_io import EmployeeRecord
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService
        from ui_pyside6.app.windows.main_window import MainWindow

        app = QApplication.instance() or QApplication([])
        ctrl = ProtocolMvpController(
            employees=[EmployeeRecord(fio="X", profession="Y")],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        win = MainWindow(controller=ctrl)
        win.employee_panel.list_widget.clearSelection()

        with patch.object(QMessageBox, "information", return_value=QMessageBox.Ok) as info:
            win._archive_selected_employees()
            info.assert_called_once()
            self.assertIn("Выберите", info.call_args[0][2])

        win.close()
        self.assertIsNotNone(app)


if __name__ == "__main__":
    unittest.main()
