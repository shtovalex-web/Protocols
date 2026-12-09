# -*- coding: utf-8 -*-
"""Каркас Qt MVP: файлы окна/темы и offscreen-smoke главного окна."""

from __future__ import annotations

import os
import unittest
from pathlib import Path

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtMvpShell(unittest.TestCase):
    def test_theme_qss_exists(self) -> None:
        styles = ROOT / "ui_pyside6" / "app" / "styles"
        nordic = styles / "theme_nordic.qss"
        self.assertTrue(nordic.is_file(), "нужен theme_nordic.qss")
        text = nordic.read_text(encoding="utf-8")
        self.assertIn("#ECEFF4", text)
        self.assertIn("QPushButton#primaryButton", text)
        self.assertIn("QPushButton#dangerButton", text)
        grafik = styles / "theme_grafik.qss"
        if grafik.is_file():
            self.assertIn("#1565C0", grafik.read_text(encoding="utf-8"))

    def test_main_window_module_layout(self) -> None:
        path = ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py"
        self.assertTrue(path.is_file())
        src = path.read_text(encoding="utf-8")
        self.assertIn("class MainWindow", src)
        self.assertIn("ProtocolMvpController", src)
        self.assertIn("Сформировать", src)

    def test_main_window_offscreen_smoke(self) -> None:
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
                EmployeeRecord(fio="Тестов Тест Тестович", profession="Инженер"),
            ],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        win = MainWindow(controller=ctrl)
        self.assertEqual(win.employee_list_count(), 1)
        win.set_filter_text("тест")
        self.assertEqual(win.employee_list_count(), 1)
        win.close()
        self.assertIsNotNone(app)


if __name__ == "__main__":
    unittest.main()
