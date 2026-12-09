# -*- coding: utf-8 -*-
"""Кнопка «Обновить базы» на главном окне (паритет с tk + F5)."""

from __future__ import annotations

import os
import unittest
from unittest.mock import patch

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtRefreshBasesButton(unittest.TestCase):
    def test_main_window_has_refresh_bases_button(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py").read_text(
            encoding="utf-8"
        )
        self.assertIn("btn_refresh_bases", src)
        self.assertIn("Обновить базы", src)
        self.assertIn("_refresh_data_bases", src)

    def test_refresh_button_calls_handler(self) -> None:
        try:
            from PySide6.QtWidgets import QApplication, QPushButton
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
        btn = getattr(win, "btn_refresh_bases", None)
        self.assertIsNotNone(btn)
        self.assertIsInstance(btn, QPushButton)
        self.assertIn("баз", (btn.text() or "").lower())

        with patch.object(win, "_refresh_data_bases") as mocked:
            btn.click()
            mocked.assert_called_once()

        win.close()
        self.assertIsNotNone(app)


if __name__ == "__main__":
    unittest.main()
