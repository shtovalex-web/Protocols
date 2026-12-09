# -*- coding: utf-8 -*-
"""Паритет F5: обновить базы (сотрудники + программы) в главном окне Qt."""

from __future__ import annotations

import os
import unittest
from unittest.mock import patch

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtShortcutF5(unittest.TestCase):
    def test_main_window_source_binds_f5(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py").read_text(
            encoding="utf-8"
        )
        self.assertIn("QShortcut", src)
        self.assertIn("Key_F5", src)
        self.assertIn("_refresh_data_bases", src)
        self.assertIn("_bind_keyboard_shortcuts", src)

    def test_f5_shortcut_triggers_refresh(self) -> None:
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

        shortcuts = [
            s
            for s in win.findChildren(QShortcut)
            if s.key().matches(QKeySequence(Qt.Key.Key_F5))
            == QKeySequence.SequenceMatch.ExactMatch
            or s.key().toString() in {"F5", "f5"}
        ]
        self.assertTrue(shortcuts, "ожидался QShortcut на F5")

        with patch.object(win, "_refresh_data_bases") as mocked:
            shortcuts[0].activated.emit()
            mocked.assert_called_once()

        win.close()
        self.assertIsNotNone(app)


if __name__ == "__main__":
    unittest.main()
