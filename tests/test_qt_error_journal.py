# -*- coding: utf-8 -*-
"""Qt: запись в protocol_errors_journal.txt при ошибках UI."""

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


class TestQtErrorJournal(unittest.TestCase):
    def test_append_error_journal_writes_sanitized_block(self) -> None:
        from protocol_errors import append_error_journal

        with tempfile.TemporaryDirectory() as tmp:
            log = Path(tmp) / "protocol_errors_journal.txt"
            with patch(
                "protocol_errors.application_error_log_path",
                return_value=log,
            ):
                append_error_journal(
                    "Тест",
                    "Сбой\nСотрудник: Иванов Иван\nСНИЛС 111-222-333 44",
                    traceback_text="Traceback: line 1",
                )
            text = log.read_text(encoding="utf-8")
        self.assertIn("Тест", text)
        self.assertIn("Сбой", text)
        self.assertIn("[СНИЛС]", text)
        self.assertIn("[обезличено]", text)
        self.assertNotIn("Иванов", text)
        self.assertIn("Traceback: line 1", text)

    def test_install_app_error_logging_without_tk_hooks_excepthook(self) -> None:
        import sys

        from protocol_errors import install_app_error_logging

        prev = sys.excepthook
        try:
            install_app_error_logging(hook_tk_messagebox=False)
            self.assertIsNot(sys.excepthook, prev)
        finally:
            sys.excepthook = prev

    def test_main_window_show_error_writes_journal(self) -> None:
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
            employees=[EmployeeRecord(fio="Тест Т.Т.", profession="Инженер")],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        with patch.object(QMessageBox, "warning", return_value=None):
            with patch(
                "ui_pyside6.app.windows.main_window.append_error_journal"
            ) as journal:
                win = MainWindow(controller=ctrl)
                try:
                    raise RuntimeError("контрольная ошибка Qt")
                except RuntimeError as err:
                    win._show_error(err)
                win.close()
        journal.assert_called_once()
        args, kwargs = journal.call_args
        self.assertEqual(args[0], "ProtocolOOT")
        self.assertIn("контрольная ошибка Qt", args[1])
        self.assertTrue((kwargs.get("traceback_text") or "").strip())
        _ = app

    def test_main_mentions_error_journal_install(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "__main__.py").read_text(encoding="utf-8")
        self.assertIn("install_app_error_logging", src)
        self.assertIn("append_error_journal", src)


if __name__ == "__main__":
    unittest.main()
