# -*- coding: utf-8 -*-
"""Фаза 4: окна паритета Qt (меню + диалоги)."""

from __future__ import annotations

import os
import tempfile
import unittest
from pathlib import Path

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

from employees_io import EmployeeRecord  # noqa: E402
from protocol_db import init_protocols_db_file  # noqa: E402


class TestQtPhase4Windows(unittest.TestCase):
    def setUp(self) -> None:
        enable_sqlite_test_tracking()
        self._tmp = tempfile.TemporaryDirectory()
        self.db_path = Path(self._tmp.name) / "protocols.db"
        init_protocols_db_file(self.db_path)

    def tearDown(self) -> None:
        close_tracked_sqlite_connections()
        self._tmp.cleanup()

    def test_dialog_modules_exist(self) -> None:
        base = ROOT / "ui_pyside6" / "app" / "windows"
        for name in (
            "settings_dialog.py",
            "journal_dialog.py",
            "commission_dialog.py",
            "mintrud_dialog.py",
            "about_dialog.py",
            "archive_dialog.py",
        ):
            self.assertTrue((base / name).is_file(), msg=name)

    def test_main_window_has_parity_menu(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py").read_text(
            encoding="utf-8"
        )
        for needle in (
            "Администрирование",
            "Минтруд",
            "Справка",
            "Журнал",
            "Приказ и комиссия",
            "Настройки",
            "О программе",
        ):
            self.assertIn(needle, src)

    def test_settings_and_journal_dialogs_offscreen(self) -> None:
        try:
            from PySide6.QtWidgets import QApplication
        except ImportError:
            self.skipTest("PySide6 не установлен")

        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.journal_service import JournalService
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService
        from ui_pyside6.app.services.settings_service import SettingsService
        from ui_pyside6.app.windows.about_dialog import AboutDialog
        from ui_pyside6.app.windows.commission_dialog import CommissionDialog
        from ui_pyside6.app.windows.journal_dialog import JournalDialog
        from ui_pyside6.app.windows.main_window import MainWindow
        from ui_pyside6.app.windows.mintrud_dialog import MintrudDialog
        from ui_pyside6.app.windows.settings_dialog import SettingsDialog

        app = QApplication.instance() or QApplication([])
        settings = SettingsService(self.db_path)
        settings.set_ui_color_scheme("nordic")

        dlg = SettingsDialog(settings_service=settings)
        self.assertEqual(dlg.scheme_id(), "nordic")
        dlg.close()

        journal = JournalService(self.db_path)
        jdlg = JournalDialog(journal_service=journal)
        self.assertEqual(jdlg.row_count(), 0)
        jdlg.close()

        cdlg = CommissionDialog(
            get_excel_path=lambda: Path("."),
            settings_service=settings,
        )
        cdlg.close()

        mdlg = MintrudDialog(db_path=self.db_path)
        mdlg.close()

        adlg = AboutDialog()
        adlg.close()

        ctrl = ProtocolMvpController(
            employees=[EmployeeRecord(fio="А А А", profession="Инженер")],
            build_service=ProtocolBuildService.from_forms_catalog(),
            journal_service=journal,
        )
        win = MainWindow(controller=ctrl, settings_service=settings)
        self.assertIsNotNone(win.menuBar())
        self.assertTrue(len(win.menuBar().actions()) >= 3)
        win.close()
        self.assertIsNotNone(app)


if __name__ == "__main__":
    unittest.main()
