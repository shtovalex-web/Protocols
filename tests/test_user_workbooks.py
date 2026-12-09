# -*- coding: utf-8 -*-
"""Выгрузка Data_base / Programs_base рядом с exe и в forms_qt."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestUserWorkbooks(unittest.TestCase):
    def test_export_employees_copies_beside_exe_and_forms_qt(self) -> None:
        from openpyxl import Workbook

        from ui_pyside6.app.services import user_workbooks as uw

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            src = root / "src" / "Data_base.xlsx"
            src.parent.mkdir(parents=True)
            wb = Workbook()
            ws = wb.active
            ws.title = "rabotnik"
            ws.append(["№", "Таб", "ФИО", "Подр", "Должн", "СНИЛС"])
            ws.append([1, 1, "Иванов И.И.", "Цех", "Слесарь", ""])
            wb.save(src)
            wb.close()

            exe_dir = root / "exe"
            exe_dir.mkdir()
            forms = root / "forms_qt" / "0.2.0-mvp"
            forms.mkdir(parents=True)

            with (
                patch.object(uw, "application_user_dir", return_value=exe_dir),
                patch.object(uw, "_forms_qt_dir", return_value=forms),
            ):
                result = uw.export_employees_workbook(src)

            self.assertTrue(result.beside_exe.is_file())
            self.assertEqual(result.beside_exe.parent, exe_dir)
            self.assertEqual(result.beside_exe.name, "Data_base.xlsx")
            self.assertIsNotNone(result.forms_qt_copy)
            assert result.forms_qt_copy is not None
            self.assertTrue(result.forms_qt_copy.is_file())
            self.assertEqual(result.forms_qt_copy.parent, forms)

    def test_bind_settings_to_beside_exe(self) -> None:
        from ui_pyside6.app.services import user_workbooks as uw
        from ui_pyside6.app.services.settings_service import SettingsService
        from protocol_db import init_protocols_db_file

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db = root / "protocols.db"
            init_protocols_db_file(db)
            settings = SettingsService(db)
            exe_dir = root / "app"
            exe_dir.mkdir()
            emp = exe_dir / "Data_base.xlsx"
            prog = exe_dir / "Programs_base.xlsx"
            emp.write_bytes(b"PK\x03\x04emp")
            prog.write_bytes(b"PK\x03\x04prog")
            with patch.object(uw, "application_user_dir", return_value=exe_dir):
                e, p = uw.bind_settings_to_beside_exe(settings)
            self.assertEqual(e, emp)
            self.assertEqual(p, prog)
            self.assertEqual(settings.get_employees_workbook_override(), str(emp))
            self.assertEqual(settings.get_programs_workbook_override(), str(prog))

    def test_settings_dialog_has_export_button(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "windows" / "settings_dialog.py"
        ).read_text(encoding="utf-8")
        self.assertIn("Выгрузить базу сотрудников", src)
        self.assertIn("export_employees_workbook", src)
        self.assertIn("Выгрузить справочник программ", src)
        self.assertIn("export_programs_workbook", src)


if __name__ == "__main__":
    unittest.main()
