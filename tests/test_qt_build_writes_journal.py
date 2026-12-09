# -*- coding: utf-8 -*-
"""После «Сформировать» протокол должен попадать в журнал (как в tk)."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

try:
    from _bootstrap import setup_main_project_paths
except ImportError:
    from tests._bootstrap import setup_main_project_paths

setup_main_project_paths()


class TestQtBuildWritesJournal(unittest.TestCase):
    def test_save_journal_uses_tech_kind_and_all_fio(self) -> None:
        from employees_io import EmployeeRecord
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.journal_service import JournalService
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService

        from protocol_db import init_protocols_db_file

        with tempfile.TemporaryDirectory() as tmp:
            db = Path(tmp) / "protocols.db"
            init_protocols_db_file(db)
            persons = [
                EmployeeRecord(fio="Иванов И.И.", profession="Слесарь"),
                EmployeeRecord(fio="Петров П.П.", profession="Токарь"),
            ]
            ctrl = ProtocolMvpController(
                employees=persons,
                build_service=ProtocolBuildService.from_forms_catalog(),
                journal_service=JournalService(db),
            )
            ctrl.select_employees(persons)
            ctrl.set_protocol_no("3")
            ctrl.set_date("25.11.2026")
            ctrl.set_program_keys(["B"])
            ctrl.build_preview()
            jid = ctrl.save_journal()
            self.assertGreater(jid, 0)
            rows = ctrl.journal_service.list_display()
            self.assertEqual(len(rows), 1)
            self.assertIn("Иванов", rows[0]["fio"])
            self.assertIn("Петров", rows[0]["fio"])

    def test_main_window_build_calls_save_journal(self) -> None:
        from pathlib import Path

        root = Path(__file__).resolve().parents[1]
        src = (
            root / "ui_pyside6" / "app" / "windows" / "main_window.py"
        ).read_text(encoding="utf-8")
        # В _on_build после успешного формирования — запись в журнал
        self.assertIn("def _on_build", src)
        build_block = src.split("def _on_build", 1)[1].split("def _on_", 1)[0]
        self.assertIn("save_journal", build_block)


class TestBackupBeforeEditFolder(unittest.TestCase):
    def test_backups_go_to_before_edit_subdir_keep_three(self) -> None:
        from employees_io import _backup_workbook_before_edit

        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            path = folder / "Data_base.xlsx"
            path.write_text("v0", encoding="utf-8")
            # старые копии рядом с файлом — должны убраться в папку
            legacy = folder / "Data_base_before_edit.xlsx"
            legacy.write_text("legacy", encoding="utf-8")
            for i in range(4):
                path.write_text(f"v{i + 1}", encoding="utf-8")
                _backup_workbook_before_edit(path, keep=3)

            backup_dir = folder / "before_edit"
            self.assertTrue(backup_dir.is_dir())
            primary = backup_dir / "Data_base_before_edit.xlsx"
            b1 = backup_dir / "Data_base_before_edit.1.xlsx"
            b2 = backup_dir / "Data_base_before_edit.2.xlsx"
            self.assertTrue(primary.is_file())
            self.assertTrue(b1.is_file())
            self.assertTrue(b2.is_file())
            self.assertFalse((backup_dir / "Data_base_before_edit.3.xlsx").exists())
            self.assertFalse(legacy.exists())
            self.assertEqual(primary.read_text(encoding="utf-8"), "v4")
            # в каталоге с книгой не должно остаться before_edit*
            leftovers = list(folder.glob("Data_base_before_edit*"))
            self.assertEqual(leftovers, [])


class TestVProfDialogExpandsFio(unittest.TestCase):
    def test_expand_selected_adds_sibling_professions(self) -> None:
        from employees_io import EmployeeRecord
        from v_prof_combinations_core import (
            expand_records_with_fio_professions,
            needs_combinations_dialog,
        )

        all_emps = [
            EmployeeRecord(fio="Сидоров С.С.", profession="Оператор"),
            EmployeeRecord(fio="Сидоров С.С.", profession="Монтер"),
            EmployeeRecord(fio="Другой", profession="Токарь"),
        ]
        selected = [all_emps[0]]
        self.assertFalse(needs_combinations_dialog(selected))
        expanded = expand_records_with_fio_professions(selected, all_emps)
        self.assertTrue(needs_combinations_dialog(expanded))
        self.assertEqual(len(expanded), 2)


if __name__ == "__main__":
    unittest.main()
