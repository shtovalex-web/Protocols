# -*- coding: utf-8 -*-
"""Выгрузка Минтруда: СНИЛС из Data_base, ID программы с листа V Programs_base."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestMintrudExportSources(unittest.TestCase):
    def test_qt_dialog_passes_data_base_and_programs_base(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "windows" / "mintrud_dialog.py"
        ).read_text(encoding="utf-8")
        self.assertIn("employees_excel_path", src)
        self.assertIn("programs_excel_path", src)

    def test_build_rows_snils_from_employees_id_from_v(self) -> None:
        from employees_io import EmployeeRecord, write_template_data_base_workbook
        from mintrud_export import build_export_rows
        from openpyxl import Workbook
        from protocol_db import init_protocols_db_file
        from protocol_journal import PROTOCOL_JOURNAL_KIND_OT
        from ui_pyside6.app.services.journal_service import JournalService

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db = root / "protocols.db"
            init_protocols_db_file(db)

            emp_path = root / "Data_base.xlsx"
            write_template_data_base_workbook(emp_path)
            from openpyxl import load_workbook

            wb = load_workbook(emp_path)
            ws = wb["rabotnik"]
            ws.append(
                [1, "", "Иванов Иван Иванович", "Цех", "Слесарь", "112-233-445 95"]
            )
            wb.save(emp_path)
            wb.close()

            prog_path = root / "Programs_base.xlsx"
            pwb = Workbook()
            # Только V + V_PROF (листа B нет): название «Б» — столбец B листа V по 2464
            ws_v = pwb.active
            ws_v.title = "V"
            ws_v.append(
                [
                    "ID программы в Гос. Реестре",
                    "Наименование По постановлению 2464",
                    "Наименование программ организации",
                    "Часы программы",
                ]
            )
            ws_v.append([42, "Базовая программа охраны труда", "", 16])
            ws_vp = pwb.create_sheet("V_PROF")
            ws_vp.append(
                ["Профессия", "1 программа по ПП", "2 программа по СИЗ", "42 программа Б"]
            )
            ws_vp.append(
                ["Слесарь", "ПП", "СИЗ", "Базовая программа охраны труда"]
            )
            pwb.save(prog_path)
            pwb.close()

            journal = JournalService(db)
            meta = journal.build_export_meta(
                ["B"],
                ["Базовая программа охраны труда"],
                protocol_no_formatted="1-26.11.2026",
                persons_raw=[
                    EmployeeRecord(fio="Иванов Иван Иванович", profession="Слесарь")
                ],
            )
            journal.save(
                fio="Иванов Иван Иванович",
                topic="Базовая программа охраны труда",
                date="26.11.2026",
                grade="удовлетворительно",
                content="ПРОТОКОЛ",
                export_meta_json=meta,
                protocol_kind=PROTOCOL_JOURNAL_KIND_OT,
            )
            rows = journal.list_display()
            built = build_export_rows(
                rows,
                employees_excel_path=emp_path,
                programs_excel_path=prog_path,
            )
        self.assertGreaterEqual(len(built), 1)
        row = built[0]
        self.assertIn("112", (row.get("snils") or "").replace(" ", ""))
        self.assertEqual(str(row.get("registry_program_id") or "").strip(), "42")


if __name__ == "__main__":
    unittest.main()
