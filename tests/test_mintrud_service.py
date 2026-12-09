# -*- coding: utf-8 -*-
"""MintrudService: выгрузка шаблона по выбранным id журнала без tkinter."""

from __future__ import annotations

import ast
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
from mintrud_export import mintrud_template_path  # noqa: E402
from protocol_db import init_protocols_db_file  # noqa: E402
from protocol_journal import PROTOCOL_JOURNAL_KIND_OT  # noqa: E402


class TestMintrudService(unittest.TestCase):
    def setUp(self) -> None:
        enable_sqlite_test_tracking()
        self._tmp = tempfile.TemporaryDirectory()
        self.db_path = Path(self._tmp.name) / "protocols.db"
        init_protocols_db_file(self.db_path)

    def tearDown(self) -> None:
        close_tracked_sqlite_connections()
        self._tmp.cleanup()

    def test_module_has_no_tkinter_import(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "services" / "mintrud_service.py").read_text(
            encoding="utf-8"
        )
        tree = ast.parse(src)
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    self.assertFalse(
                        alias.name == "tkinter" or alias.name.startswith("tkinter."),
                    )
            if isinstance(node, ast.ImportFrom) and node.module:
                self.assertFalse(
                    node.module == "tkinter" or node.module.startswith("tkinter."),
                )

    def _seed_two_rows(self):
        from ui_pyside6.app.services.journal_service import JournalService

        journal = JournalService(self.db_path)
        meta_a = journal.build_export_meta(
            ["B"],
            ["Базовая"],
            protocol_no_formatted="1-01-2026",
            persons_raw=[EmployeeRecord(fio="Иванов Иван Иванович", profession="Слесарь")],
            face_sheet_profession="Слесарь",
        )
        meta_b = journal.build_export_meta(
            ["B"],
            ["Базовая"],
            protocol_no_formatted="2-01-2026",
            persons_raw=[EmployeeRecord(fio="Петров Пётр Петрович", profession="Электрик")],
            face_sheet_profession="Электрик",
        )
        id_a = journal.save(
            fio="Иванов Иван Иванович",
            topic="Базовая",
            date="15.01.2026",
            grade="удовлетворительно",
            content="ПРОТОКОЛ № 1-01-2026",
            export_meta_json=meta_a,
            protocol_kind=PROTOCOL_JOURNAL_KIND_OT,
        )
        id_b = journal.save(
            fio="Петров Пётр Петрович",
            topic="Базовая",
            date="16.01.2026",
            grade="удовлетворительно",
            content="ПРОТОКОЛ № 2-01-2026",
            export_meta_json=meta_b,
            protocol_kind=PROTOCOL_JOURNAL_KIND_OT,
        )
        return id_a, id_b

    def test_records_by_ids_preserves_selection(self) -> None:
        from ui_pyside6.app.services.mintrud_service import MintrudService

        id_a, id_b = self._seed_two_rows()
        svc = MintrudService(db_path=self.db_path)
        chosen = svc.records_by_ids([id_b, id_a])
        self.assertEqual(len(chosen), 2)
        self.assertEqual(int(chosen[0]["id"]), id_b)
        self.assertEqual(int(chosen[1]["id"]), id_a)

    def test_records_by_ids_empty_raises(self) -> None:
        from ui_pyside6.app.services.mintrud_service import MintrudService, MintrudServiceError

        svc = MintrudService(db_path=self.db_path)
        with self.assertRaises(MintrudServiceError):
            svc.records_by_ids([])

    def test_export_selected_ids_writes_xlsx_and_xml(self) -> None:
        from ui_pyside6.app.services.mintrud_service import MintrudService

        tpl = mintrud_template_path()
        if tpl is None or not Path(tpl).is_file():
            self.skipTest("нет шаблона Минтруда в комплекте")

        id_a, _id_b = self._seed_two_rows()
        svc = MintrudService(db_path=self.db_path)
        out = Path(self._tmp.name) / "mintrud_out.xlsx"
        result = svc.export_selected(
            out,
            [id_a],
            inn_employer="7707083893",
            employer_name="ООО Тест",
            template_path=Path(tpl),
        )
        self.assertTrue(result.xlsx_path.is_file())
        self.assertEqual(result.xlsx_path.suffix.lower(), ".xlsx")
        self.assertTrue(result.xml_path.is_file())
        self.assertEqual(result.journal_records_used, 1)
        self.assertGreaterEqual(result.data_rows_count, 1)
        self.assertGreater(result.xlsx_path.stat().st_size, 1000)


if __name__ == "__main__":
    unittest.main()
