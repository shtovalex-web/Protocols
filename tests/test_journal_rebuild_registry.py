# -*- coding: utf-8 -*-
"""Пакетная подстановка номеров из реестра по записям журнала + сохранение ODT."""

from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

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
from protocol_journal import build_protocol_export_meta_json  # noqa: E402


def _write_registry(path: Path) -> None:
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(
        [
            "ФИО",
            "Номер в реестре",
            "Номер протокола",
            "Программа обучения",
            "Должность",
            "Дата проверки",
        ]
    )
    ws.append(
        [
            "Сидоров Сидор Сидорович",
            "777001",
            "3",
            "Программа обучения «Б»",
            "Слесарь",
            "20.11.2026",
        ]
    )
    wb.save(path)


class TestJournalRebuildRegistry(unittest.TestCase):
    def setUp(self) -> None:
        enable_sqlite_test_tracking()
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)
        self.db_path = self.root / "protocols.db"
        init_protocols_db_file(self.db_path)
        self.out_dir = self.root / "Protokol"
        self.out_dir.mkdir()
        self.reg_path = self.root / "registry.xlsx"
        _write_registry(self.reg_path)

    def tearDown(self) -> None:
        close_tracked_sqlite_connections()
        self._tmp.cleanup()

    def test_rebuild_selected_journal_saves_odt_and_updates_content(self) -> None:
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.journal_service import JournalService
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService
        from ui_pyside6.app.services.settings_service import SettingsService
        from ui_pyside6.app.services.trained_registry_service import (
            TrainedRegistryService,
        )

        emp = EmployeeRecord(fio="Сидоров Сидор Сидорович", profession="Слесарь")
        settings = SettingsService(self.db_path)
        journal = JournalService(self.db_path)
        reg = TrainedRegistryService(settings)
        reg.set_path(self.reg_path)
        meta = build_protocol_export_meta_json(
            ["B"],
            ["Программа обучения «Б»"],
            protocol_no_formatted="3-11-26",
            persons_raw=[emp],
            persons_row_source=[emp],
        )
        jid = journal.save(
            fio=emp.fio,
            topic="Программа обучения «Б»",
            date="20.11.2026",
            grade="удовлетворительно",
            content="старый текст без номера реестра",
            export_meta_json=meta,
            protocol_kind=JournalService.KIND_OT,
        )
        ctrl = ProtocolMvpController(
            employees=[emp],
            build_service=ProtocolBuildService.from_forms_catalog(),
            journal_service=journal,
            trained_registry_service=reg,
        )
        result = ctrl.rebuild_journal_ids_from_registry(
            [jid],
            out_dir=self.out_dir,
        )
        self.assertEqual(result.ok_count, 1)
        self.assertEqual(len(result.items), 1)
        item = result.items[0]
        self.assertIsNone(item.error)
        assert item.odt_path is not None
        self.assertTrue(item.odt_path.is_file())
        self.assertGreater(item.odt_path.stat().st_size, 500)
        rows = journal.list_display(JournalService.KIND_OT)
        self.assertEqual(len(rows), 1)
        self.assertIn("777001", rows[0].get("content") or "")

    def test_journal_dialog_has_bulk_registry_action(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "windows" / "journal_dialog.py"
        ).read_text(encoding="utf-8")
        self.assertIn("rebuild_journal_ids_from_registry", src)
        self.assertIn("Из реестра скопом", src)


if __name__ == "__main__":
    unittest.main()
