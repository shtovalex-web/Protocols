# -*- coding: utf-8 -*-
"""TrainedRegistryService: путь реестра + номера для пересборки протокола."""

from __future__ import annotations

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


def _write_sample_registry(path: Path) -> None:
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
        ]
    )
    ws.append(
        [
            "Иванов Иван Иванович",
            "998877",
            "1",
            "Программа обучения «Б»",
            "Слесарь",
        ]
    )
    wb.save(path)


class TestTrainedRegistryService(unittest.TestCase):
    def setUp(self) -> None:
        enable_sqlite_test_tracking()
        self._tmp = tempfile.TemporaryDirectory()
        self.db_path = Path(self._tmp.name) / "protocols.db"
        init_protocols_db_file(self.db_path)

    def tearDown(self) -> None:
        close_tracked_sqlite_connections()
        self._tmp.cleanup()

    def test_module_exists_without_tkinter(self) -> None:
        import ast

        src = (
            ROOT
            / "ui_pyside6"
            / "app"
            / "services"
            / "trained_registry_service.py"
        ).read_text(encoding="utf-8")
        tree = ast.parse(src)
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    self.assertFalse(alias.name.startswith("tkinter"))
            if isinstance(node, ast.ImportFrom) and node.module:
                self.assertFalse(node.module.startswith("tkinter"))

    def test_session_path_usable_without_saving_settings(self) -> None:
        """Одноразовый путь на сессию — в настройки не пишется."""
        from ui_pyside6.app.services.settings_service import (
            SETTING_MINTRUD_TRAINED_REGISTRY,
            SettingsService,
        )
        from ui_pyside6.app.services.trained_registry_service import (
            TrainedRegistryService,
        )

        settings = SettingsService(self.db_path)
        svc = TrainedRegistryService(settings)
        xlsx = Path(self._tmp.name) / "reg.xlsx"
        _write_sample_registry(xlsx)
        self.assertIsNone(svc.usable_path())
        svc.set_session_path(xlsx)
        got = svc.usable_path()
        self.assertIsNotNone(got)
        assert got is not None
        self.assertTrue(got.is_file())
        self.assertEqual(got.name, xlsx.name)
        self.assertEqual(settings.get(SETTING_MINTRUD_TRAINED_REGISTRY, ""), "")
        svc.clear_session_path()
        self.assertIsNone(svc.usable_path())

    def test_path_roundtrip_and_status(self) -> None:
        from ui_pyside6.app.services.settings_service import SettingsService
        from ui_pyside6.app.services.trained_registry_service import (
            TrainedRegistryService,
        )

        settings = SettingsService(self.db_path)
        svc = TrainedRegistryService(settings)
        self.assertEqual(svc.path_status(), "not_set")
        missing = Path(self._tmp.name) / "no_file.xlsx"
        svc.set_path(missing)
        self.assertEqual(svc.path_status(), "not_found")
        svc.clear_path()
        self.assertEqual(svc.get_path_raw(), "")

    def test_resolve_numbers_from_xlsx(self) -> None:
        from ui_pyside6.app.services.settings_service import SettingsService
        from ui_pyside6.app.services.trained_registry_service import (
            TrainedRegistryService,
            format_grade_with_registry,
        )

        xlsx = Path(self._tmp.name) / "registry.xlsx"
        _write_sample_registry(xlsx)
        svc = TrainedRegistryService(SettingsService(self.db_path))
        svc.set_path(xlsx)
        emp = EmployeeRecord(fio="Иванов Иван Иванович", profession="Слесарь")
        numbers = svc.resolve_numbers_text(
            [emp],
            protocol_no="1",
            date_str="15.06.2026",
            program_titles=["Программа обучения «Б»"],
            program_keys=["B"],
        )
        self.assertIn("998877", numbers)
        block = format_grade_with_registry("удовлетворительно", numbers)
        self.assertIn("Удовлетворительно,", block)
        self.assertIn("№ 998877", block)

    def test_rebuild_from_registry_requires_path(self) -> None:
        from ui_pyside6.app.mvp_controller import ProtocolMvpController, ProtocolMvpError
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService
        from ui_pyside6.app.services.settings_service import SettingsService
        from ui_pyside6.app.services.trained_registry_service import (
            TrainedRegistryService,
        )

        settings = SettingsService(self.db_path)
        reg = TrainedRegistryService(settings)
        ctrl = ProtocolMvpController(
            employees=[EmployeeRecord(fio="Иванов Иван Иванович", profession="Слесарь")],
            build_service=ProtocolBuildService.from_forms_catalog(),
            trained_registry_service=reg,
        )
        ctrl.select_employees(ctrl.employees)
        ctrl.set_protocol_no("1")
        ctrl.set_date("15.06.2026")
        ctrl.set_program_keys(["B"])
        with self.assertRaises(ProtocolMvpError):
            ctrl.rebuild_from_registry()

    def test_rebuild_from_registry_injects_numbers(self) -> None:
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService
        from ui_pyside6.app.services.settings_service import SettingsService
        from ui_pyside6.app.services.trained_registry_service import (
            TrainedRegistryService,
        )

        xlsx = Path(self._tmp.name) / "registry.xlsx"
        _write_sample_registry(xlsx)
        settings = SettingsService(self.db_path)
        reg = TrainedRegistryService(settings)
        reg.set_path(xlsx)
        ctrl = ProtocolMvpController(
            employees=[EmployeeRecord(fio="Иванов Иван Иванович", profession="Слесарь")],
            build_service=ProtocolBuildService.from_forms_catalog(),
            trained_registry_service=reg,
        )
        ctrl.select_employees(ctrl.employees)
        ctrl.set_protocol_no("1")
        ctrl.set_date("15.06.2026")
        ctrl.set_program_keys(["B"])
        text = ctrl.rebuild_from_registry()
        self.assertIn("998877", text)

    def test_main_window_has_registry_refresh(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py").read_text(
            encoding="utf-8"
        )
        self.assertIn("реестра", src.lower())
        self.assertIn("rebuild_from_registry", src)
        self.assertIn("_ensure_registry_for_ot_build", src)
        # При формировании путь сохраняется сразу (без вопроса «сохранить?»).
        self.assertIn("reg.set_path(path)", src)
        self.assertNotIn("Сохранить путь реестра", src)

    def test_resolve_prefers_freshest_row_by_doc_date(self) -> None:
        """Дополняемый файл: при нескольких строках по работнику — самая свежая дата."""
        from openpyxl import Workbook

        from ui_pyside6.app.services.settings_service import SettingsService
        from ui_pyside6.app.services.trained_registry_service import (
            TrainedRegistryService,
        )

        xlsx = Path(self._tmp.name) / "registry_dup.xlsx"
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
                "Иванов Иван Иванович",
                "111",
                "1",
                "Программа обучения «Б»",
                "Слесарь",
                "01.01.2025",
            ]
        )
        ws.append(
            [
                "Иванов Иван Иванович",
                "999",
                "1",
                "Программа обучения «Б»",
                "Слесарь",
                "15.06.2026",
            ]
        )
        wb.save(xlsx)
        svc = TrainedRegistryService(SettingsService(self.db_path))
        svc.set_path(xlsx)
        emp = EmployeeRecord(fio="Иванов Иван Иванович", profession="Слесарь")
        numbers = svc.resolve_numbers_text(
            [emp],
            protocol_no="1",
            date_str="15.06.2026",
            program_titles=["Программа обучения «Б»"],
            program_keys=["B"],
        )
        self.assertEqual(numbers.strip(), "999")
        self.assertNotIn("111", numbers)

    def test_resolve_prefers_later_row_when_dates_empty(self) -> None:
        """Без даты проверки — берём последнюю (дописанную) строку в файле."""
        from openpyxl import Workbook

        from ui_pyside6.app.services.settings_service import SettingsService
        from ui_pyside6.app.services.trained_registry_service import (
            TrainedRegistryService,
        )

        xlsx = Path(self._tmp.name) / "registry_append.xlsx"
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
            ]
        )
        ws.append(
            [
                "Петров Пётр Петрович",
                "OLD",
                "2",
                "Программа обучения «Б»",
                "Инженер",
            ]
        )
        ws.append(
            [
                "Петров Пётр Петрович",
                "NEW",
                "2",
                "Программа обучения «Б»",
                "Инженер",
            ]
        )
        wb.save(xlsx)
        svc = TrainedRegistryService(SettingsService(self.db_path))
        svc.set_path(xlsx)
        emp = EmployeeRecord(fio="Петров Пётр Петрович", profession="Инженер")
        numbers = svc.resolve_numbers_text(
            [emp],
            protocol_no="2",
            date_str="20.06.2026",
            program_titles=["Программа обучения «Б»"],
            program_keys=["B"],
        )
        self.assertEqual(numbers.strip(), "NEW")


if __name__ == "__main__":
    unittest.main()
