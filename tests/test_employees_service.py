# -*- coding: utf-8 -*-
"""EmployeesService: load/add/archive/restore без tkinter."""

from __future__ import annotations

import ast
import tempfile
import unittest
from pathlib import Path

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:  # запуск как tests.test_employees_service
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()

from employees_io import (  # noqa: E402
    EmployeeExcelError,
    EmployeeRecord,
    write_template_data_base_workbook,
)


class TestEmployeesService(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.path = Path(self._tmp.name) / "Data_base.xlsx"
        write_template_data_base_workbook(self.path)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_module_has_no_tkinter_import(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "services" / "employees_service.py").read_text(
            encoding="utf-8"
        )
        tree = ast.parse(src)
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    self.assertFalse(
                        alias.name == "tkinter" or alias.name.startswith("tkinter."),
                        f"запрещён import {alias.name}",
                    )
            if isinstance(node, ast.ImportFrom) and node.module:
                self.assertFalse(
                    node.module == "tkinter" or node.module.startswith("tkinter."),
                    f"запрещён from {node.module}",
                )

    def test_load_add_archive_restore_roundtrip(self) -> None:
        from ui_pyside6.app.services.employees_service import EmployeesService

        svc = EmployeesService(self.path)
        self.assertEqual(svc.load(), [])

        rec = EmployeeRecord(
            fio="Иванов Иван Иванович",
            subdivision="Цех 1",
            profession="Слесарь",
            snils="12345678901",
        )
        added = svc.add(rec, backup=False)
        self.assertEqual(added, 1)
        loaded = svc.load()
        self.assertEqual(len(loaded), 1)
        self.assertEqual(loaded[0].fio, rec.fio)

        result = svc.archive(loaded, backup=False)
        self.assertEqual(result.moved, 1)
        self.assertEqual(result.requested, 1)
        self.assertFalse(result.partial)
        self.assertEqual(svc.load(), [])

        archived = svc.list_archived()
        self.assertEqual(len(archived), 1)
        restored = svc.restore_entries(archived, backup=False)
        self.assertEqual(restored, 1)
        again = svc.load()
        self.assertEqual(len(again), 1)
        self.assertEqual(again[0].fio, rec.fio)

    def test_add_empty_fio_raises(self) -> None:
        from ui_pyside6.app.services.employees_service import EmployeesService

        svc = EmployeesService(self.path)
        with self.assertRaises(EmployeeExcelError):
            svc.add(EmployeeRecord(fio="  "), backup=False)

    def test_archive_partial_reports_counts(self) -> None:
        from ui_pyside6.app.services.employees_service import EmployeesService

        svc = EmployeesService(self.path)
        a = EmployeeRecord(fio="А А А", profession="П1")
        b = EmployeeRecord(fio="Б Б Б", profession="П2")
        svc.add(a, backup=False)
        loaded = svc.load()
        # второй «выбран», но в файле его нет — частичный перенос
        result = svc.archive([loaded[0], b], backup=False)
        self.assertEqual(result.moved, 1)
        self.assertEqual(result.requested, 2)
        self.assertTrue(result.partial)
        self.assertEqual(result.missing, 1)

    def test_writable_path_resolves(self) -> None:
        from employees_io import employees_workbook_writable_path
        from ui_pyside6.app.services.employees_service import EmployeesService

        svc = EmployeesService(self.path)
        self.assertEqual(svc.writable_path(), employees_workbook_writable_path(self.path))

    def test_load_prefers_sibling_xlsx_when_source_is_ods(self) -> None:
        """После правок рабочий файл — соседний .xlsx; load не должен читать пустой/старый ODS."""
        from employees_io import add_employee_to_excel
        from ui_pyside6.app.services.employees_service import EmployeesService

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            ods = root / "Data_base.ods"
            ods.write_bytes(b"not-a-real-ods")
            xlsx = root / "Data_base.xlsx"
            write_template_data_base_workbook(xlsx)
            add_employee_to_excel(
                xlsx,
                EmployeeRecord(fio="Из XLSX И И", profession="Слесарь"),
                backup=False,
            )
            loaded = EmployeesService(ods).load()
            self.assertEqual(len(loaded), 1)
            self.assertEqual(loaded[0].fio, "Из XLSX И И")

    def test_load_prefers_ods_when_sibling_xlsx_is_poorer(self) -> None:
        """Двойной комплект: пустой/бедный Data_base.xlsx не должен заслонять полный ODS."""
        from unittest.mock import patch

        from employees_io import add_employee_to_excel, employees_workbook_read_path
        from ui_pyside6.app.services.employees_service import EmployeesService

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            ods = root / "Data_base.ods"
            ods.write_bytes(b"fake-ods-with-people")
            rich = root / "from_ods.xlsx"
            write_template_data_base_workbook(rich)
            add_employee_to_excel(
                rich,
                EmployeeRecord(fio="Из ODS Один", profession="Слесарь"),
                backup=False,
            )
            add_employee_to_excel(
                rich,
                EmployeeRecord(fio="Из ODS Два", profession="Токарь"),
                backup=False,
            )
            poor = root / "Data_base.xlsx"
            write_template_data_base_workbook(poor)
            add_employee_to_excel(
                poor,
                EmployeeRecord(fio="Только XLSX", profession="Маляр"),
                backup=False,
            )

            with patch(
                "employees_io._workbook_path_for_openpyxl",
                side_effect=lambda p: rich
                if Path(p).suffix.lower() == ".ods"
                else Path(p),
            ):
                chosen = employees_workbook_read_path(ods)
                self.assertEqual(chosen.resolve(), ods.resolve())
                loaded = EmployeesService(ods).load()
            fios = {r.fio for r in loaded}
            self.assertIn("Из ODS Один", fios)
            self.assertIn("Из ODS Два", fios)
            self.assertNotIn("Только XLSX", fios)

    def test_add_via_ods_seeds_existing_rows_then_appends(self) -> None:
        """Добавление при пути .ods не должно создавать пустой xlsx без старых строк."""
        from unittest.mock import patch

        from employees_io import add_employee_to_excel
        from ui_pyside6.app.services.employees_service import EmployeesService

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            ods = root / "Data_base.ods"
            ods.write_bytes(b"fake-ods-bytes")
            seed = root / "seed_from_ods.xlsx"
            write_template_data_base_workbook(seed)
            add_employee_to_excel(
                seed,
                EmployeeRecord(fio="Старый Сотрудник", profession="Токарь"),
                backup=False,
            )
            xlsx = root / "Data_base.xlsx"
            self.assertFalse(xlsx.is_file())

            with patch(
                "employees_io._workbook_path_for_openpyxl",
                side_effect=lambda p: seed
                if Path(p).suffix.lower() == ".ods"
                else Path(p),
            ):
                EmployeesService(ods).add(
                    EmployeeRecord(fio="Новый Сотрудник", profession="Слесарь"),
                    backup=False,
                )
            self.assertTrue(xlsx.is_file())
            loaded = EmployeesService(ods).load()
            fios = {r.fio for r in loaded}
            self.assertIn("Старый Сотрудник", fios)
            self.assertIn("Новый Сотрудник", fios)


if __name__ == "__main__":
    unittest.main()
