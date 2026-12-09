# -*- coding: utf-8 -*-
"""Заполнение протокола в ODT без конвертации в DOCX."""

from __future__ import annotations

import ast
import tempfile
import unittest
import zipfile
from pathlib import Path

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()

from employees_io import EmployeeRecord  # noqa: E402


class TestProtocolOdt(unittest.TestCase):
    def test_module_has_no_tkinter_or_docx_import(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "services" / "protocol_odt.py"
        ).read_text(encoding="utf-8")
        tree = ast.parse(src)
        for node in ast.walk(tree):
            names: list[str] = []
            if isinstance(node, ast.Import):
                names = [a.name for a in node.names]
            elif isinstance(node, ast.ImportFrom) and node.module:
                names = [node.module]
            for name in names:
                self.assertFalse(name == "tkinter" or name.startswith("tkinter."))
                self.assertFalse(name == "docx" or name.startswith("docx."))

    def test_fill_odt_writes_odt_not_docx(self) -> None:
        from ui_pyside6.app.services.forms_catalog import FormsCatalog
        from ui_pyside6.app.services.protocol_odt import fill_protocol_odt

        template = FormsCatalog().protocol_template_raw(technical=False)
        self.assertEqual(template.suffix.lower(), ".odt")
        person = EmployeeRecord(
            fio="Иванов Иван Иванович",
            profession="Слесарь",
            subdivision="Цех 1",
        )
        result = fill_protocol_odt(
            template,
            protocol_no="7",
            date_str="15.06.2026",
            table_persons=[person],
            program_keys=["B"],
            program_titles=["Программа обучения «Б»"],
            grade="удовлетворительно",
        )
        self.assertTrue(result.odt_bytes.startswith(b"PK"))
        self.assertIn("Иванов", result.plain_text)
        self.assertIn("15.06.2026", result.plain_text)
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "p.odt"
            out.write_bytes(result.odt_bytes)
            with zipfile.ZipFile(out) as zf:
                xml = zf.read("content.xml").decode("utf-8")
            self.assertIn("Иванов", xml)
            self.assertNotIn("{{ПРЕДСЕДАТЕЛЬ_ФИО}}", xml)

    def test_build_service_odt_no_soffice_convert(self) -> None:
        from unittest import mock

        from ui_pyside6.app.services.forms_catalog import FormsCatalog
        from ui_pyside6.app.services.protocol_build_service import (
            ProtocolBuildRequest,
            ProtocolBuildService,
        )

        person = EmployeeRecord(fio="Петров Пётр", profession="Электрик")
        svc = ProtocolBuildService.from_forms_catalog(FormsCatalog())
        with mock.patch(
            "bundle_integration.resolve_docx_template_path",
            side_effect=AssertionError("ODT не должен конвертироваться в DOCX"),
        ):
            result = svc.build(
                ProtocolBuildRequest(
                    protocol_no="3",
                    date_str="01.07.2026",
                    table_persons=[person],
                    program_keys=["B"],
                    program_titles=["Программа обучения «Б»"],
                    grade="удовлетворительно",
                )
            )
        self.assertTrue(result.is_odt)
        self.assertFalse(result.is_docx)
        self.assertIsNotNone(result.odt_bytes)
        self.assertIn("Петров", result.plain_text)

    def test_fill_odt_expands_results_table_rows(self) -> None:
        """Слой 1: N сотрудников → N строк данных на каждый блок «ФИО»."""
        import re

        from ui_pyside6.app.services.forms_catalog import FormsCatalog
        from ui_pyside6.app.services.protocol_odt import fill_protocol_odt

        template = FormsCatalog().protocol_template_raw(technical=False)
        persons = [
            EmployeeRecord(
                fio="Иванов Иван Иванович",
                profession="Слесарь",
                subdivision="Цех 1",
            ),
            EmployeeRecord(
                fio="Петров Пётр Петрович",
                profession="Токарь",
                subdivision="Цех 2",
            ),
        ]
        result = fill_protocol_odt(
            template,
            protocol_no="9",
            date_str="10.11.2026",
            table_persons=persons,
            program_keys=["B", "V"],
            program_titles=["Программа обучения «Б»", "Программа обучения «В»"],
            grade="удовлетворительно",
            registry_no="12345",
            check_type="внеплановая",
            chair_fio="Сидоров С.С.",
        )
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "multi.odt"
            out.write_bytes(result.odt_bytes)
            with zipfile.ZipFile(out) as zf:
                xml = zf.read("content.xml").decode("utf-8")

        self.assertNotIn(">ФИО</", xml)
        # Ключи B+V → два блока в таблице; по 2 строки на блок
        self.assertEqual(xml.count("Иванов Иван Иванович"), 2)
        self.assertEqual(xml.count("Петров Пётр Петрович"), 2)
        self.assertIn("Токарь", xml)
        self.assertIn("Цех 2", xml)
        self.assertRegex(xml, r"Удовлетворительно")
        self.assertIn("№ 12345", xml)
        self.assertIn("Внеплановая", xml)
        self.assertIn("Сидоров С.С.", xml)
        # Нумерация 1.1 / 1.2 в первом блоке
        self.assertRegex(xml, r">1\.1<")
        self.assertRegex(xml, r">1\.2<")
        # Не склейка двух ФИО в одной ячейке
        self.assertIsNone(
            re.search(r"Иванов Иван Иванович;\s*Петров", xml),
            "ожидались отдельные строки, не склейка ФИО",
        )
        # Столбец 5 (результат): выравнивание влево; единый стиль текста строк
        self.assertIn('style:name="ProtocolOdtCellP"', xml)
        self.assertIn('fo:text-align="start"', xml)
        # Ячейка с «Удовлетворительно» использует единый стиль
        self.assertRegex(
            xml,
            r'text:style-name="ProtocolOdtCellP">[\s\S]*?Удовлетворительно',
        )

    def test_fill_odt_uses_v_prof_main_profession(self) -> None:
        from ui_pyside6.app.services.forms_catalog import FormsCatalog
        from ui_pyside6.app.services.protocol_odt import fill_protocol_odt
        from v_program_registry_match import norm_profession_key

        template = FormsCatalog().protocol_template_raw(technical=False)
        emp = EmployeeRecord(
            fio="Козлов К.К.",
            profession="Оператор",
            profession2="Электромонтер",
            subdivision="Участок",
        )
        key = norm_profession_key(emp.fio)
        result = fill_protocol_odt(
            template,
            protocol_no="1",
            date_str="01.01.2026",
            table_persons=[emp],
            program_keys=["V"],
            grade="удовлетворительно",
            check_type="плановая",
            v_prof_main_by_fio={key: "Электромонтер"},
        )
        self.assertIn("Электромонтер", result.plain_text)

    def test_fill_odt_inserts_program_title_bullets_without_excel(self) -> None:
        """Слой 2: после «по программе(ам):» — пункты из program_titles."""
        from ui_pyside6.app.services.forms_catalog import FormsCatalog
        from ui_pyside6.app.services.protocol_odt import fill_protocol_odt

        template = FormsCatalog().protocol_template_raw(technical=False)
        emp = EmployeeRecord(fio="Смирнов С.С.", profession="Маляр", subdivision="А")
        result = fill_protocol_odt(
            template,
            protocol_no="2",
            date_str="02.02.2026",
            table_persons=[emp],
            program_keys=["B"],
            program_titles=["Тестовая программа Б для якоря"],
            grade="удовлетворительно",
            excel_path=None,
        )
        self.assertIn("по программе(ам):", result.plain_text)
        self.assertIn("Тестовая программа Б для якоря", result.plain_text)
        # Невыбранные блоки PP/V убраны из таблицы
        self.assertNotIn("первой помощи", result.plain_text.lower())
        self.assertNotIn("земляных работ", result.plain_text.lower())

    def test_fill_odt_v_prof_anchor_lines_match_docx_helper(self) -> None:
        """Слой 3: строки якоря из V_PROF попадают в ODT (выборочный паритет)."""
        from protocol_docx import build_fg_lines_for_selected_programs
        from ui_pyside6.app.services.forms_catalog import FormsCatalog
        from ui_pyside6.app.services.protocol_odt import fill_protocol_odt

        catalog = FormsCatalog()
        template = catalog.protocol_template_raw(technical=False)
        excel = catalog.programs_workbook_for_openpyxl()
        emp = EmployeeRecord(
            fio="Тестов Т.Т.",
            profession="Аккумуляторщик",
            subdivision="Цех",
        )
        keys = ["B"]
        fg = build_fg_lines_for_selected_programs(
            excel,
            keys,
            [emp],
            face_sheet_profession=emp.profession,
            persons_row_source=[emp],
        )
        if not fg:
            self.skipTest("В V_PROF нет якоря для «Аккумуляторщик»")

        result = fill_protocol_odt(
            template,
            protocol_no="5",
            date_str="05.05.2026",
            table_persons=[emp],
            program_keys=keys,
            program_titles=["Программа обучения «Б»"],
            grade="удовлетворительно",
            excel_path=excel,
            face_sheet_profession=emp.profession,
        )
        # Хотя бы одна строка из DOCX-хелпера должна быть в ODT
        found = any(
            (
                line.lstrip("-–— ").strip()
                and line.lstrip("-–— ").strip() in result.plain_text
            )
            for line in fg
        )
        self.assertTrue(
            found,
            f"ожидалась хотя бы одна строка из {fg!r} в ODT plain_text",
        )


if __name__ == "__main__":
    unittest.main()
