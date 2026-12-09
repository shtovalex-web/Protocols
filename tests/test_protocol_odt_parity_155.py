# -*- coding: utf-8 -*-
"""Паритет заполнения ODT с логикой протокола 1.5.5 (таблица / комиссия)."""

from __future__ import annotations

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


class TestProtocolOdtParity155(unittest.TestCase):
    def _fill(self, **kwargs):
        from ui_pyside6.app.services.forms_catalog import FormsCatalog
        from ui_pyside6.app.services.protocol_odt import fill_protocol_odt

        catalog = FormsCatalog()
        template = catalog.protocol_template_raw(technical=False)
        excel = catalog.programs_workbook_for_openpyxl()
        defaults = dict(
            protocol_no="11",
            date_str="11.11.2026",
            grade="удовлетворительно",
            check_type="плановая",
            excel_path=excel,
        )
        defaults.update(kwargs)
        return fill_protocol_odt(template, **defaults)

    def test_b_expands_all_professions_pp_only_main(self) -> None:
        """Б — строка на каждую должность; ПП — одна строка с основной."""
        emp = EmployeeRecord(
            fio="Двойной Д.Д.",
            profession="Слесарь",
            profession2="Электрик",
            subdivision="Цех",
        )
        result = self._fill(
            table_persons=[emp],
            persons_b_row_source=[emp],
            program_keys=["B", "PP"],
            program_titles=[
                "Программа обучения «Б»",
                "Программа первой помощи",
            ],
        )
        plain = result.plain_text
        # Под Б: две должности
        self.assertGreaterEqual(plain.count("Слесарь"), 1)
        self.assertGreaterEqual(plain.count("Электрик"), 1)
        # Нумерация двух строк блока Б
        self.assertIn("1.1", plain)
        self.assertIn("1.2", plain)
        # ПП — только одна строка сотрудника (2.1), без 2.2
        self.assertIn("2.1", plain)
        self.assertNotIn("2.2", plain)

    def test_result_cell_has_grade_and_registry_slot(self) -> None:
        emp = EmployeeRecord(fio="Номеров Н.Н.", profession="Токарь", subdivision="А")
        result = self._fill(
            table_persons=[emp],
            program_keys=["B"],
            program_titles=["Программа обучения «Б»"],
            registry_no="998877",
        )
        self.assertIn("Удовлетворительно,", result.plain_text)
        self.assertIn("№ 998877", result.plain_text)

    def test_pp_or_siz_title_can_include_hours(self) -> None:
        from excel_data_cache import get_training_hours_for_program_key
        from ui_pyside6.app.services.forms_catalog import FormsCatalog

        excel = FormsCatalog().programs_workbook_for_openpyxl()
        hours = get_training_hours_for_program_key(excel, "PP")
        if hours is None:
            hours = get_training_hours_for_program_key(excel, "SIZ")
            key, title = "SIZ", "Программа СИЗ"
        else:
            key, title = "PP", "Программа первой помощи"
        if hours is None:
            self.skipTest("В Excel нет часов для PP/SIZ")

        emp = EmployeeRecord(fio="Часов Ч.Ч.", profession="Маляр", subdivision="Б")
        result = self._fill(
            table_persons=[emp],
            program_keys=[key],
            program_titles=[title],
        )
        self.assertIn("в объеме", result.plain_text.lower())

    def test_v_programs_deduped_unique_parts(self) -> None:
        from protocol_docx import (
            format_v_program_table_block_title,
            v_program_ordered_unique_parts_global,
        )
        from ui_pyside6.app.services.forms_catalog import FormsCatalog

        excel = FormsCatalog().programs_workbook_for_openpyxl()
        emp = EmployeeRecord(
            fio="Вэшник В.В.",
            profession="Аккумуляторщик",
            profession2="Аккумуляторщик",  # повтор — должен схлопнуться в частях В
            subdivision="Цех",
        )
        parts = v_program_ordered_unique_parts_global(
            excel,
            [emp],
            face_sheet_profession=emp.profession,
            persons_row_source=[emp],
        )
        if len(parts) < 1:
            self.skipTest("Нет фрагментов «В» для Аккумуляторщик")
        title = format_v_program_table_block_title(parts, "Программа обучения «В»")
        result = self._fill(
            table_persons=[emp],
            persons_b_row_source=[emp],
            program_keys=["V"],
            program_titles=[title],
            face_sheet_profession=emp.profession,
        )
        # Каждый уникальный фрагмент — не более одного раза в шапке блока
        for part in parts:
            fragment = (part or "").strip()
            if len(fragment) < 8:
                continue
            self.assertLessEqual(
                result.plain_text.count(fragment),
                2,  # шапка + возможно якорь FG
                msg=f"повтор фрагмента «В»: {fragment!r}",
            )

    def test_commission_signature_placeholders_filled(self) -> None:
        emp = EmployeeRecord(fio="Комисс К.К.", profession="Слесарь", subdivision="А")
        result = self._fill(
            table_persons=[emp],
            program_keys=["B"],
            program_titles=["Программа обучения «Б»"],
            chair_fio="Председателев П.П.",
            members_fio="Членов Ч.Ч.\nВторов В.В.",
        )
        self.assertNotIn("{{ПРЕДСЕДАТЕЛЬ}}", result.plain_text)
        self.assertNotIn("{{ЧЛЕНЫ_КОМИССИИ}}", result.plain_text)
        self.assertNotIn("{{ПРЕДСЕДАТЕЛЬ_ФИО}}", result.plain_text)
        # ФИО председателя где-то в документе
        self.assertIn("Председателев", result.plain_text)

    def test_controller_titles_from_excel_not_only_fallback(self) -> None:
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.forms_catalog import FormsCatalog
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService

        excel = FormsCatalog().programs_workbook_for_openpyxl()
        ctrl = ProtocolMvpController(
            build_service=ProtocolBuildService.from_forms_catalog(FormsCatalog()),
        )
        ctrl.set_programs_workbook(excel)
        ctrl.set_program_keys(["B", "PP"])
        titles = ctrl.program_titles_for_keys(["B", "PP"])
        self.assertEqual(len(titles), 2)
        # Из Excel — полные названия листов, не только fallback «Программа обучения «Б»»
        self.assertNotEqual(titles[0], "Программа обучения «Б»")
        self.assertTrue(any("помощ" in t.lower() or "пп" in t.lower() for t in titles[1:2]) or len(titles[1]) > 10)


if __name__ == "__main__":
    unittest.main()
