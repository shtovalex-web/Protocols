# -*- coding: utf-8 -*-
"""Тех. протокол: шаблон при битом override + подписи комиссии TECH."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from tests._bootstrap import setup_main_project_paths

setup_main_project_paths()

from employees_io import EmployeeRecord, TechVProgramInfo


class TestTechnicalProtocolBuildFix(unittest.TestCase):
    def test_missing_tech_override_falls_back_to_forms_odt(self) -> None:
        from ui_pyside6.app.services.protocol_build_service import (
            ProtocolBuildRequest,
            ProtocolBuildService,
        )

        svc = ProtocolBuildService.from_forms_catalog()
        missing = Path(tempfile.gettempdir()) / "no_such_tech_template_zzz.docx"
        req = ProtocolBuildRequest(
            protocol_no="1",
            date_str="23.11.2026",
            table_persons=[EmployeeRecord(fio="А А А")],
            program_keys=["TECH"],
            program_titles=["П"],
            technical_protocol=True,
            tech_program_name="П",
            technical_template_override=missing,
        )
        path = svc._template_for_request(req)
        self.assertTrue(path.is_file())
        self.assertEqual(path.suffix.lower(), ".odt")
        self.assertIn("tehnicheskiy", path.name.lower())

    def test_make_request_passes_chair_and_members(self) -> None:
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService

        ctrl = ProtocolMvpController(
            employees=[EmployeeRecord(fio="Сидоров С.С.", profession="Инженер")],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        ctrl.set_technical_protocol(True)
        ctrl.set_tech_programs(
            [TechVProgramInfo("Утв", "Программа Т", "01.02.2026")]
        )
        ctrl.select_tech_program(0)
        ctrl.select_employees(ctrl.employees)
        ctrl.set_date("23.11.2026")
        ctrl.set_commission_fields(
            venue="Цех",
            approver="Директор",
            chair_fio="Председателев П.П.",
            members_fio="Членов Ч.Ч.\nВторов В.В.",
        )
        req = ctrl._make_request()
        self.assertEqual(req.chair_fio, "Председателев П.П.")
        self.assertIn("Членов", req.members_fio)
        self.assertTrue(req.technical_protocol)

    def test_build_preview_substitutes_commission_in_tech_odt(self) -> None:
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService

        ctrl = ProtocolMvpController(
            employees=[EmployeeRecord(fio="Петров П.П.", profession="Мастер")],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        ctrl.set_technical_protocol(True)
        ctrl.set_tech_programs(
            [TechVProgramInfo("Утвердил У.У.", "Курс ТБ", "10.05.2026")]
        )
        ctrl.select_tech_program(0)
        ctrl.select_employees(ctrl.employees)
        ctrl.set_protocol_no("9")
        ctrl.set_date("23.11.2026")
        ctrl.set_commission_fields(
            venue="Участок №1",
            approver="Начальник Н.Н.",
            chair_fio="Иванов Иван",
            members_fio="Сидоров Сидор",
        )
        text = ctrl.build_preview()
        self.assertIn("Курс ТБ", text)
        self.assertIn("Иванов", text)
        self.assertIn("Сидоров", text)
        self.assertNotIn("{{ПРЕДСЕДАТЕЛЬ_ФИО}}", text)


if __name__ == "__main__":
    unittest.main()
