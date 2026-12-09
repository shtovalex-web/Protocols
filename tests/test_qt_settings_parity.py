# -*- coding: utf-8 -*-
"""Паритет окна «Настройки и данные» Qt с tk 1.5.5."""

from __future__ import annotations

import unittest

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtSettingsParity(unittest.TestCase):
    def test_settings_dialog_has_tk_controls(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "windows" / "settings_dialog.py"
        ).read_text(encoding="utf-8")
        for needle in (
            "Файлы данных",
            "Шаблоны",
            "Прочее",
            "Файл сотрудников",
            "Добавить сотрудника",
            "Архив сотрудников",
            "Файл программ",
            "Вынести листы из Data_base",
            "Выбрать шаблон",
            "Переменные шаблона",
            "Включить защиту шаблонов",
            "Снять защиту",
            "Папка шаблона",
            "Шаблон",
            "тех",
            "Сброс тех",
            "Регистрационный номер",
            "Доп. тема",
            "Применить схему",
            "Журнал (охрана труда)",
            "Журнал (тех. протоколы)",
            "Очистить все журналы",
        ):
            self.assertIn(needle, src, msg=f"нет «{needle}»")

    def test_settings_service_path_overrides(self) -> None:
        import tempfile
        from pathlib import Path

        from ui_pyside6.app.services.settings_service import SettingsService

        fd, name = tempfile.mkstemp(suffix=".db")
        import os

        os.close(fd)
        db = Path(name)
        try:
            svc = SettingsService(db)
            self.assertEqual(svc.get_employees_workbook_override(), "")
            svc.set_employees_workbook_override(r"D:\data\emp.xlsx")
            self.assertEqual(svc.get_employees_workbook_override(), r"D:\data\emp.xlsx")
            svc.set_programs_workbook_override(r"D:\data\prog.xlsx")
            self.assertEqual(svc.get_programs_workbook_override(), r"D:\data\prog.xlsx")
            svc.set_protocol_template_ot_override(r"D:\tpl\ot.odt")
            self.assertEqual(
                svc.get_protocol_template_ot_override(), r"D:\tpl\ot.odt"
            )
        finally:
            try:
                db.unlink(missing_ok=True)
            except OSError:
                pass

    def test_controller_manual_registry_and_theme(self) -> None:
        from employees_io import EmployeeRecord
        from ui_pyside6.app.mvp_controller import ProtocolMvpController

        ctrl = ProtocolMvpController(
            employees=[EmployeeRecord(fio="Иванов И И", profession="Слесарь")]
        )
        ctrl.select_employees(ctrl.employees)
        ctrl.set_program_keys(["B"])
        ctrl.set_manual_registry_no("REG-1")
        ctrl.set_extra_theme("доп тема")
        self.assertEqual(ctrl.manual_registry_no, "REG-1")
        self.assertEqual(ctrl.extra_theme, "доп тема")

    def test_add_employee_dialog_exists(self) -> None:
        path = ROOT / "ui_pyside6" / "app" / "windows" / "add_employee_dialog.py"
        self.assertTrue(path.is_file())
        src = path.read_text(encoding="utf-8")
        self.assertIn("class AddEmployeeDialog", src)
        self.assertIn("ФИО", src)


if __name__ == "__main__":
    unittest.main()
