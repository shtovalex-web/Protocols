# -*- coding: utf-8 -*-
"""Паритет диалога совмещений программ «В» (Qt)."""

from __future__ import annotations

import os
import unittest

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtVProfCombinations(unittest.TestCase):
    def test_core_module_exists(self) -> None:
        from v_prof_combinations_core import (
            VProfCombinationConfig,
            needs_combinations_dialog,
            professions_by_fio,
        )
        from employees_io import EmployeeRecord

        rec = EmployeeRecord(
            fio="Иванов И.И.",
            profession="Оператор",
            profession2="Электромонтер",
        )
        self.assertTrue(needs_combinations_dialog([rec]))
        groups = professions_by_fio([rec])
        self.assertEqual(len(groups), 1)
        self.assertEqual(len(groups[0][2]), 2)
        cfg = VProfCombinationConfig()
        self.assertEqual(cfg.global_enabled_norm_keys(), frozenset())

    def test_qt_dialog_module_and_main_wire(self) -> None:
        dlg_src = (
            ROOT
            / "ui_pyside6"
            / "app"
            / "windows"
            / "v_prof_combinations_dialog.py"
        ).read_text(encoding="utf-8")
        self.assertIn("class VProfCombinationsDialog", dlg_src)
        self.assertIn("основная", dlg_src)
        main_src = (
            ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py"
        ).read_text(encoding="utf-8")
        self.assertIn("_ensure_v_prof_combinations", main_src)
        self.assertIn("VProfCombinationsDialog", main_src)
        ctrl_src = (
            ROOT / "ui_pyside6" / "app" / "mvp_controller.py"
        ).read_text(encoding="utf-8")
        self.assertIn("v_prof_enabled_by_fio", ctrl_src)
        self.assertIn("set_v_prof_combination_config", ctrl_src)

    def test_dialog_accepts_selection(self) -> None:
        try:
            from PySide6.QtWidgets import QApplication
        except ImportError:
            self.skipTest("PySide6 не установлен")

        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from employees_io import EmployeeRecord
        from ui_pyside6.app.windows.v_prof_combinations_dialog import (
            VProfCombinationsDialog,
        )
        from v_prof_combinations_core import professions_by_fio
        from v_program_registry_match import norm_profession_key

        app = QApplication.instance() or QApplication([])
        rec = EmployeeRecord(
            fio="Петров П.П.",
            profession="Слесарь",
            profession2="Токарь",
        )
        groups = professions_by_fio([rec])
        dlg = VProfCombinationsDialog(groups)
        # OK с значениями по умолчанию (обе галочки, первая основная)
        dlg._on_ok()
        self.assertEqual(dlg.result(), dlg.DialogCode.Accepted)
        cfg = dlg.config()
        self.assertIsNotNone(cfg)
        assert cfg is not None
        fio_key = groups[0][0]
        self.assertEqual(cfg.main_by_fio[fio_key], "Слесарь")
        self.assertIn(norm_profession_key("Токарь"), cfg.enabled_by_fio[fio_key])
        dlg.deleteLater()
        self.assertIsNotNone(app)

    def test_controller_puts_combo_into_request(self) -> None:
        from employees_io import EmployeeRecord
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService
        from v_prof_combinations_core import VProfCombinationConfig
        from v_program_registry_match import norm_profession_key

        emp = EmployeeRecord(
            fio="Сидоров",
            profession="Оператор",
            profession2="Монтер",
        )
        ctrl = ProtocolMvpController(
            employees=[emp],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        ctrl.select_employees([emp])
        ctrl.set_program_keys(["V"])
        ctrl.set_date("01.02.2026")
        key = norm_profession_key("Сидоров")
        cfg = VProfCombinationConfig(
            main_by_fio={key: "Монтер"},
            enabled_by_fio={
                key: frozenset(
                    {
                        norm_profession_key("Оператор"),
                        norm_profession_key("Монтер"),
                    }
                )
            },
        )
        ctrl.set_v_prof_combination_config(cfg)
        req = ctrl._make_request()
        self.assertEqual(req.v_prof_main_by_fio, cfg.main_by_fio)
        self.assertEqual(req.v_prof_enabled_by_fio, cfg.enabled_by_fio)
        self.assertEqual(
            req.v_prof_enabled_norm_keys,
            cfg.global_enabled_norm_keys(),
        )


if __name__ == "__main__":
    unittest.main()
