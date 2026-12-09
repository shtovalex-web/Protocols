# -*- coding: utf-8 -*-
"""Сохранение протокола: ODT и DOCX (одно содержание; сборка — ODT)."""

from __future__ import annotations

import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtSaveOdtCanon(unittest.TestCase):
    def test_main_window_save_dialog_offers_odt_and_docx(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py").read_text(
            encoding="utf-8"
        )
        self.assertIn("_on_save_protocol", src)
        self.assertIn("OpenDocument Text (*.odt)", src)
        self.assertIn("Word (*.docx)", src)
        self.assertIn("save_protocol", src)

    def test_controller_save_odt_forces_odt_suffix(self) -> None:
        from employees_io import EmployeeRecord
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService

        emp = EmployeeRecord(fio="Тестов Тест Тестович", profession="Инженер")
        ctrl = ProtocolMvpController(
            employees=[emp],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        ctrl.select_employees([emp])
        ctrl.set_protocol_no("1")
        ctrl.set_date("25.11.2026")
        ctrl.set_program_keys(["B"])
        ctrl.build_preview()
        self.assertTrue(ctrl._last_build is not None and ctrl._last_build.is_odt)

        with tempfile.TemporaryDirectory() as tmp:
            saved = ctrl.save_odt(Path(tmp) / "protocol.docx")
            self.assertEqual(saved.suffix.lower(), ".odt")
            self.assertTrue(saved.is_file())
            self.assertTrue(saved.read_bytes().startswith(b"PK"))

    def test_forms_default_template_is_odt_when_present(self) -> None:
        from ui_pyside6.app.services.forms_catalog import FormsCatalog
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService

        cat = FormsCatalog()
        tpl = cat.protocol_template_raw(technical=False)
        self.assertEqual(tpl.suffix.lower(), ".odt")
        svc = ProtocolBuildService.from_forms_catalog(cat)
        resolved = svc.resolve_template(technical_protocol=False)
        self.assertEqual(resolved.suffix.lower(), ".odt")

    def test_save_button_wires_to_protocol_handler(self) -> None:
        try:
            from PySide6.QtWidgets import QApplication
        except ImportError:
            self.skipTest("PySide6 не установлен")

        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from employees_io import EmployeeRecord
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService
        from ui_pyside6.app.windows.main_window import MainWindow

        app = QApplication.instance() or QApplication([])
        ctrl = ProtocolMvpController(
            employees=[EmployeeRecord(fio="А А А", profession="Инженер")],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        win = MainWindow(controller=ctrl)
        tip = (win.btn_save.toolTip() or "").lower()
        self.assertTrue("odt" in tip or "docx" in tip or "протокол" in tip)
        with patch.object(win, "_on_save_protocol") as mocked:
            win.btn_save.click()
            mocked.assert_called_once()
        win.close()
        self.assertIsNotNone(app)


if __name__ == "__main__":
    unittest.main()
