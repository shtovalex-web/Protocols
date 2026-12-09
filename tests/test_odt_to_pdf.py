# -*- coding: utf-8 -*-
"""PDF из ODT через AlterOffice/LibreOffice (не Word COM).

Smoke: при наличии aoffice/soffice — живая конвертация собранного Qt ODT.
Без офиса — unit с mock + проверка, что Qt-путь не тянет Word COM.
"""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest import mock

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()

from employees_io import EmployeeRecord  # noqa: E402


class TestOdtToPdf(unittest.TestCase):
    def test_export_odt_as_pdf_copies_converted_file(self) -> None:
        from bundle_integration import export_odt_as_pdf

        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "protocol.odt"
            src.write_bytes(b"PK\x03\x04odt")
            dest = Path(tmp) / "out" / "protocol.pdf"
            fake = Path(tmp) / "cache" / "protocol.pdf"
            fake.parent.mkdir(parents=True)
            fake.write_bytes(b"%PDF-1.4 fake")

            with mock.patch(
                "bundle_integration._convert_via_libreoffice",
                return_value=fake,
            ) as conv:
                result = export_odt_as_pdf(src, dest)
            conv.assert_called_once()
            self.assertEqual(result, dest.resolve())
            self.assertTrue(dest.is_file())
            self.assertTrue(dest.read_bytes().startswith(b"%PDF"))

    def test_mvp_controller_save_pdf(self) -> None:
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService

        with tempfile.TemporaryDirectory() as tmp:
            ctrl = ProtocolMvpController(
                employees=[EmployeeRecord(fio="Иванов И.И.", profession="Слесарь")],
                build_service=ProtocolBuildService.from_forms_catalog(),
            )
            ctrl.select_employees(ctrl.employees)
            ctrl.set_protocol_no("1")
            ctrl.set_date("15.06.2026")
            ctrl.set_program_keys(["B"])
            out = Path(tmp) / "p.pdf"
            fake_pdf = Path(tmp) / "fake.pdf"
            fake_pdf.write_bytes(b"%PDF-1.4")

            with mock.patch(
                "ui_pyside6.app.mvp_controller.export_odt_as_pdf",
                return_value=fake_pdf.resolve(),
            ):
                saved = ctrl.save_pdf(out)
            self.assertEqual(saved.suffix.lower(), ".pdf")
            self.assertTrue(ctrl.last_pdf_path)

    def test_main_window_has_pdf_action(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py").read_text(
            encoding="utf-8"
        )
        self.assertIn("Сохранить PDF", src)
        self.assertIn("save_pdf", src)
        self.assertIn("PDF (*.pdf)", src)
        # Qt PDF — не Word COM
        self.assertNotIn("win32com", src)
        self.assertNotIn("Dispatch", src)

    def test_qt_pdf_path_uses_alteroffice_not_word_com(self) -> None:
        ctrl_src = (
            ROOT / "ui_pyside6" / "app" / "mvp_controller.py"
        ).read_text(encoding="utf-8")
        self.assertIn("export_odt_as_pdf", ctrl_src)
        self.assertIn("AlterOffice", ctrl_src)
        self.assertNotIn("win32com", ctrl_src)
        bundle_src = (ROOT / "bundle_integration.py").read_text(encoding="utf-8")
        self.assertIn("def export_odt_as_pdf", bundle_src)
        self.assertIn("не Word COM", bundle_src)
        self.assertNotIn("win32com", bundle_src)

    def test_live_smoke_odt_to_pdf_when_office_present(self) -> None:
        """Живой smoke: собранный Qt ODT → PDF через найденный aoffice/soffice."""
        from bundle_integration import (
            BundleOfficeConvertError,
            export_odt_as_pdf,
            find_office_suite_soffice,
        )
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService

        soffice = find_office_suite_soffice()
        if not soffice:
            self.skipTest(
                "AlterOffice/LibreOffice не найден "
                "(PROTOCOLOOT_SOFFICE / aoffice / soffice)"
            )

        emp = EmployeeRecord(fio="ПДФов П.П.", profession="Инженер", subdivision="Цех")
        ctrl = ProtocolMvpController(
            employees=[emp],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        ctrl.select_employees([emp])
        ctrl.set_protocol_no("9")
        ctrl.set_date("25.11.2026")
        ctrl.set_program_keys(["B"])
        ctrl.build_preview()
        self.assertTrue(ctrl._last_build and ctrl._last_build.is_odt)

        with tempfile.TemporaryDirectory(prefix="pdf_smoke_") as tmp:
            odt = Path(tmp) / "smoke.odt"
            pdf = Path(tmp) / "smoke.pdf"
            odt.write_bytes(ctrl._last_build.odt_bytes or b"")
            self.assertTrue(odt.read_bytes().startswith(b"PK"))
            try:
                saved = export_odt_as_pdf(odt, pdf)
            except BundleOfficeConvertError as err:
                self.skipTest(f"конвертация недоступна: {err}")
            self.assertEqual(saved.suffix.lower(), ".pdf")
            self.assertTrue(saved.is_file())
            self.assertTrue(
                saved.read_bytes().startswith(b"%PDF"),
                msg=f"ожидался PDF, начало: {saved.read_bytes()[:20]!r}",
            )
            # тот же путь через контроллер
            out2 = Path(tmp) / "via_ctrl.pdf"
            saved2 = ctrl.save_pdf(out2)
            self.assertTrue(saved2.is_file())
            self.assertTrue(saved2.read_bytes().startswith(b"%PDF"))


if __name__ == "__main__":
    unittest.main()
