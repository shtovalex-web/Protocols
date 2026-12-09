# -*- coding: utf-8 -*-
"""Двойной формат: импорт/экспорт ODS+XLSX и ODT+DOCX (содержание одно)."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtDualFormats(unittest.TestCase):
    def test_forms_catalog_accepts_ods_and_xlsx(self) -> None:
        from ui_pyside6.app.services import forms_catalog as fc

        self.assertIn(".ods", fc._SPREADSHEET_EXTS)
        self.assertIn(".xlsx", fc._SPREADSHEET_EXTS)
        self.assertIn(".odt", fc._PROTOCOL_EXTS)
        self.assertIn(".docx", fc._PROTOCOL_EXTS)
        # AlterOffice предпочтительнее при наличии обоих
        self.assertLess(
            fc._SPREADSHEET_EXTS.index(".ods"),
            fc._SPREADSHEET_EXTS.index(".xlsx"),
        )
        self.assertLess(
            fc._PROTOCOL_EXTS.index(".odt"),
            fc._PROTOCOL_EXTS.index(".docx"),
        )

    def test_forms_find_prefers_ods_but_falls_back_to_xlsx(self) -> None:
        from ui_pyside6.app.services.forms_catalog import FormsCatalog

        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            (folder / "Data_base.xlsx").write_bytes(b"PK\x03\x04xlsx")
            cat = FormsCatalog(folder)
            found = cat.employees_workbook_raw()
            self.assertEqual(found.suffix.lower(), ".xlsx")
            (folder / "Data_base.ods").write_bytes(b"PK\x03\x04ods")
            found2 = cat.employees_workbook_raw()
            self.assertEqual(found2.suffix.lower(), ".ods")

    def test_forms_find_prefers_odf_even_if_xlsx_newer(self) -> None:
        """При dual ODS+XLSX канон — ODF (Linux/Qt), даже если .xlsx свежее по mtime."""
        import os
        import time

        from ui_pyside6.app.services.forms_catalog import FormsCatalog

        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            ods = folder / "Programs_base.ods"
            xlsx = folder / "Programs_base.xlsx"
            ods.write_bytes(b"PK\x03\x04ods")
            xlsx.write_bytes(b"PK\x03\x04xlsx")
            older = time.time() - 120
            newer = time.time()
            os.utime(ods, (older, older))
            os.utime(xlsx, (newer, newer))
            cat = FormsCatalog(folder)
            self.assertEqual(cat.programs_workbook_raw().suffix.lower(), ".ods")
            os.utime(ods, (newer + 10, newer + 10))
            self.assertEqual(cat.programs_workbook_raw().suffix.lower(), ".ods")

    def test_export_odt_as_docx_helper_exists(self) -> None:
        from bundle_integration import export_odt_as_docx

        self.assertTrue(callable(export_odt_as_docx))

    def test_controller_save_docx_keeps_docx_suffix(self) -> None:
        from employees_io import EmployeeRecord
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService

        emp = EmployeeRecord(fio="Тестов Т.Т.", profession="Инженер")
        ctrl = ProtocolMvpController(
            employees=[emp],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        ctrl.select_employees([emp])
        ctrl.set_protocol_no("1")
        ctrl.set_date("26.11.2026")
        ctrl.set_program_keys(["B"])
        ctrl.build_preview()

        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / "protocol.docx"
            fake_docx = Path(tmp) / "converted.docx"
            fake_docx.write_bytes(b"PK\x03\x04docx-fake")

            def _fake_convert(src: Path, dest: Path | None = None) -> Path:
                out = Path(dest) if dest is not None else src.with_suffix(".docx")
                out.write_bytes(fake_docx.read_bytes())
                return out

            with patch(
                "ui_pyside6.app.mvp_controller.export_odt_as_docx",
                side_effect=_fake_convert,
            ):
                saved = ctrl.save_docx(target)
            self.assertEqual(saved.suffix.lower(), ".docx")
            self.assertTrue(saved.is_file())

    def test_save_docx_falls_back_to_docx_template_without_office(self) -> None:
        """Без LibreOffice/Word: заполнение имеющегося .docx-шаблона (python-docx)."""
        from bundle_integration import BundleOfficeConvertError
        from employees_io import EmployeeRecord
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService

        emp = EmployeeRecord(fio="Тестов Т.Т.", profession="Инженер")
        ctrl = ProtocolMvpController(
            employees=[emp],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        ctrl.select_employees([emp])
        ctrl.set_protocol_no("3")
        ctrl.set_date("30.11.2026")
        ctrl.set_program_keys(["B"])

        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / "out.docx"
            with patch(
                "ui_pyside6.app.mvp_controller.export_odt_as_docx",
                side_effect=BundleOfficeConvertError("нет soffice"),
            ):
                saved = ctrl.save_docx(target)
            self.assertEqual(saved, target.resolve())
            self.assertTrue(saved.is_file())
            self.assertGreater(saved.stat().st_size, 1000)

    def test_recovery_prefers_odt_and_soft_missing_word_docs(self) -> None:
        src = (ROOT / "ProtocolOHT_next" / "protocol_recovery.py").read_text(
            encoding="utf-8"
        )
        self.assertIn("default_protocol.odt", src)
        self.assertIn("_recovery_search_roots", src)
        self.assertIn("RECOVERY_OPTIONAL_WORD_FILENAMES", src)
        self.assertIn("LibreOffice", src)

    def test_main_window_save_offers_odt_and_docx(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py"
        ).read_text(encoding="utf-8")
        self.assertIn("*.odt", src)
        self.assertIn("*.docx", src)
        self.assertIn("_on_save_protocol", src)


if __name__ == "__main__":
    unittest.main()
