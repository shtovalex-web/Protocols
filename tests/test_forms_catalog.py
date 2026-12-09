# -*- coding: utf-8 -*-
"""Каталог ui_pyside6/Формы: ODF-шаблоны для Linux без MS Office."""

from __future__ import annotations

import ast
import tempfile
import unittest
from pathlib import Path
from unittest import mock

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestFormsCatalog(unittest.TestCase):
    def test_module_has_no_tkinter_import(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "services" / "forms_catalog.py").read_text(
            encoding="utf-8"
        )
        tree = ast.parse(src)
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    self.assertFalse(
                        alias.name == "tkinter" or alias.name.startswith("tkinter."),
                    )
            if isinstance(node, ast.ImportFrom) and node.module:
                self.assertFalse(
                    node.module == "tkinter" or node.module.startswith("tkinter."),
                )

    def test_default_forms_dir_contains_odf_assets(self) -> None:
        from ui_pyside6.app import APP_PACKAGE_VERSION
        from ui_pyside6.app.services.forms_catalog import FormsCatalog, bundled_forms_dir

        bundled = bundled_forms_dir()
        self.assertEqual(bundled.name, APP_PACKAGE_VERSION)
        cat = FormsCatalog(bundled)
        self.assertTrue(cat.forms_dir.is_dir())
        self.assertEqual(cat.employees_workbook_raw().suffix.lower(), ".ods")
        prog = cat.programs_workbook_raw()
        self.assertIn(prog.suffix.lower(), {".ods", ".xlsx"})
        self.assertTrue(
            prog.stem.lower() in {"programs_base", "programs_base_ot"},
            msg=prog.name,
        )
        # Минтруд — Excel (не ODS)
        self.assertEqual(cat.mintrud_template_raw().suffix.lower(), ".xlsx")
        self.assertEqual(
            cat.protocol_template_raw(technical=False).suffix.lower(), ".odt"
        )
        self.assertEqual(
            cat.protocol_template_raw(technical=True).suffix.lower(), ".odt"
        )

    def test_employees_accepts_xlsx_prefers_ods(self) -> None:
        from ui_pyside6.app.services.forms_catalog import FormsCatalog, FormsCatalogError

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            cat = FormsCatalog(root)
            with self.assertRaises(FormsCatalogError):
                cat.employees_workbook_raw()
            (root / "Data_base.xlsx").write_bytes(b"PK\x03\x04fake")
            self.assertEqual(cat.employees_workbook_raw().suffix.lower(), ".xlsx")
            (root / "Data_base.ods").write_bytes(b"PK\x03\x04ods")
            self.assertEqual(cat.employees_workbook_raw().suffix.lower(), ".ods")

    def test_resolve_spreadsheet_uses_bundle_converter(self) -> None:
        from ui_pyside6.app.services.forms_catalog import FormsCatalog

        cat = FormsCatalog()
        raw = cat.employees_workbook_raw()
        self.assertEqual(raw.suffix.lower(), ".ods")
        with mock.patch(
            "ui_pyside6.app.services.forms_catalog.resolve_openpyxl_workbook_path",
            return_value=Path("cached.xlsx"),
        ) as m:
            resolved = cat.employees_workbook_for_openpyxl()
        self.assertEqual(resolved, Path("cached.xlsx"))
        m.assert_called_once()
        self.assertEqual(m.call_args.args[0], raw)

    def test_mintrud_xlsx_skips_ods_converter(self) -> None:
        from ui_pyside6.app.services.forms_catalog import FormsCatalog

        cat = FormsCatalog()
        raw = cat.mintrud_template_raw()
        self.assertEqual(raw.suffix.lower(), ".xlsx")
        with mock.patch(
            "ui_pyside6.app.services.forms_catalog.resolve_openpyxl_workbook_path",
        ) as m:
            resolved = cat.mintrud_template_for_openpyxl()
        self.assertEqual(resolved, raw.resolve())
        m.assert_not_called()

    def test_protocol_build_service_can_use_forms_odt(self) -> None:
        from ui_pyside6.app.services.forms_catalog import FormsCatalog
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService

        cat = FormsCatalog()
        svc = ProtocolBuildService.from_forms_catalog(cat)
        tpl = svc.default_ot_template()
        # Сырой путь — ODT из Формы/<версия>/
        self.assertEqual(tpl.suffix.lower(), ".odt")
        self.assertEqual(tpl.parent.resolve(), cat.forms_dir.resolve())
        from ui_pyside6.app import APP_PACKAGE_VERSION

        self.assertTrue(
            APP_PACKAGE_VERSION in str(tpl.parent)
            or cat.forms_dir.name == APP_PACKAGE_VERSION
            or (cat.forms_dir / "Data_base.ods").is_file()
        )


if __name__ == "__main__":
    unittest.main()
