# -*- coding: utf-8 -*-
"""Канон форматов Qt: протоколы ODT; Минтруд — Excel+XML (не ODS)."""

from __future__ import annotations

import ast
import unittest
from pathlib import Path

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestOdfExportCanon(unittest.TestCase):
    def test_protocol_build_prefers_odt_not_docx_convert(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "services" / "protocol_build_service.py"
        ).read_text(encoding="utf-8")
        self.assertIn("fill_protocol_odt", src)
        self.assertNotIn("resolve_docx_template_path(path)", src)

    def test_mintrud_service_exports_xlsx_not_ods(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "services" / "mintrud_service.py"
        ).read_text(encoding="utf-8")
        self.assertIn("write_mintrud_template_xlsx", src)
        self.assertNotIn("export_workbook_as_ods", src)
        self.assertIn("xlsx_path", src)
        tree = ast.parse(src)
        self.assertIsNotNone(tree)


if __name__ == "__main__":
    unittest.main()
