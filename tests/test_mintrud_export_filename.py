# -*- coding: utf-8 -*-
"""Имя файла выгрузки Минтруда: с датой формирования."""

from __future__ import annotations

import unittest
from datetime import date
from pathlib import Path

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestMintrudExportFilename(unittest.TestCase):
    def test_default_name_includes_formation_date(self) -> None:
        from mintrud_export import default_mintrud_export_filename

        name = default_mintrud_export_filename(date(2026, 11, 25))
        self.assertTrue(name.endswith(".xlsx"))
        self.assertIn("20261125", name)
        self.assertTrue(name.startswith("mintrud_shablon_"))

    def test_qt_dialog_uses_dated_suggested_name(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "windows" / "mintrud_dialog.py"
        ).read_text(encoding="utf-8")
        self.assertIn("default_mintrud_export_filename", src)
        self.assertNotIn('"mintrud_export.xlsx"', src)


if __name__ == "__main__":
    unittest.main()
