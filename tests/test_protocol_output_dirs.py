# -*- coding: utf-8 -*-
"""Папки Protokol/ и Mintrud/ рядом с данными пользователя (exe)."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

try:
    from _bootstrap import setup_main_project_paths
except ImportError:
    from tests._bootstrap import setup_main_project_paths

setup_main_project_paths()


class TestProtocolOutputDirs(unittest.TestCase):
    def test_protocols_and_mintrud_dirs_created_under_user_dir(self) -> None:
        from protocol_paths import (
            MINTRUD_EXPORT_SUBDIR,
            PROTOCOL_OUTPUT_SUBDIR,
            mintrud_export_output_dir,
            protocols_output_dir,
        )

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            with patch("protocol_paths.application_user_dir", return_value=root):
                p = protocols_output_dir()
                m = mintrud_export_output_dir()
            self.assertEqual(p, root / PROTOCOL_OUTPUT_SUBDIR)
            self.assertEqual(m, root / MINTRUD_EXPORT_SUBDIR)
            self.assertTrue(p.is_dir())
            self.assertTrue(m.is_dir())

    def test_qt_suggest_paths_use_output_dirs(self) -> None:
        """Диалоги Qt должны предлагать путь внутри Protokol/Mintrud."""
        from protocol_paths import (
            mintrud_export_output_dir,
            protocols_output_dir,
        )

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            with patch("protocol_paths.application_user_dir", return_value=root):
                odt = protocols_output_dir() / "protocol.odt"
                from mintrud_export import default_mintrud_export_filename

                xlsx = mintrud_export_output_dir() / default_mintrud_export_filename()
            self.assertEqual(odt.parent.name, "Protokol")
            self.assertEqual(xlsx.parent.name, "Mintrud")
            self.assertTrue(odt.parent.is_dir())
            self.assertTrue(xlsx.parent.is_dir())

    def test_qt_ui_uses_output_dir_helpers(self) -> None:
        """Сохранение ODT/PDF/Минтруд в Qt — через protocols_output_dir / mintrud_export_output_dir."""
        root = Path(__file__).resolve().parents[1]
        main_src = (
            root / "ui_pyside6" / "app" / "windows" / "main_window.py"
        ).read_text(encoding="utf-8")
        mintrud_src = (
            root / "ui_pyside6" / "app" / "windows" / "mintrud_dialog.py"
        ).read_text(encoding="utf-8")
        self.assertIn("protocols_output_dir", main_src)
        self.assertIn("mintrud_export_output_dir", mintrud_src)
        # Не оставлять «голые» имена без папки Protokol/Mintrud
        self.assertNotIn('"protocol.odt"', main_src)
        self.assertNotIn('"protocol.pdf"', main_src)
        self.assertIn("mintrud_export_output_dir() /", mintrud_src)


if __name__ == "__main__":
    unittest.main()
