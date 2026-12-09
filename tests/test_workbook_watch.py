# -*- coding: utf-8 -*-
"""Отслеживание обновлений Data_base / Programs_base при старте."""

from __future__ import annotations

import tempfile
import time
import unittest
from pathlib import Path

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestWorkbookWatch(unittest.TestCase):
    def test_stamp_changes_when_file_updated(self) -> None:
        from ui_pyside6.app.services.workbook_watch import (
            workbook_needs_update_prompt,
            workbook_stamp,
        )

        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "Data_base.xlsx"
            path.write_bytes(b"PK\x03\x04v1")
            stamp1 = workbook_stamp(path)
            self.assertTrue(stamp1)
            self.assertFalse(
                workbook_needs_update_prompt(path, ""),
                msg="первый запуск без метки — без опроса",
            )
            self.assertFalse(workbook_needs_update_prompt(path, stamp1))
            time.sleep(0.02)
            path.write_bytes(b"PK\x03\x04v2-updated")
            stamp2 = workbook_stamp(path)
            self.assertNotEqual(stamp1, stamp2)
            self.assertTrue(workbook_needs_update_prompt(path, stamp1))

    def test_main_window_has_startup_data_bases_prompt(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py").read_text(
            encoding="utf-8"
        )
        self.assertIn("_prompt_data_bases_at_startup", src)
        self.assertIn("workbook_needs_update_prompt", src)


if __name__ == "__main__":
    unittest.main()
