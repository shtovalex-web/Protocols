# -*- coding: utf-8 -*-
"""Архив tk UI: manifest, tool, обращение/возврат."""

from __future__ import annotations

import json
import unittest

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestTkUiArchive(unittest.TestCase):
    def test_manifest_and_tool_exist(self) -> None:
        self.assertTrue((ROOT / "archive" / "tk_ui" / "MANIFEST.json").is_file())
        self.assertTrue((ROOT / "archive" / "tk_ui" / "loader.py").is_file())
        self.assertTrue((ROOT / "archive" / "tk_ui" / "README.md").is_file())
        self.assertTrue((ROOT / "tools" / "tk_ui_archive.py").is_file())
        self.assertTrue((ROOT / "запуск_tk.bat").is_file())

    def test_manifest_entries_have_paths(self) -> None:
        data = json.loads(
            (ROOT / "archive" / "tk_ui" / "MANIFEST.json").read_text(encoding="utf-8")
        )
        self.assertGreaterEqual(len(data["entries"]), 5)
        ids = {e["id"] for e in data["entries"]}
        self.assertIn("protocol_ui", ids)
        self.assertIn("commission_admin_ui", ids)

    def test_main_supports_protocol_ui_switch(self) -> None:
        src = (ROOT / "main.py").read_text(encoding="utf-8")
        self.assertIn("PROTOCOL_UI", src)
        self.assertIn("main_qt", src)
        self.assertIn("main_tk", src)

    def test_archive_command_status_runs(self) -> None:
        from tools.tk_ui_archive import cmd_status

        self.assertEqual(cmd_status(), 0)


if __name__ == "__main__":
    unittest.main()
