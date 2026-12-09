# -*- coding: utf-8 -*-
"""SettingsService: get/set app_settings без tkinter."""

from __future__ import annotations

import ast
import tempfile
import unittest
from pathlib import Path

try:
    from _bootstrap import (
        ROOT,
        close_tracked_sqlite_connections,
        enable_sqlite_test_tracking,
        setup_main_project_paths,
    )
except ImportError:
    from tests._bootstrap import (
        ROOT,
        close_tracked_sqlite_connections,
        enable_sqlite_test_tracking,
        setup_main_project_paths,
    )

setup_main_project_paths()

from protocol_db import init_protocols_db_file  # noqa: E402


class TestSettingsService(unittest.TestCase):
    def setUp(self) -> None:
        enable_sqlite_test_tracking()
        self._tmp = tempfile.TemporaryDirectory()
        self.db_path = Path(self._tmp.name) / "protocols.db"
        init_protocols_db_file(self.db_path)

    def tearDown(self) -> None:
        close_tracked_sqlite_connections()
        self._tmp.cleanup()

    def test_module_has_no_tkinter_import(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "services" / "settings_service.py"
        ).read_text(encoding="utf-8")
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

    def test_get_default_then_set_roundtrip(self) -> None:
        from ui_pyside6.app.services.settings_service import SettingsService

        svc = SettingsService(self.db_path)
        self.assertEqual(svc.get("missing_key", "fallback"), "fallback")
        svc.set("ui_color_scheme", "nordic")
        self.assertEqual(svc.get("ui_color_scheme"), "nordic")
        svc.set("ui_color_scheme", "slate")
        self.assertEqual(svc.get("ui_color_scheme"), "slate")

    def test_get_many_and_items(self) -> None:
        from ui_pyside6.app.services.settings_service import SettingsService

        svc = SettingsService(self.db_path)
        svc.set("a", "1")
        svc.set("b", "2")
        self.assertEqual(svc.get_many(["a", "b", "c"]), {"a": "1", "b": "2", "c": ""})
        items = dict(svc.items())
        self.assertEqual(items.get("a"), "1")
        self.assertEqual(items.get("b"), "2")

    def test_tech_template_helpers(self) -> None:
        from ui_pyside6.app.services.settings_service import SettingsService

        svc = SettingsService(self.db_path)
        self.assertEqual(svc.get_tech_protocol_template_path(), "")
        svc.set_tech_protocol_template_path(r"D:\tpl\tech.docx")
        self.assertEqual(
            svc.get_tech_protocol_template_path(),
            r"D:\tpl\tech.docx",
        )
        self.assertTrue(svc.get_protect_bundle_templates())
        svc.set_protect_bundle_templates(False)
        self.assertFalse(svc.get_protect_bundle_templates())


if __name__ == "__main__":
    unittest.main()
