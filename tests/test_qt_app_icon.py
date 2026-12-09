# -*- coding: utf-8 -*-
"""Значок окна/панели задач Qt = bundle/icon.ico (как у exe)."""

from __future__ import annotations

import os
import unittest
from pathlib import Path

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtAppIcon(unittest.TestCase):
    def test_resolve_icon_path_finds_bundle_ico(self) -> None:
        try:
            from ui_pyside6.app.app_icon import resolve_app_icon_path
        except ImportError as exc:
            self.skipTest(f"PySide6/Qt недоступен: {exc}")

        path = resolve_app_icon_path()
        self.assertIsNotNone(path)
        assert path is not None
        self.assertEqual(path.name, "icon.ico")
        self.assertTrue(path.is_file())
        self.assertTrue((ROOT / "bundle" / "icon.ico").is_file())

    def test_main_and_window_apply_icon(self) -> None:
        main_src = (ROOT / "ui_pyside6" / "app" / "__main__.py").read_text(
            encoding="utf-8"
        )
        self.assertIn("apply_app_icon", main_src)
        win_src = (
            ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py"
        ).read_text(encoding="utf-8")
        self.assertIn("apply_app_icon", win_src)

    def test_window_icon_not_null_when_ico_present(self) -> None:
        try:
            from PySide6.QtWidgets import QApplication
        except ImportError:
            self.skipTest("PySide6 не установлен")

        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from ui_pyside6.app.app_icon import apply_app_icon, resolve_app_icon_path
        from ui_pyside6.app.mvp_controller import ProtocolMvpController
        from ui_pyside6.app.services.protocol_build_service import ProtocolBuildService
        from ui_pyside6.app.windows.main_window import MainWindow

        if resolve_app_icon_path() is None:
            self.skipTest("bundle/icon.ico отсутствует")

        app = QApplication.instance() or QApplication([])
        ctrl = ProtocolMvpController(
            employees=[],
            build_service=ProtocolBuildService.from_forms_catalog(),
        )
        win = MainWindow(controller=ctrl)
        apply_app_icon(app, win)
        self.assertFalse(app.windowIcon().isNull())
        self.assertFalse(win.windowIcon().isNull())
        win.close()


if __name__ == "__main__":
    unittest.main()
