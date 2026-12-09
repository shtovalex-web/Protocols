# -*- coding: utf-8 -*-
"""Единый формат кнопок Qt: QSS + роли primary/secondary/danger."""

from __future__ import annotations

import re
import unittest

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtButtonFormat(unittest.TestCase):
    def test_stylesheet_unified_button_metrics(self) -> None:
        from ui_pyside6.app.theme import stylesheet_for_scheme

        css = stylesheet_for_scheme("nordic")
        block = re.search(r"QPushButton\s*\{([^}]*)\}", css)
        self.assertIsNotNone(block)
        body = block.group(1)
        self.assertIn("padding: 8px 18px", body)
        self.assertIn("min-height: 34px", body)
        self.assertIn("border-radius: 8px", body)
        # Диалоги — компактнее главного окна
        dlg = re.search(
            r"QDialogButtonBox QPushButton\s*\{([^}]*)\}",
            css,
        )
        self.assertIsNotNone(dlg)
        self.assertIn("min-height: 26px", dlg.group(1))
        self.assertIn("QDialog QPushButton", css)
        self.assertIn("QPushButton#primaryButton", css)
        self.assertIn("QPushButton#dangerButton", css)
        self.assertIn("QPushButton:disabled", css)

    def test_style_button_sets_object_name(self) -> None:
        from PySide6.QtWidgets import QApplication, QPushButton

        from ui_pyside6.app.widgets.buttons import style_button

        app = QApplication.instance() or QApplication([])
        btn = QPushButton("Тест")
        style_button(btn, "primary")
        self.assertEqual(btn.objectName(), "primaryButton")
        style_button(btn, "danger")
        self.assertEqual(btn.objectName(), "dangerButton")
        style_button(btn, "secondary")
        self.assertEqual(btn.objectName(), "")
        self.assertIs(app, QApplication.instance())

    def test_settings_no_per_button_min_height(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "windows" / "settings_dialog.py"
        ).read_text(encoding="utf-8")
        self.assertNotIn("setMinimumHeight(34)", src)
        self.assertIn("make_button", src)
        self.assertIn("danger", src)

    def test_main_window_keeps_plain_buttons(self) -> None:
        """Перенос/WrappingPushButton — только настройки; главное окно без make_button."""
        src = (
            ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py"
        ).read_text(encoding="utf-8")
        self.assertNotIn("make_button", src)
        self.assertIn("QPushButton", src)
        self.assertIn("style_button", src)


if __name__ == "__main__":
    unittest.main()
