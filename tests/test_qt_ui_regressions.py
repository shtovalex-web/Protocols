# -*- coding: utf-8 -*-
"""Регрессии UI Qt: кнопки/поля, геометрия тех. режима."""

from __future__ import annotations

import re
import unittest

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtUiRegressions(unittest.TestCase):
    def test_qss_button_padding_allows_cyrillic(self) -> None:
        qss = (
            ROOT / "ui_pyside6" / "app" / "styles" / "theme_nordic.qss"
        ).read_text(encoding="utf-8")
        # Главное окно: padding + min-height 34; диалоги — компактнее (26)
        self.assertRegex(qss, r"QPushButton\s*\{[^}]*padding:\s*8px\s+18px")
        self.assertRegex(qss, r"QPushButton\s*\{[^}]*min-height:\s*34px")
        self.assertRegex(
            qss,
            r"QDialogButtonBox QPushButton\s*\{[^}]*min-height:\s*26px",
        )
        self.assertIn("QPushButton#dangerButton", qss)
        self.assertRegex(qss, r"QLineEdit[^\{]*\{[^}]*padding:\s*8px\s+10px")
        self.assertRegex(qss, r"QLineEdit[^\{]*\{[^}]*min-height:\s*28px")
        # Распорка под title GroupBox (клип кнопок на Windows)
        self.assertIn("groupBoxTopSpacer", qss)

    def test_tech_combo_does_not_inflate_window(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py").read_text(
            encoding="utf-8"
        )
        self.assertIn("AdjustToMinimumContentsLengthWithIcon", src)
        self.assertIn("self.resize(locked)", src)

    def test_commission_dialog_uses_scroll(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "windows" / "commission_dialog.py"
        ).read_text(encoding="utf-8")
        self.assertIn("QScrollArea", src)
        self.assertIn("setMaximumHeight(140)", src)

    def test_technical_geometry_keeps_size(self) -> None:
        from ui_pyside6.app.window_geometry import TechnicalGeometryState

        state = TechnicalGeometryState()
        snap = state.enter_technical(
            width=1100,
            height=720,
            splitter_sizes=[400, 700],
        )
        self.assertEqual(snap.width, 1100)
        self.assertEqual(snap.height, 720)
        self.assertLess(snap.splitter_sizes[0], 400)
        back = state.leave_technical(current_width=1100, current_height=720)
        self.assertEqual(back.height, 720)
        self.assertEqual(back.splitter_sizes, [400, 700])

    def test_main_window_does_not_resize_on_tech_toggle(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py").read_text(
            encoding="utf-8"
        )
        start = src.index("def _apply_technical_geometry(")
        end = src.index("\n    def ", start + 1)
        body = src[start:end]
        self.assertNotIn("self.resize(", body)
        self.assertNotIn("self.setGeometry(", body)

    def test_settings_has_data_files_tab(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "windows" / "settings_dialog.py"
        ).read_text(encoding="utf-8")
        self.assertIn("Файлы данных", src)
        self.assertIn("Прочее", src)
        self.assertIn("Файл сотрудников", src)
        self.assertIn("Очистить все журналы", src)


if __name__ == "__main__":
    unittest.main()
