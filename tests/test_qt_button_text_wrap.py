# -*- coding: utf-8 -*-
"""Перенос текста на кнопках: по словам, по центру, шрифт под размер."""

from __future__ import annotations

import unittest

try:
    from _bootstrap import setup_main_project_paths
except ImportError:
    from tests._bootstrap import setup_main_project_paths

setup_main_project_paths()


class TestQtButtonTextWrap(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        from PySide6.QtWidgets import QApplication

        cls.app = QApplication.instance() or QApplication([])

    def test_wrapping_button_grows_height_for_long_text(self) -> None:
        from ui_pyside6.app.widgets.buttons import WrappingPushButton, style_button

        short = WrappingPushButton("Ок")
        style_button(short)
        short_h = short.sizeHintForWidth(120).height()

        long = WrappingPushButton("Сохранить приказ и состав в базу данных")
        style_button(long, "primary")
        hint = long.sizeHintForWidth(160)
        self.assertGreater(hint.height(), short_h)
        self.assertGreaterEqual(hint.height(), 48)

    def test_wrapping_button_alignment_and_flags(self) -> None:
        from PySide6.QtCore import Qt

        from ui_pyside6.app.widgets.buttons import WrappingPushButton

        btn = WrappingPushButton("Длинная подпись кнопки для переноса")
        self.assertTrue(btn.word_wrap_enabled)
        flags = btn.text_draw_flags()
        self.assertTrue(int(flags) & int(Qt.TextFlag.TextWordWrap))
        self.assertTrue(int(flags) & int(Qt.AlignmentFlag.AlignHCenter))
        self.assertTrue(int(flags) & int(Qt.AlignmentFlag.AlignVCenter))

    def test_make_button_returns_wrapping(self) -> None:
        from ui_pyside6.app.widgets.buttons import WrappingPushButton, make_button

        btn = make_button("Вынести листы из Data_base…", role="secondary")
        self.assertIsInstance(btn, WrappingPushButton)

    def test_settings_uses_wrapping_make_button(self) -> None:
        from pathlib import Path

        try:
            from _bootstrap import ROOT
        except ImportError:
            from tests._bootstrap import ROOT

        src = (ROOT / "ui_pyside6/app/windows/settings_dialog.py").read_text(
            encoding="utf-8"
        )
        self.assertIn("make_button", src)
        self.assertNotIn("WrappingPushButton", src)  # через фабрику make_button

    def test_font_shrinks_when_area_is_tight(self) -> None:
        from PySide6.QtCore import QSize
        from PySide6.QtGui import QFont

        from ui_pyside6.app.widgets.buttons import WrappingPushButton, style_button

        btn = WrappingPushButton("Сохранить приказ и состав в базу данных")
        style_button(btn, "primary")
        base = QFont(btn.font())
        base.setPointSize(13)
        btn.setFont(base)
        fitted = btn.fitted_font_for(QSize(100, 34))
        self.assertLessEqual(fitted.pointSize(), base.pointSize())
        self.assertGreaterEqual(fitted.pointSize(), 8)


if __name__ == "__main__":
    unittest.main()
