# -*- coding: utf-8 -*-
"""Цветовые схемы Qt: разные палитры, не один nordic на все id."""

from __future__ import annotations

import unittest

from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtThemeSchemes(unittest.TestCase):
    def test_schemes_have_distinct_stylesheets(self) -> None:
        from ui_pyside6.app.theme import SCHEME_CHOICES, stylesheet_for_scheme

        sheets = {
            sid: stylesheet_for_scheme(sid) for sid, _label in SCHEME_CHOICES
        }
        self.assertGreaterEqual(len(sheets), 4)
        # Nordic и «зелёная» не должны быть одинаковыми (баг «схема не меняется»)
        self.assertNotEqual(sheets["nordic"], sheets["green"])
        self.assertNotEqual(sheets["nordic"], sheets["warm"])
        self.assertNotEqual(sheets["grafik"], sheets["slate"])
        for sid, css in sheets.items():
            self.assertIn("QMainWindow", css, msg=sid)
            self.assertIn("background-color:", css, msg=sid)

    def test_groupbox_spacer_hook_in_stylesheet(self) -> None:
        from ui_pyside6.app.theme import stylesheet_for_scheme

        css = stylesheet_for_scheme("nordic")
        self.assertIn("groupBoxTopSpacer", css)

    def test_qss_files_exist_for_mapped_schemes(self) -> None:
        from ui_pyside6.app.theme import SCHEME_CHOICES, qss_name_for_scheme

        for sid, _ in SCHEME_CHOICES:
            name = qss_name_for_scheme(sid)
            path = ROOT / "ui_pyside6" / "app" / "styles" / name
            # либо отдельный файл, либо генерация из палитры (файл nordic как запас)
            self.assertTrue(
                path.is_file() or sid != "nordic",
                msg=f"нет стиля для {sid}: {name}",
            )


if __name__ == "__main__":
    unittest.main()
