# -*- coding: utf-8 -*-
"""Главное окно Qt как 1.5.5: без встроенного предпросмотра, поиск V_PROF."""

from __future__ import annotations

import ast
import unittest

from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtMainNoPreviewVProf(unittest.TestCase):
    def test_main_window_has_no_embedded_preview(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py").read_text(
            encoding="utf-8"
        )
        self.assertNotIn('QGroupBox("Предпросмотр")', src)
        self.assertNotIn("preview_edit", src)
        self.assertNotIn("QPlainTextEdit", src)

    def test_main_window_has_v_prof_profession_search(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py").read_text(
            encoding="utf-8"
        )
        self.assertIn("ProfessionSuggestPanel", src)
        self.assertIn("profession_suggest", src)
        self.assertIn("Участник", src)
        suggest = (
            ROOT / "ui_pyside6" / "app" / "widgets" / "profession_suggest.py"
        ).read_text(encoding="utf-8")
        self.assertIn("similar_professions_in_v_prof", suggest)
        self.assertIn("Похожие профессии", suggest)
        self.assertIn("Подставить", suggest)

    def test_section_helper_adds_top_spacer(self) -> None:
        import os

        try:
            from PySide6.QtWidgets import QApplication
        except ImportError:
            self.skipTest("PySide6 не установлен")

        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        app = QApplication.instance() or QApplication([])
        from ui_pyside6.app.widgets.section import GROUP_TOP_SPACER_NAME, make_section

        box, layout = make_section("Тест")
        self.assertGreaterEqual(layout.count(), 1)
        first = layout.itemAt(0).widget()
        self.assertIsNotNone(first)
        assert first is not None
        self.assertEqual(first.objectName(), GROUP_TOP_SPACER_NAME)
        self.assertGreaterEqual(first.minimumHeight(), 10)
        box.deleteLater()
        self.assertIsNotNone(app)

    def test_settings_uses_section_spacer(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "windows" / "settings_dialog.py"
        ).read_text(encoding="utf-8")
        self.assertIn("make_section", src)

    def test_profession_suggest_widget_module(self) -> None:
        path = ROOT / "ui_pyside6" / "app" / "widgets" / "profession_suggest.py"
        self.assertTrue(path.is_file())
        tree = ast.parse(path.read_text(encoding="utf-8"))
        names = {
            node.name
            for node in ast.walk(tree)
            if isinstance(node, ast.ClassDef)
        }
        self.assertIn("ProfessionSuggestPanel", names)


if __name__ == "__main__":
    unittest.main()
