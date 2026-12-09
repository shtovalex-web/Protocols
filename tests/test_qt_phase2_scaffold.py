# -*- coding: utf-8 -*-
"""Фаза 2: каркас Qt — меню 1:1, тема из настроек, критерии TRACKING Q01."""

from __future__ import annotations

import unittest
from pathlib import Path

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtPhase2Scaffold(unittest.TestCase):
    def test_migration_plan_marks_phase2_done(self) -> None:
        text = (ROOT / "ui_pyside6" / "docs" / "MIGRATION_PLAN.md").read_text(
            encoding="utf-8"
        )
        self.assertIn("### Фаза 2 — Каркас Qt", text)
        # После заголовка фазы 2 должен быть статус готовности
        after = text.split("### Фаза 2 — Каркас Qt", 1)[1]
        before_next = after.split("### Фаза 3", 1)[0]
        self.assertIn("✅", before_next)
        self.assertIn("Вид", before_next)

    def test_main_window_has_view_menu(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py").read_text(
            encoding="utf-8"
        )
        self.assertIn('addMenu("Вид")', src)
        self.assertIn("apply_theme", src)
        self.assertIn("set_ui_color_scheme", src)

    def test_theme_maps_scheme_id_to_qss(self) -> None:
        from ui_pyside6.app.theme import qss_name_for_scheme, SCHEME_CHOICES

        self.assertTrue(SCHEME_CHOICES)
        path_name = qss_name_for_scheme("nordic")
        self.assertTrue(path_name.endswith(".qss"))
        qss = ROOT / "ui_pyside6" / "app" / "styles" / path_name
        self.assertTrue(qss.is_file())
        # неизвестная схема → nordic
        self.assertEqual(qss_name_for_scheme("no-such"), qss_name_for_scheme("nordic"))

    def test_q01_tracking_criterion_looks_at_main_window(self) -> None:
        from ui_pyside6.tracking_criteria import CRITERIA

        q01 = next(c for c in CRITERIA if c.item_id == "Q01")
        self.assertTrue(all(fn(ROOT) for fn in q01.checks), "Q01 checks must pass")

    def test_main_entry_applies_scheme_from_settings(self) -> None:
        src = (ROOT / "ui_pyside6" / "app" / "__main__.py").read_text(encoding="utf-8")
        self.assertIn("get_ui_color_scheme", src)
        self.assertIn("apply_theme", src)


if __name__ == "__main__":
    unittest.main()
