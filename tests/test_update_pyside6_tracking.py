# -*- coding: utf-8 -*-
"""Автообновление статусов ui_pyside6/docs/TRACKING.md по артефактам и после verify."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from tests._bootstrap import ROOT  # noqa: F401 — путь проекта


SAMPLE_TRACKING = """# Трекинг

## B. Миграция PySide6

| ID | Этап | Статус | Артефакт |
|----|------|--------|----------|
| Q00 | Папка + карта | todo | docs |
| Q01 | Каркас QApplication | todo | `app/` |
| Q02 | Сервисы без tk | todo | services |
| Q99 | Без критериев | qt | — |

## D. Журнал правок трекинга

| Дата | Что изменили |
|------|----------------|
| 2026-01-01 | старт |
"""


class TestUpdatePyside6Tracking(unittest.TestCase):
    def test_module_importable(self) -> None:
        from ui_pyside6.tracking_update import apply_tracking_update  # noqa: F401

    def test_promotes_q00_q01_when_scaffold_present(self) -> None:
        from ui_pyside6.tracking_update import apply_tracking_update, parse_status_map

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            tracking = root / "ui_pyside6" / "docs" / "TRACKING.md"
            tracking.parent.mkdir(parents=True)
            tracking.write_text(SAMPLE_TRACKING, encoding="utf-8")

            (root / "ui_pyside6" / "docs" / "FEATURE_MAP_1.5.5.md").write_text("x", encoding="utf-8")
            (root / "ui_pyside6" / "docs" / "MIGRATION_PLAN.md").write_text("x", encoding="utf-8")
            app = root / "ui_pyside6" / "app"
            windows = app / "windows"
            windows.mkdir(parents=True)
            (app / "__main__.py").write_text(
                "from PySide6.QtWidgets import QApplication, QMainWindow\n",
                encoding="utf-8",
            )
            (windows / "main_window.py").write_text(
                'class MainWindow:\n    def __init__(self):\n        self.menu = "Вид"\n',
                encoding="utf-8",
            )

            result = apply_tracking_update(root, tracking_path=tracking, verified=True)
            self.assertTrue(result.changed)
            statuses = parse_status_map(tracking.read_text(encoding="utf-8"))
            self.assertEqual(statuses["Q00"], "done")
            self.assertEqual(statuses["Q01"], "done")
            self.assertEqual(statuses["Q02"], "todo")
            self.assertEqual(statuses["Q99"], "qt")
            text = tracking.read_text(encoding="utf-8")
            self.assertIn("автообновление после проверки", text.lower())

    def test_no_change_without_verified_flag_when_configured(self) -> None:
        """Без verified=True статусы не повышаются (только после проверки)."""
        from ui_pyside6.tracking_update import apply_tracking_update, parse_status_map

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            tracking = root / "ui_pyside6" / "docs" / "TRACKING.md"
            tracking.parent.mkdir(parents=True)
            tracking.write_text(SAMPLE_TRACKING, encoding="utf-8")
            (root / "ui_pyside6" / "docs" / "FEATURE_MAP_1.5.5.md").write_text("x", encoding="utf-8")
            (root / "ui_pyside6" / "docs" / "MIGRATION_PLAN.md").write_text("x", encoding="utf-8")
            app = root / "ui_pyside6" / "app"
            app.mkdir(parents=True)
            (app / "__main__.py").write_text("QMainWindow\n", encoding="utf-8")

            result = apply_tracking_update(root, tracking_path=tracking, verified=False)
            self.assertFalse(result.changed)
            statuses = parse_status_map(tracking.read_text(encoding="utf-8"))
            self.assertEqual(statuses["Q00"], "todo")

    def test_demotes_done_when_evidence_missing(self) -> None:
        from ui_pyside6.tracking_update import apply_tracking_update, parse_status_map

        text = SAMPLE_TRACKING.replace("| Q01 | Каркас QApplication | todo |", "| Q01 | Каркас QApplication | done |")
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            tracking = root / "ui_pyside6" / "docs" / "TRACKING.md"
            tracking.parent.mkdir(parents=True)
            tracking.write_text(text, encoding="utf-8")
            # Q01 evidence отсутствует
            result = apply_tracking_update(root, tracking_path=tracking, verified=True)
            self.assertTrue(result.changed)
            statuses = parse_status_map(tracking.read_text(encoding="utf-8"))
            self.assertEqual(statuses["Q01"], "todo")


if __name__ == "__main__":
    unittest.main()
