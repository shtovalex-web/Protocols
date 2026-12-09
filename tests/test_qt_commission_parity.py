# -*- coding: utf-8 -*-
"""Паритет окна «Приказ и комиссия» с tk 1.5.5 (пул + назначение)."""

from __future__ import annotations

import unittest

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtCommissionParity(unittest.TestCase):
    def test_dialog_has_pool_assignment_controls(self) -> None:
        src = (
            ROOT / "ui_pyside6" / "app" / "windows" / "commission_dialog.py"
        ).read_text(encoding="utf-8")
        for needle in (
            "Охрана труда",
            "Технич. вопросы",
            "Назначить председателем",
            "Добавить в члены комиссии",
            "Обновить из ODS",
            "Председатель комиссии",
            "Члены комиссии",
            "Сохранить приказ и состав",
            "Загрузить",
            "Удалить профиль",
            "komission",
        ):
            self.assertIn(needle, src, msg=f"нет «{needle}»")

    def test_commission_dialog_module_no_tkinter(self) -> None:
        import ast

        path = ROOT / "ui_pyside6" / "app" / "windows" / "commission_dialog.py"
        tree = ast.parse(path.read_text(encoding="utf-8"), filename=str(path))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    self.assertNotEqual(alias.name, "tkinter")
            if isinstance(node, ast.ImportFrom) and node.module:
                self.assertFalse(node.module.startswith("tkinter"))
                self.assertNotEqual(node.module, "commission_admin_ui")


if __name__ == "__main__":
    unittest.main()
