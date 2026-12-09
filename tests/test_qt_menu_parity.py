# -*- coding: utf-8 -*-
"""Паритет меню Qt с tk: Администрирование / Минтруд / Вид / Справка."""

from __future__ import annotations

import unittest

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestQtMenuParity(unittest.TestCase):
    def setUp(self) -> None:
        self.src = (
            ROOT / "ui_pyside6" / "app" / "windows" / "main_window.py"
        ).read_text(encoding="utf-8")

    def test_top_level_menus(self) -> None:
        for name in ("Администрирование", "Минтруд", "Вид", "Справка"):
            self.assertIn(f'addMenu("{name}")', self.src)

    def test_admin_items(self) -> None:
        for label in (
            "Настройки и данные…",
            "Приказ и комиссия…",
            "Выгрузка шаблонов восстановления…",
        ):
            self.assertIn(label, self.src)

    def test_mintrud_items(self) -> None:
        for label in (
            "Реквизиты работодателя…",
            "Файл реестра обученных (.xlsx)…",
            "Пересформировать протокол (номера реестра)…",
            "Шаблон для загрузки на сайт…",
        ):
            self.assertIn(label, self.src)

    def test_help_items(self) -> None:
        for label in (
            "Справка и FAQ…",
            "Горячие клавиши…",
            "Журнал доработок…",
            "О программе…",
        ):
            self.assertIn(label, self.src)
        # Автообновление намеренно вне Qt (см. план миграции)
        self.assertNotIn('addAction("Проверить обновления', self.src)

    def test_text_help_dialog_exists(self) -> None:
        import ast

        path = ROOT / "ui_pyside6" / "app" / "windows" / "text_help_dialog.py"
        self.assertTrue(path.is_file())
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            names: list[str] = []
            if isinstance(node, ast.Import):
                names = [a.name for a in node.names]
            elif isinstance(node, ast.ImportFrom) and node.module:
                names = [node.module]
            for name in names:
                self.assertFalse(name == "tkinter" or name.startswith("tkinter."))


if __name__ == "__main__":
    unittest.main()
