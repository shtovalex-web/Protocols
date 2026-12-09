# -*- coding: utf-8 -*-
"""Раскладка комплекта Windows/Linux и размеры окон Qt."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestDistPackageLayout(unittest.TestCase):
    def test_organize_moves_docs_and_templates(self) -> None:
        from dist_package_layout import finalize_release_root, organize_data_dir

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            data = root / "data"
            data.mkdir()
            (data / "FAQ.txt").write_text("faq", encoding="utf-8")
            (data / "ЖУРНАЛ_ДОРАБОТОК.md").write_text("log", encoding="utf-8")
            (data / "icon.ico").write_bytes(b"ico")
            (data / "Шаблон_Минтруд_XSD_УМН.xlsx").write_bytes(b"PK")
            forms = data / "forms_qt" / "0.2.0-mvp"
            forms.mkdir(parents=True)
            (forms / "default_protocol.odt").write_bytes(b"PK")
            counts = organize_data_dir(data)
            self.assertGreaterEqual(counts["docs"], 2)
            self.assertGreaterEqual(counts["templates"], 2)
            self.assertTrue((data / "docs" / "FAQ.txt").is_file())
            self.assertTrue((data / "templates" / "icon.ico").is_file())
            self.assertTrue((forms / "default_protocol.odt").is_file())
            self.assertTrue((data / "README.txt").is_file())

            (root / "_internal").mkdir()
            finalize_release_root(root)
            self.assertTrue((root / "_internal" / "README.txt").is_file())
            self.assertTrue((root / "Protokol" / "README.txt").is_file())
            self.assertTrue((root / "Mintrud" / "README.txt").is_file())

    def test_find_bundle_file_in_docs(self) -> None:
        from app_paths import find_bundle_file

        # В исходниках FAQ лежит в bundle/ или ui_pyside6/import/data
        path = find_bundle_file("FAQ.md") or find_bundle_file("FAQ.txt")
        self.assertIsNotNone(path)
        assert path is not None
        self.assertTrue(path.is_file())

    def test_comfortable_main_size_respects_screen(self) -> None:
        from ui_pyside6.app.window_sizing import (
            MAIN_MIN_HEIGHT,
            MAIN_MIN_WIDTH,
            comfortable_main_size,
        )

        w, h = comfortable_main_size(screen_width=1920, screen_height=1080)
        self.assertGreaterEqual(w, MAIN_MIN_WIDTH)
        self.assertGreaterEqual(h, MAIN_MIN_HEIGHT)
        w2, h2 = comfortable_main_size(screen_width=800, screen_height=600)
        self.assertLessEqual(w2, 800 - 40)
        self.assertLessEqual(h2, 600 - 60)
        self.assertGreaterEqual(w2, 640)
        self.assertGreaterEqual(h2, 480)

    def test_build_scripts_call_finalize(self) -> None:
        win = (ROOT / "build_windows_exe_qt.py").read_text(encoding="utf-8")
        linux = (
            ROOT / "linux_port" / "release" / "build_release_linux.py"
        ).read_text(encoding="utf-8")
        self.assertIn("finalize_release_root", win)
        self.assertIn("finalize_release_root", linux)
        self.assertIn("data/docs/", win)
        self.assertIn("data/docs/", linux)


if __name__ == "__main__":
    unittest.main()
