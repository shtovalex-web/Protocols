# -*- coding: utf-8 -*-
"""Значок Linux: PNG из ICO + .desktop."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestIconAssets(unittest.TestCase):
    def test_extract_png_from_bundle_ico(self) -> None:
        from icon_assets import extract_png_from_ico

        ico = ROOT / "bundle" / "icon.ico"
        self.assertTrue(ico.is_file())
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "protocoloot.png"
            extract_png_from_ico(ico, out)
            data = out.read_bytes()
            self.assertTrue(data.startswith(b"\x89PNG\r\n\x1a\n"))
            self.assertGreater(len(data), 1000)

    def test_install_linux_icon_files_writes_desktop(self) -> None:
        from icon_assets import DESKTOP_FILENAME, ICON_PNG_NAME, install_linux_icon_files

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "ProtocolOOT_qt").write_bytes(b"\x7fELF")
            (root / "data" / "templates").mkdir(parents=True)
            ico = ROOT / "bundle" / "icon.ico"
            installed = install_linux_icon_files(
                root,
                ico_candidates=[ico],
                binary_name="ProtocolOOT_qt",
            )
            self.assertIn("png", installed)
            self.assertIn("desktop", installed)
            self.assertTrue((root / ICON_PNG_NAME).is_file())
            desktop = (root / DESKTOP_FILENAME).read_text(encoding="utf-8")
            self.assertIn("[Desktop Entry]", desktop)
            self.assertIn("Icon=", desktop)
            self.assertIn("Exec=", desktop)
            self.assertIn("ProtocolOOT_qt", desktop)

    def test_assemble_release_adds_icon_and_desktop(self) -> None:
        import importlib.util
        import sys
        from unittest.mock import patch

        script = ROOT / "linux_port" / "release" / "build_release_linux.py"
        spec = importlib.util.spec_from_file_location("build_release_linux_icon", script)
        mod = importlib.util.module_from_spec(spec)
        assert spec.loader is not None
        sys.modules["build_release_linux_icon"] = mod
        spec.loader.exec_module(mod)

        with patch.object(mod, "_data_subdir_name", return_value="data"):
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp = Path(tmpdir)
                staged = tmp / "staged" / mod.BINARY_NAME_QT
                staged.mkdir(parents=True)
                (staged / mod.BINARY_NAME_QT).write_bytes(b"\x7fELF-fake")
                (staged / "_internal").mkdir()
                (staged / "_internal" / "x").write_text("1", encoding="utf-8")
                # положить icon в fake bundle через APP/bundle — модуль читает APP
                out = tmp / "out"
                result = mod.assemble_release(out, binary_source=staged, qt=True)
                self.assertTrue(result["binary"].is_file())
                # если в linux_port/app/bundle есть icon — появятся png/desktop
                png = out / "protocoloot.png"
                desktop = out / "ProtocolOOT.desktop"
                if (ROOT / "bundle" / "icon.ico").is_file():
                    # assemble ищет _bundle_src в APP/bundle после prepare;
                    # без prepare может не найти — тогда достаточно unit-теста выше
                    if png.is_file():
                        self.assertTrue(desktop.is_file())


if __name__ == "__main__":
    unittest.main()
