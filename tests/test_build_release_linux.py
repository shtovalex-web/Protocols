# -*- coding: utf-8 -*-
"""Тест комплекта Linux-сборки (assemble_release)."""

from __future__ import annotations

import importlib.util
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
BUILD_SCRIPT = ROOT / "linux_port" / "release" / "build_release_linux.py"


def _load_build_module():
    spec = importlib.util.spec_from_file_location("build_release_linux", BUILD_SCRIPT)
    mod = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    sys.modules["build_release_linux"] = mod
    spec.loader.exec_module(mod)
    return mod


class TestAssembleReleaseLinux(unittest.TestCase):
    def test_assemble_release_creates_package(self):
        mod = _load_build_module()
        instruction = mod._resolve_instruction_src()
        self.assertTrue(instruction.is_file(), msg=f"Нет инструкции в {BUILD_SCRIPT.parent}")

        with patch.object(mod, "_data_subdir_name", return_value="data"):
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp = Path(tmpdir)
                fake_binary = tmp / "src.bin"
                fake_binary.write_bytes(b"\x7fELF-fake")

                # Qt onedir: каталог ProtocolOOT_qt/ с бинарником внутри
                staged = tmp / "staged" / mod.BINARY_NAME_QT
                staged.mkdir(parents=True)
                (staged / mod.BINARY_NAME_QT).write_bytes(b"\x7fELF-fake")
                (staged / "_internal").mkdir()
                (staged / "_internal" / "marker").write_text("x", encoding="utf-8")

                result = mod.assemble_release(
                    tmp / "out", binary_source=staged, qt=True
                )

                self.assertEqual(result["binary"].name, mod.BINARY_NAME_QT)
                self.assertEqual(result["binary"].read_bytes(), b"\x7fELF-fake")
                self.assertTrue((tmp / "out" / "_internal" / "marker").is_file())
                self.assertTrue(result["instruction"].is_file())
                self.assertEqual(result["instruction"].name, mod.INSTRUCTION_NAME)
                self.assertTrue((result["data"] / "README.txt").is_file())
                self.assertTrue((tmp / "out" / "Protokol" / "README.txt").is_file())
                self.assertTrue((result["data"] / "docs").is_dir())
                self.assertTrue((result["data"] / "templates").is_dir())

    def test_resolve_instruction_prefers_ascii_name(self):
        mod = _load_build_module()
        src = mod._resolve_instruction_src()
        self.assertEqual(src.name, "INSTRUCTION_build_folder.txt")

    def test_ensure_pyinstaller_offline_exits_when_missing(self):
        mod = _load_build_module()
        with patch.object(mod, "_missing_required_imports", return_value=["openpyxl"]):
            with self.assertRaises(SystemExit) as ctx:
                mod.ensure_pyinstaller(offline=True)
            self.assertIn("openpyxl", str(ctx.exception))

    def test_ensure_pyinstaller_skips_pip_when_present(self):
        mod = _load_build_module()
        with patch.object(mod, "_missing_required_imports", return_value=[]):
            with patch.object(mod.subprocess, "check_call") as pip_call:
                mod.ensure_pyinstaller(offline=False)
                pip_call.assert_not_called()


if __name__ == "__main__":
    unittest.main()
