# -*- coding: utf-8 -*-
"""Тест формирования автономного комплекта Linux-сборки."""

from __future__ import annotations

import importlib.util
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))

from pack_linux_build import pack, write_posix_zip  # noqa: E402


class TestPackLinuxBuild(unittest.TestCase):
    def test_pack_creates_build_kit(self):
        if not (ROOT / "linux_port" / "release" / "build_release_linux.py").is_file():
            self.skipTest("нет linux_port/release/")

        with tempfile.TemporaryDirectory(prefix="protocoloot_kit_") as tmpdir:
            out = Path(tmpdir) / "kit"
            try:
                pack(out, skip_prepare=True)
            except SystemExit as e:
                if not (ROOT / "linux_port" / "app" / "main.py").is_file():
                    self.skipTest("нет linux_port/app — выполните prepare.py")
                raise

            self.assertTrue((out / "app" / "main_qt.py").is_file())
            self.assertTrue((out / "app" / "ui_pyside6").is_dir())
            self.assertTrue((out / "release" / "build_release_linux.py").is_file())
            self.assertTrue((out / "check_env.sh").is_file())
            self.assertTrue((out / "build.sh").is_file())
            self.assertTrue((out / "requirements-build.txt").is_file())
            self.assertTrue((out / "VERSION.txt").is_file())
            text = (out / "requirements-build.txt").read_text(encoding="utf-8")
            self.assertIn("-r requirements.txt", text)
            req = (out / "requirements.txt").read_text(encoding="utf-8")
            self.assertIn("PySide6", req)
            for sh in out.glob("*.sh"):
                self.assertNotIn(b"\r", sh.read_bytes(), msg=f"CRLF в {sh.name}")
            self.assertTrue((out / "fix_crlf.py").is_file())
            self.assertTrue((out / "lib" / "sh_common.sh").is_file())
            self.assertTrue(
                (out / "app" / "desktop_updater" / "__init__.py").is_file(),
                msg="desktop_updater обязателен для frozen-сборки (startup_update)",
            )
            spec_qt = (out / "release" / "protocol_oot_linux_qt.spec").read_text(
                encoding="utf-8"
            )
            self.assertIn("main_qt.py", spec_qt)
            self.assertIn("COLLECT", spec_qt)
            self.assertIn("ProtocolOOT_qt", spec_qt)
            self.assertIn("PySide6.QtWidgets", spec_qt)
            # legacy tk spec остаётся в комплекте
            if (out / "release" / "protocol_oot_linux.spec").is_file():
                spec = (out / "release" / "protocol_oot_linux.spec").read_text(
                    encoding="utf-8"
                )
                self.assertIn("desktop_updater", spec)
                # docx_templates/ в git не храним — при локальной сборке копируют из python-docx
                templates = out / "release" / "docx_templates" / "default-header.xml"
                if not templates.is_file():
                    self.skipTest("нет release/docx_templates (не в git; нужны при Linux onefile)")
            wheels = out / "vendor" / "wheels"
            if (ROOT / "linux_port" / "vendor" / "wheels").is_dir() and any(
                (ROOT / "linux_port" / "vendor" / "wheels").glob("*")
            ):
                self.assertTrue(wheels.is_dir(), msg="vendor/wheels должен копироваться в комплект")
                self.assertTrue(any(wheels.glob("*.whl")), msg="ожидались .whl в vendor/wheels")

    def test_write_posix_zip_has_forward_slashes(self):
        import zipfile

        with tempfile.TemporaryDirectory(prefix="protocoloot_zip_") as tmpdir:
            kit = Path(tmpdir) / "kit"
            (kit / "lib").mkdir(parents=True)
            (kit / "app").mkdir(parents=True)
            (kit / "lib" / "sh_common.sh").write_text("echo ok\n", encoding="utf-8", newline="\n")
            (kit / "run.sh").write_text("#!/bin/bash\necho ok\n", encoding="utf-8", newline="\n")
            (kit / "app" / "main_qt.py").write_text("print(1)\n", encoding="utf-8", newline="\n")
            (kit / "release").mkdir(parents=True)
            (kit / "release" / "protocol_oot_linux_qt.spec").write_text(
                "# qt\n", encoding="utf-8", newline="\n"
            )
            zip_path = Path(tmpdir) / "ProtocolOOT_linux_build_test.zip"
            write_posix_zip(kit, zip_path, archive_root="ProtocolOOT_linux_build_test")
            with zipfile.ZipFile(zip_path, "r") as zf:
                names = zf.namelist()
                run_info = zf.getinfo("ProtocolOOT_linux_build_test/run.sh")
                py_info = zf.getinfo("ProtocolOOT_linux_build_test/app/main_qt.py")
            self.assertIn("ProtocolOOT_linux_build_test/lib/sh_common.sh", names)
            self.assertIn("ProtocolOOT_linux_build_test/app/main_qt.py", names)
            self.assertIn(
                "ProtocolOOT_linux_build_test/release/protocol_oot_linux_qt.spec", names
            )
            self.assertFalse(any("\\" in n for n in names))
            # Unix mode в старших 16 битах external_attr; .sh — executable
            run_mode = (run_info.external_attr >> 16) & 0o777
            py_mode = (py_info.external_attr >> 16) & 0o777
            self.assertEqual(run_info.create_system, 3, msg="create_system=Unix")
            self.assertEqual(run_mode & 0o111, 0o111, msg=f"run.sh должен быть +x, mode={oct(run_mode)}")
            self.assertEqual(py_mode & 0o111, 0, msg=f".py не должен быть +x, mode={oct(py_mode)}")


if __name__ == "__main__":
    unittest.main()
