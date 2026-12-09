# -*- coding: utf-8 -*-
"""При смене APP_PACKAGE_VERSION — новый подкаталог Формы/<версия>/."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest import mock

try:
    from _bootstrap import ROOT, setup_main_project_paths
except ImportError:
    from tests._bootstrap import ROOT, setup_main_project_paths

setup_main_project_paths()


class TestBumpQtFormsVersion(unittest.TestCase):
    def test_ensure_creates_version_dir_from_previous(self) -> None:
        from ui_pyside6.app.services.forms_catalog import ensure_bundled_forms_version

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            old = root / "0.1.0"
            old.mkdir()
            (old / "Data_base.ods").write_bytes(b"PK\x03\x04ods")
            (old / "Programs_base.ods").write_bytes(b"PK\x03\x04ods")
            (old / "default_protocol.odt").write_bytes(b"PK\x03\x04odt")
            created = ensure_bundled_forms_version(
                "0.2.0-mvp",
                forms_root_path=root,
            )
            self.assertEqual(created.name, "0.2.0-mvp")
            self.assertTrue((created / "Data_base.ods").is_file())
            # повторно — без ошибки
            again = ensure_bundled_forms_version("0.2.0-mvp", forms_root_path=root)
            self.assertEqual(again, created)

    def test_tool_module_exists(self) -> None:
        path = ROOT / "tools" / "bump_qt_forms_version.py"
        self.assertTrue(path.is_file())
        src = path.read_text(encoding="utf-8")
        self.assertIn("ensure_bundled_forms_version", src)
        self.assertIn("APP_PACKAGE_VERSION", src)

    def test_bundled_forms_dir_auto_ensures(self) -> None:
        from ui_pyside6.app.services import forms_catalog as fc

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            old = root / "0.1.0"
            old.mkdir()
            (old / "Data_base.ods").write_bytes(b"ods")
            with mock.patch.object(fc, "forms_root", return_value=root):
                with mock.patch.object(fc, "APP_PACKAGE_VERSION", "0.9.9-test"):
                    path = fc.bundled_forms_dir(auto_create=True)
            self.assertEqual(path.name, "0.9.9-test")
            self.assertTrue((path / "Data_base.ods").is_file())


if __name__ == "__main__":
    unittest.main()
