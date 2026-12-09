# -*- coding: utf-8 -*-
"""Поиск soffice: LibreOffice / AlterOffice / переменная окружения."""

from __future__ import annotations

import os
import tempfile
import unittest
from pathlib import Path
from unittest import mock

try:
    from _bootstrap import setup_main_project_paths
except ImportError:
    from tests._bootstrap import setup_main_project_paths

setup_main_project_paths()


class TestOfficeSuiteDiscovery(unittest.TestCase):
    def test_env_protocoloot_soffice_wins(self) -> None:
        from bundle_integration import find_office_suite_soffice

        with tempfile.TemporaryDirectory() as tmp:
            fake = Path(tmp) / "soffice.exe"
            fake.write_text("", encoding="utf-8")
            with mock.patch.dict(os.environ, {"PROTOCOLOOT_SOFFICE": str(fake)}):
                with mock.patch("bundle_integration.shutil.which", return_value=None):
                    found = find_office_suite_soffice()
            self.assertEqual(Path(found).resolve(), fake.resolve())

    def test_alteroffice_aoffice_exe_preferred(self) -> None:
        from bundle_integration import find_office_suite_soffice

        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp) / "AlterOffice"
            exe = base / "program" / "aoffice.exe"
            exe.parent.mkdir(parents=True)
            exe.write_text("", encoding="utf-8")
            with mock.patch.dict(os.environ, {}, clear=False):
                os.environ.pop("PROTOCOLOOT_SOFFICE", None)
                with mock.patch("bundle_integration.shutil.which", return_value=None):
                    with mock.patch("bundle_integration.sys.platform", "win32"):
                        with mock.patch(
                            "bundle_integration._windows_office_suite_bases",
                            return_value=(base,),
                        ):
                            found = find_office_suite_soffice()
            self.assertEqual(Path(found).resolve(), exe.resolve())

    def test_discovers_real_alteroffice_if_installed(self) -> None:
        from bundle_integration import find_office_suite_soffice

        known = Path(r"D:\Program Files\AlterOffice\program\aoffice.exe")
        if not known.is_file():
            self.skipTest("AlterOffice не установлен по D:\\Program Files\\AlterOffice")
        found = find_office_suite_soffice()
        self.assertIsNotNone(found)
        self.assertTrue(Path(found).is_file())
        self.assertIn(Path(found).name.lower(), {"aoffice.exe", "soffice.exe", "aoffice.com"})

    def test_ascii_staging_flag_for_cyrillic_path(self) -> None:
        from bundle_integration import _path_needs_ascii_staging

        self.assertTrue(_path_needs_ascii_staging(Path(r"D:\Проекты\Формы\Data_base.ods")))
        self.assertFalse(_path_needs_ascii_staging(Path(r"D:\temp\Data_base.ods")))

    def test_start_menu_lnk_yields_alteroffice_base(self) -> None:
        from bundle_integration import _bases_from_start_menu_shortcuts

        with tempfile.TemporaryDirectory() as tmp:
            menu = Path(tmp) / "AlterOffice"
            menu.mkdir()
            (menu / "AlterOffice ACell.lnk").write_bytes(b"fake")
            install = Path(tmp) / "CustomInstall" / "AlterOffice"
            target = install / "program" / "acell.exe"
            target.parent.mkdir(parents=True)
            target.write_text("", encoding="utf-8")
            with mock.patch(
                "bundle_integration._resolve_windows_lnk_target",
                return_value=target,
            ):
                bases = _bases_from_start_menu_shortcuts(menu_dirs=(menu,))
            self.assertIn(install.resolve(), [b.resolve() for b in bases])

    def test_real_start_menu_alteroffice_if_present(self) -> None:
        from bundle_integration import (
            _bases_from_start_menu_shortcuts,
            find_office_suite_soffice,
        )

        menu = Path(
            r"C:\ProgramData\Microsoft\Windows\Start Menu\Programs\AlterOffice"
        )
        if not menu.is_dir():
            self.skipTest("нет ярлыков AlterOffice в меню Пуск")
        bases = _bases_from_start_menu_shortcuts(menu_dirs=(menu,))
        self.assertTrue(bases, "ярлыки не разрешились в каталог установки")
        aoffice = bases[0] / "program" / "aoffice.exe"
        self.assertTrue(aoffice.is_file(), f"ожидали {aoffice}")
        found = find_office_suite_soffice()
        self.assertIsNotNone(found)
        self.assertEqual(Path(found).name.lower(), "aoffice.exe")

    def test_convert_missing_suite_mentions_alteroffice(self) -> None:
        from bundle_integration import BundleOfficeConvertError, _convert_via_libreoffice

        with tempfile.TemporaryDirectory() as tmp:
            ods = Path(tmp) / "t.ods"
            ods.write_bytes(b"PK")
            with mock.patch(
                "bundle_integration.find_office_suite_soffice",
                return_value=None,
            ):
                with self.assertRaises(BundleOfficeConvertError) as ctx:
                    _convert_via_libreoffice(ods, "xlsx")
            msg = str(ctx.exception)
            self.assertIn("AlterOffice", msg)
            self.assertIn("LibreOffice", msg)


if __name__ == "__main__":
    unittest.main()
