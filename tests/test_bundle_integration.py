# -*- coding: utf-8 -*-
"""Интеграция с файлами bundle/ (.odt, .ods)."""

from __future__ import annotations

import unittest
from pathlib import Path

try:
    from _bootstrap import setup_main_project_paths
except ImportError:
    from tests._bootstrap import setup_main_project_paths

setup_main_project_paths()

import subprocess
import sys
import tempfile
from unittest.mock import patch

from bundle_integration import (
    find_bundle_asset,
    resolve_docx_template_path,
    resolve_openpyxl_workbook_path,
    subprocess_no_window_kwargs,
)


def _workbook_path_for_openpyxl(path: Path) -> Path:
    from bundle_integration import BundleOfficeConvertError

    try:
        return resolve_openpyxl_workbook_path(path)
    except BundleOfficeConvertError as e:
        raise RuntimeError(str(e)) from e


class TestBundleIntegration(unittest.TestCase):
    def test_find_bundle_odt_and_ods(self) -> None:
        root = Path(__file__).resolve().parents[1]
        bundle = root / "bundle"
        if not bundle.is_dir():
            self.skipTest("нет каталога bundle/")
        odt_only = find_bundle_asset("default_protocol", ".odt")
        if (bundle / "default_protocol.odt").is_file():
            self.assertIsNotNone(odt_only)
            self.assertEqual(odt_only.suffix.lower(), ".odt")
        ods = find_bundle_asset("Data_base", ".xlsx", ".ods")
        if (bundle / "Data_base.ods").is_file():
            self.assertIsNotNone(ods)
            self.assertIn(ods.suffix.lower(), (".xlsx", ".ods"))

    def test_bundle_spreadsheet_resolves_ods(self) -> None:
        root = Path(__file__).resolve().parents[1]
        ods = root / "bundle" / "Programs_base.ods"
        if not ods.is_file():
            self.skipTest("нет Programs_base.ods")
        try:
            resolved = _workbook_path_for_openpyxl(ods)
        except RuntimeError as e:
            err = str(e)
            if "LibreOffice" in err or "AlterOffice" in err or "soffice" in err:
                self.skipTest(err)
            raise
        self.assertTrue(resolved.is_file())
        self.assertEqual(resolved.suffix.lower(), ".xlsx")

    def test_resolve_docx_keeps_docx(self) -> None:
        root = Path(__file__).resolve().parents[1]
        docx = root / "bundle" / "default_protocol.docx"
        if not docx.is_file():
            self.skipTest("нет default_protocol.docx")
        self.assertEqual(resolve_docx_template_path(docx), docx.resolve())

    def test_subprocess_no_window_kwargs_on_windows(self) -> None:
        kwargs = subprocess_no_window_kwargs()
        if sys.platform == "win32":
            self.assertEqual(
                kwargs.get("creationflags"),
                subprocess.CREATE_NO_WINDOW,
            )
        else:
            self.assertEqual(kwargs, {})

    def test_convert_passes_create_no_window(self) -> None:
        if sys.platform != "win32":
            self.skipTest("CREATE_NO_WINDOW только на Windows")
        from bundle_integration import _convert_via_libreoffice

        with tempfile.TemporaryDirectory() as tmp:
            cache = Path(tmp) / "cache"
            cache.mkdir()
            src = Path(tmp) / "sample.ods"
            src.write_bytes(b"ods")

            def _fake_run(cmd, **_kwargs):
                # Последний аргумент — convert_src; soffice пишет {stem}.xlsx в --outdir.
                convert_src = Path(cmd[-1])
                produced = cache / f"{convert_src.stem}.xlsx"
                produced.write_bytes(b"xlsx")
                return subprocess.CompletedProcess(
                    args=cmd, returncode=0, stdout="", stderr=""
                )

            with (
                patch(
                    "bundle_integration.find_office_suite_soffice",
                    return_value="soffice.exe",
                ),
                patch("bundle_integration.office_cache_dir", return_value=cache),
                patch("bundle_integration.subprocess.run", side_effect=_fake_run) as run_mock,
            ):
                result = _convert_via_libreoffice(src, "xlsx")
                self.assertTrue(result.is_file())
                self.assertEqual(
                    run_mock.call_args.kwargs.get("creationflags"),
                    subprocess.CREATE_NO_WINDOW,
                )


if __name__ == "__main__":
    unittest.main()
