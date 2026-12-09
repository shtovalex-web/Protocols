# -*- coding: utf-8 -*-
"""Сборка Qt PyInstaller (фаза 5 / Q14) — тонкий PySide6."""

from __future__ import annotations

import importlib.util
import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
BUILD_SCRIPT = ROOT / "build_windows_exe_qt.py"


def _load_build_module():
    spec = importlib.util.spec_from_file_location("build_windows_exe_qt", BUILD_SCRIPT)
    mod = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    sys.modules["build_windows_exe_qt"] = mod
    next_dir = str(ROOT / "ProtocolOHT_next")
    if next_dir not in sys.path:
        sys.path.insert(0, next_dir)
    if str(ROOT) not in sys.path:
        sys.path.insert(0, str(ROOT))
    spec.loader.exec_module(mod)
    return mod


class TestBuildWindowsExeQt(unittest.TestCase):
    def test_script_and_bat_exist(self) -> None:
        self.assertTrue(BUILD_SCRIPT.is_file())
        self.assertTrue((ROOT / "build_windows_exe_qt.bat").is_file())
        self.assertTrue((ROOT / "main_qt.py").is_file())

    def test_pyinstaller_args_slim_pyside6(self) -> None:
        mod = _load_build_module()
        with tempfile.TemporaryDirectory() as tmp:
            args = mod.build_pyinstaller_args(out_dir=Path(tmp))
        joined = " ".join(args)
        self.assertIn("PyInstaller", joined)
        self.assertNotIn("--collect-all=PySide6", args)
        self.assertIn("--hidden-import=PySide6.QtWidgets", args)
        self.assertIn("--exclude-module=PySide6.QtWebEngine", args)
        plugin_datas = mod._pyside6_plugin_datas()
        if plugin_datas:
            self.assertTrue(any("PySide6/plugins/platforms" in a for a in args))
        else:
            # PySide6 без каталога plugins (урезанный wheel / нет libEGL) — в spec пути всё равно есть.
            self.assertIn("plugins/platforms", (ROOT / "protocol_oot_qt.spec").read_text(encoding="utf-8"))
        self.assertIn(str(ROOT / "main_qt.py"), args)
        self.assertIn("--windowed", args)
        self.assertIn("--onedir", args)
        self.assertNotIn("--onefile", args)
        self.assertTrue(any(a.startswith("--add-data=") and "Формы" in a for a in args))
        self.assertNotIn("--collect-all=tkinter", args)
        self.assertNotIn(str(ROOT / "main.py"), args)

    def test_write_spec_creates_protocol_oot_qt_spec(self) -> None:
        mod = _load_build_module()
        with tempfile.TemporaryDirectory() as tmp:
            dest = Path(tmp) / "protocol_oot_qt.spec"
            written = mod.write_spec_file(dest)
            self.assertTrue(written.is_file())
            text = written.read_text(encoding="utf-8")
            self.assertNotIn("collect_all", text)
            self.assertIn("COLLECT", text)
            self.assertIn("exclude_binaries=True", text)
            self.assertIn("PySide6.QtWidgets", text)
            self.assertIn("plugins/platforms", text)
            self.assertIn("main_qt.py", text)
            self.assertIn("Формы", text)

    def test_print_args_json(self) -> None:
        import subprocess

        r = subprocess.run(
            [sys.executable, str(BUILD_SCRIPT), "--print-args"],
            cwd=str(ROOT),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(r.returncode, 0, msg=r.stderr)
        payload = json.loads(r.stdout)
        self.assertIsInstance(payload, list)
        self.assertNotIn("--collect-all=PySide6", payload)
        self.assertIn("--hidden-import=PySide6.QtCore", payload)

    def test_stage_clean_forms_skips_before_edit(self) -> None:
        mod = _load_build_module()
        with tempfile.TemporaryDirectory() as tmp:
            staged = mod._stage_clean_forms_dir(Path(tmp))
            names = {p.name for p in staged.iterdir() if p.is_file()}
        self.assertIn("Data_base.ods", names)
        self.assertIn("Data_base.xlsx", names)
        self.assertIn("Programs_base.ods", names)
        self.assertTrue(names.issubset(mod._FORMS_SHIP_NAMES))
        self.assertNotIn("Data_base_before_edit.xlsx", names)

    def test_stage_clean_forms_empty_data_base_keeps_programs(self) -> None:
        """В поставку — пустой Data_base; Programs_base как в исходниках."""
        from employees_io import load_employees_from_excel
        from openpyxl import Workbook

        mod = _load_build_module()
        src = mod._qt_forms_src()
        src_programs = src / "Programs_base.ods"
        self.assertTrue(src_programs.is_file())
        programs_bytes = src_programs.read_bytes()

        with tempfile.TemporaryDirectory() as tmp:
            # Имитация заполненного исходника: staging всё равно пишет пустой шаблон.
            fake_src = Path(tmp) / "forms_src"
            fake_src.mkdir()
            for name in mod._FORMS_SHIP_NAMES:
                item = src / name
                if item.is_file() and name not in {"Data_base.ods", "Data_base.xlsx"}:
                    (fake_src / name).write_bytes(item.read_bytes())
            wb = Workbook()
            ws = wb.active
            ws.title = "rabotnik"
            ws.append(["№", "Таб", "ФИО", "Подр", "Должн", "СНИЛС"])
            ws.append([1, 1, "Тестов Тест Тестович", "Цех", "Слесарь", "000-000-000 00"])
            wb.save(fake_src / "Data_base.xlsx")
            wb.close()
            (fake_src / "Data_base.ods").write_bytes(b"PK\x03\x04fake-ods-with-pdn")

            original_qt = mod._qt_forms_src
            mod._qt_forms_src = lambda: fake_src
            try:
                staged = mod._stage_clean_forms_dir(Path(tmp) / "stage")
            finally:
                mod._qt_forms_src = original_qt

            staged_data = staged / "Data_base.ods"
            staged_data_xlsx = staged / "Data_base.xlsx"
            staged_programs = staged / "Programs_base.ods"
            self.assertTrue(staged_data.is_file())
            self.assertTrue(staged_data_xlsx.is_file())
            self.assertTrue(staged_programs.is_file())
            self.assertEqual(staged_programs.read_bytes(), programs_bytes)
            shipped = load_employees_from_excel(staged_data)
            shipped_xlsx = load_employees_from_excel(staged_data_xlsx)
            self.assertNotEqual(
                staged_data.read_bytes(),
                b"PK\x03\x04fake-ods-with-pdn",
                msg="Data_base.ods в поставке не должен быть копией с ПДн",
            )
        self.assertEqual(len(shipped), 0)
        self.assertEqual(len(shipped_xlsx), 0)

    def test_clean_runtime_dirt_removes_protocols_db(self) -> None:
        mod = _load_build_module()
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp)
            (out / "protocols.db").write_bytes(b"sqlite")
            (out / ".office_cache").mkdir()
            (out / ".office_cache" / "x.bin").write_bytes(b"1")
            removed = mod._clean_runtime_dirt(out)
            self.assertIn("protocols.db", removed)
            self.assertIn(".office_cache", removed)
            self.assertFalse((out / "protocols.db").exists())


if __name__ == "__main__":
    unittest.main()
