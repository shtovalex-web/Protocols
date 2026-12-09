# -*- coding: utf-8 -*-
"""Окно «О программе» Qt — те же данные, что в tk (protocol_app_info)."""

from __future__ import annotations

import os
import subprocess
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


class TestQtAboutDialog(unittest.TestCase):
    def test_app_version_is_1_6_0(self) -> None:
        next_dir = str(ROOT / "ProtocolOHT_next")
        if next_dir not in sys.path:
            sys.path.insert(0, next_dir)
        if str(ROOT) not in sys.path:
            sys.path.insert(0, str(ROOT))
        from protocol_app_info import APP_FULL_NAME, APP_VERSION

        self.assertEqual(APP_VERSION, "1.6.0")
        self.assertTrue(APP_FULL_NAME.strip())

    def test_protocol_app_info_import_without_tkinter(self) -> None:
        code = r"""
import sys
from pathlib import Path
root = Path(r""" + repr(str(ROOT)) + r""")
sys.path[:0] = [str(root / "ProtocolOHT_next"), str(root)]
from protocol_app_info import APP_VERSION, format_application_about_text
loaded = sorted(m for m in sys.modules if m == "tkinter" or m.startswith("tkinter."))
if loaded:
    raise SystemExit("tkinter loaded: " + ", ".join(loaded))
text = format_application_about_text()
assert APP_VERSION in text
assert "Версия:" in text
print("OK")
"""
        proc = subprocess.run(
            [sys.executable, "-c", code],
            cwd=str(ROOT),
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        self.assertEqual(proc.returncode, 0, msg=proc.stderr or proc.stdout)
        self.assertIn("OK", proc.stdout)

    def test_about_dialog_shows_product_data(self) -> None:
        try:
            from PySide6.QtWidgets import QApplication
        except ImportError:
            self.skipTest("PySide6 не установлен")

        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        if str(ROOT / "ProtocolOHT_next") not in sys.path:
            sys.path.insert(0, str(ROOT / "ProtocolOHT_next"))
        if str(ROOT) not in sys.path:
            sys.path.insert(0, str(ROOT))

        from protocol_app_info import APP_FULL_NAME, APP_VERSION
        from ui_pyside6.app.windows.about_dialog import AboutDialog

        app = QApplication.instance() or QApplication([])
        from PySide6.QtWidgets import QLabel

        dlg = AboutDialog()
        labels = dlg.findChildren(QLabel)
        joined = "\n".join(lb.text() for lb in labels)
        self.assertIn(APP_VERSION, joined)
        self.assertIn(APP_FULL_NAME, joined)
        self.assertNotIn("Qt MVP", joined)
        dlg.close()
        _ = app


if __name__ == "__main__":
    unittest.main()
