# -*- coding: utf-8 -*-
"""run.sh должен запускать Qt из .venv-linux, а не системный Python без PySide6."""

from __future__ import annotations

import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


class TestRunShUsesVenv(unittest.TestCase):
    def test_run_sh_prefers_venv_python_for_qt(self) -> None:
        text = (ROOT / "linux_port" / "run.sh").read_text(encoding="utf-8")
        self.assertIn(".venv-linux/bin/python", text)
        self.assertIn("import PySide6", text)
        # Не должно быть «голого» exec BUILD_PYTHON для Qt без проверки venv
        self.assertRegex(
            text,
            r'VENV_PY=.*\.venv-linux/bin/python|RUN_PY=.*\.venv-linux/bin/python',
        )


if __name__ == "__main__":
    unittest.main()
