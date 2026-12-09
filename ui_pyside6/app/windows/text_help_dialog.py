# -*- coding: utf-8 -*-
"""Просмотр текстовой справки / журнала доработок (только Qt)."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QPlainTextEdit,
    QVBoxLayout,
    QWidget,
)

from app_paths import find_bundle_file
from ui_pyside6.app.widgets.buttons import style_dialog_buttons

_FAQ_NAMES = ("FAQ.md", "FAQ.txt")
_CHANGELOG_NAMES = ("ЖУРНАЛ_ДОРАБОТОК.md",)


def _first_existing(names: tuple[str, ...]) -> Path | None:
    for name in names:
        found = find_bundle_file(name)
        if found is not None:
            return found
    root = Path(__file__).resolve().parents[3]
    for name in names:
        for folder in (root / "bundle", root / "bundle" / "docs", root / "ui_pyside6" / "import" / "data"):
            path = folder / name
            if path.is_file():
                return path
    return None


def resolve_faq_path() -> Path | None:
    """Путь к FAQ.md / FAQ.txt или None."""
    return _first_existing(_FAQ_NAMES)


def resolve_changelog_path() -> Path | None:
    """Путь к журналу доработок или None."""
    return _first_existing(_CHANGELOG_NAMES)


class TextHelpDialog(QDialog):
    """Только чтение: FAQ или журнал доработок."""

    def __init__(
        self,
        *,
        title: str,
        body: str,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle(title)
        self.resize(640, 480)
        root = QVBoxLayout(self)
        edit = QPlainTextEdit()
        edit.setReadOnly(True)
        edit.setPlainText(body)
        root.addWidget(edit, stretch=1)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        style_dialog_buttons(buttons)
        buttons.rejected.connect(self.reject)
        buttons.accepted.connect(self.accept)
        root.addWidget(buttons)

    @classmethod
    def open_faq(cls, parent: QWidget | None = None) -> bool:
        path = resolve_faq_path()
        if path is None:
            return False
        text = path.read_text(encoding="utf-8", errors="replace")
        cls(title="Справка и FAQ", body=text, parent=parent).exec()
        return True

    @classmethod
    def open_changelog(cls, parent: QWidget | None = None) -> bool:
        path = resolve_changelog_path()
        if path is None:
            return False
        text = path.read_text(encoding="utf-8", errors="replace")
        cls(title="Журнал доработок", body=text, parent=parent).exec()
        return True
