# -*- coding: utf-8 -*-
"""Окно «О программе» — те же сведения, что в tk (protocol_app_info)."""

from __future__ import annotations

import re

from PySide6.QtCore import QUrl, Qt
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import QDialog, QDialogButtonBox, QLabel, QVBoxLayout, QWidget

from protocol_app_info import (
    APP_DEVELOPER_CONTACT,
    APP_FULL_NAME,
    APP_VERSION,
    feedback_mailto_url,
    format_application_about_text,
)
from ui_pyside6.app.widgets.buttons import style_dialog_buttons

_EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", re.IGNORECASE)


def _escape(value: str) -> str:
    return (
        value.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _about_html() -> str:
    """HTML для QLabel: текст tk; e-mail — mailto-ссылка."""
    contact = (APP_DEVELOPER_CONTACT or "").strip()
    email_ok = bool(_EMAIL_RE.match(contact))
    parts: list[str] = []
    for i, line in enumerate(format_application_about_text().splitlines()):
        if not line:
            parts.append("<br>")
            continue
        if i == 0:
            parts.append(f"<b>{_escape(line)}</b>")
            continue
        if email_ok and line == f"Контакт: {contact}":
            url = feedback_mailto_url(contact)
            parts.append(
                "Контакт: "
                f'<a href="{_escape(url)}">{_escape(contact)}</a>'
            )
            continue
        parts.append(_escape(line))
    return "<br>".join(parts)


class AboutDialog(QDialog):
    """Сведения о продукте из protocol_app_info (как tk «О программе»)."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("О программе")
        self.resize(460, 280)
        root = QVBoxLayout(self)
        text = QLabel(_about_html())
        text.setObjectName("aboutBody")
        text.setWordWrap(True)
        text.setTextFormat(Qt.TextFormat.RichText)
        text.setTextInteractionFlags(
            Qt.TextInteractionFlag.TextBrowserInteraction
        )
        text.setOpenExternalLinks(False)
        text.linkActivated.connect(self._open_link)
        text.setToolTip(f"{APP_FULL_NAME}\nВерсия: {APP_VERSION}")
        root.addWidget(text)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok)
        style_dialog_buttons(buttons)
        buttons.accepted.connect(self.accept)
        root.addWidget(buttons)

    @staticmethod
    def _open_link(url: str) -> None:
        QDesktopServices.openUrl(QUrl(url))
