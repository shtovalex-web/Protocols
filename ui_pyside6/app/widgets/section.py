# -*- coding: utf-8 -*-
"""Секции UI без клипа содержимого под заголовком QGroupBox (Windows/Fusion)."""

from __future__ import annotations

from PySide6.QtWidgets import QGroupBox, QVBoxLayout, QWidget

GROUP_TOP_SPACER_NAME = "groupBoxTopSpacer"
# Пиксели под title: QSS padding на Win часто не сдвигает детей
GROUP_TOP_SPACER_PX = 14


def make_section(
    title: str,
    parent: QWidget | None = None,
    *,
    top_spacer_px: int = GROUP_TOP_SPACER_PX,
) -> tuple[QGroupBox, QVBoxLayout]:
    """QGroupBox + layout; первым виджетом — распорка, чтобы кнопки не срезались."""
    box = QGroupBox(title, parent)
    layout = QVBoxLayout(box)
    layout.setContentsMargins(10, 12, 10, 10)
    layout.setSpacing(8)
    spacer = QWidget(box)
    spacer.setObjectName(GROUP_TOP_SPACER_NAME)
    spacer.setFixedHeight(max(8, int(top_spacer_px)))
    layout.addWidget(spacer)
    return box, layout
