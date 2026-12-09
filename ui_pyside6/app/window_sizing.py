# -*- coding: utf-8 -*-
"""Комфортные размеры окон Qt (в т.ч. Linux, где иначе открываются «сжатыми»)."""

from __future__ import annotations

from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from PySide6.QtWidgets import QWidget

# Минимум и предпочтительный размер главного окна (логические пиксели Qt).
MAIN_MIN_WIDTH = 1000
MAIN_MIN_HEIGHT = 680
MAIN_PREF_WIDTH = 1200
MAIN_PREF_HEIGHT = 800


def apply_high_dpi_rounding_policy() -> None:
    """До создания QApplication: дробный масштаб Linux/Wayland без «крошечных» окон."""
    try:
        from PySide6.QtCore import Qt
        from PySide6.QtWidgets import QApplication
    except ImportError:
        return
    try:
        QApplication.setHighDpiScaleFactorRoundingPolicy(
            Qt.HighDpiScaleFactorRoundingPolicy.PassThrough
        )
    except AttributeError:
        pass


def comfortable_main_size(
    *,
    screen_width: int | None = None,
    screen_height: int | None = None,
) -> tuple[int, int]:
    """Ширина/высота главного окна с учётом доступной области экрана."""
    w = MAIN_PREF_WIDTH
    h = MAIN_PREF_HEIGHT
    if screen_width and screen_width > 0:
        max_w = max(640, screen_width - 40)
        w = min(MAIN_PREF_WIDTH, max(MAIN_MIN_WIDTH, int(screen_width * 0.78)))
        w = min(w, max_w)
    if screen_height and screen_height > 0:
        max_h = max(480, screen_height - 60)
        h = min(MAIN_PREF_HEIGHT, max(MAIN_MIN_HEIGHT, int(screen_height * 0.82)))
        h = min(h, max_h)
    return w, h


def apply_main_window_geometry(window: QWidget) -> None:
    """Минимальный размер + resize/center по availableGeometry (Linux/Windows)."""
    from PySide6.QtWidgets import QApplication

    screen = window.screen()
    if screen is None:
        app = QApplication.instance()
        screen = app.primaryScreen() if app is not None else None
    if screen is None:
        window.setMinimumSize(MAIN_MIN_WIDTH, MAIN_MIN_HEIGHT)
        window.resize(MAIN_PREF_WIDTH, MAIN_PREF_HEIGHT)
        return
    avail = screen.availableGeometry()
    min_w = min(MAIN_MIN_WIDTH, max(640, avail.width() - 40))
    min_h = min(MAIN_MIN_HEIGHT, max(480, avail.height() - 60))
    window.setMinimumSize(min_w, min_h)
    w, h = comfortable_main_size(
        screen_width=avail.width(),
        screen_height=avail.height(),
    )
    window.resize(w, h)
    frame = window.frameGeometry()
    frame.moveCenter(avail.center())
    window.move(frame.topLeft())
