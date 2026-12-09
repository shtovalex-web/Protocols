# -*- coding: utf-8 -*-
"""Единый формат кнопок Qt: secondary / primary / danger + перенос текста."""

from __future__ import annotations

from typing import Literal

from PySide6.QtCore import QEvent, QObject, QSize, Qt, QRect
from PySide6.QtGui import (
    QColor,
    QFont,
    QFontMetrics,
    QPainter,
    QResizeEvent,
    QShowEvent,
)
from PySide6.QtWidgets import (
    QDialogButtonBox,
    QPushButton,
    QSizePolicy,
    QStyle,
    QStyleOptionButton,
    QWidget,
)

ButtonRole = Literal["secondary", "primary", "danger"]

_ROLE_OBJECT_NAME: dict[ButtonRole, str] = {
    "secondary": "",
    "primary": "primaryButton",
    "danger": "dangerButton",
}

_DIALOG_ROLE_MAP: dict[QDialogButtonBox.StandardButton, ButtonRole] = {
    QDialogButtonBox.StandardButton.Ok: "primary",
    QDialogButtonBox.StandardButton.Save: "primary",
    QDialogButtonBox.StandardButton.Yes: "primary",
    QDialogButtonBox.StandardButton.Apply: "primary",
    QDialogButtonBox.StandardButton.Open: "primary",
    QDialogButtonBox.StandardButton.Discard: "danger",
    QDialogButtonBox.StandardButton.Abort: "danger",
    QDialogButtonBox.StandardButton.Reset: "danger",
}

_MIN_POINT_SIZE = 8
_DEFAULT_POINT_SIZE = 13
_PAD_X = 18
_PAD_Y = 8
_MIN_BUTTON_HEIGHT = 34


def _text_draw_flags() -> Qt.AlignmentFlag | Qt.TextFlag:
    return (
        Qt.AlignmentFlag.AlignHCenter
        | Qt.AlignmentFlag.AlignVCenter
        | Qt.TextFlag.TextWordWrap
    )


class WrappingPushButton(QPushButton):
    """
    Кнопка с переносом подписи по словам и выравниванием по центру.

    Если при заданной высоте текст не помещается — уменьшает кегль (не ниже 8).
    """

    word_wrap_enabled = True

    def __init__(self, text: str = "", parent: QWidget | None = None) -> None:
        super().__init__(text, parent)
        self.setSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Minimum)
        font = self.font()
        if font.pointSize() <= 0:
            font.setPointSize(_DEFAULT_POINT_SIZE)
            self.setFont(font)

    def text_draw_flags(self) -> Qt.AlignmentFlag | Qt.TextFlag:
        return _text_draw_flags()

    def _contents_rect(self, opt: QStyleOptionButton | None = None) -> QRect:
        option = opt or QStyleOptionButton()
        if opt is None:
            self.initStyleOption(option)
        rect = self.style().subElementRect(
            QStyle.SubElement.SE_PushButtonContents, option, self
        )
        if rect.isNull() or rect.width() < 8:
            return self.rect().adjusted(_PAD_X, _PAD_Y, -_PAD_X, -_PAD_Y)
        return rect

    def fitted_font_for(self, size: QSize) -> QFont:
        """Подобрать кегль под прямоугольник (с переносом по словам)."""
        font = QFont(self.font())
        if font.pointSize() <= 0:
            font.setPointSize(_DEFAULT_POINT_SIZE)
        text = self.text()
        if not text or size.width() < 8 or size.height() < 8:
            return font
        avail = QSize(max(8, size.width() - 2), max(8, size.height() - 2))
        for pt in range(font.pointSize(), _MIN_POINT_SIZE - 1, -1):
            font.setPointSize(pt)
            fm = QFontMetrics(font)
            br = fm.boundingRect(
                0,
                0,
                avail.width(),
                10_000,
                int(self.text_draw_flags()),
                text,
            )
            if br.height() <= avail.height() and br.width() <= avail.width() + 2:
                return font
        font.setPointSize(_MIN_POINT_SIZE)
        return font

    def sizeHintForWidth(self, width: int) -> QSize:
        """Высота подписи при заданной ширине кнопки (с переносом)."""
        w = max(40, width)
        opt = QStyleOptionButton()
        self.initStyleOption(opt)
        # Оценка содержимого: ширина минус поля стиля / padding
        content_w = max(20, w - 2 * _PAD_X - 4)
        font = QFont(self.font())
        if font.pointSize() <= 0:
            font.setPointSize(_DEFAULT_POINT_SIZE)
        fm = QFontMetrics(font)
        text = self.text() or " "
        br = fm.boundingRect(
            0,
            0,
            content_w,
            10_000,
            int(self.text_draw_flags()),
            text,
        )
        h = max(_MIN_BUTTON_HEIGHT, br.height() + 2 * _PAD_Y + 4)
        return QSize(w, h)

    def sizeHint(self) -> QSize:
        width = self.width() if self.width() > 40 else super().sizeHint().width()
        width = max(width, 80)
        return self.sizeHintForWidth(width)

    def minimumSizeHint(self) -> QSize:
        hint = self.sizeHintForWidth(max(80, self.width() or 120))
        return QSize(60, hint.height())

    def paintEvent(self, event) -> None:  # noqa: N802 — Qt API
        del event
        opt = QStyleOptionButton()
        self.initStyleOption(opt)
        text = opt.text
        opt.text = ""
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)
        self.style().drawControl(
            QStyle.ControlElement.CE_PushButton, opt, painter, self
        )
        rect = self._contents_rect(opt)
        font = self.fitted_font_for(rect.size())
        painter.setFont(font)
        # QSS color не всегда попадает в palette при своей отрисовке текста
        if not self.isEnabled():
            pen = opt.palette.color(
                opt.palette.ColorGroup.Disabled,
                opt.palette.ColorRole.ButtonText,
            )
        elif self.objectName() in ("primaryButton", "dangerButton"):
            pen = QColor("#FFFFFF")
        else:
            pen = self.palette().color(self.foregroundRole())
        painter.setPen(pen)
        painter.drawText(rect, int(self.text_draw_flags()), text)

    def resizeEvent(self, event: QResizeEvent) -> None:  # noqa: N802
        super().resizeEvent(event)
        self.updateGeometry()

    def showEvent(self, event: QShowEvent) -> None:  # noqa: N802
        super().showEvent(event)
        self.updateGeometry()


class _FontFitFilter(QObject):
    """Для стандартных кнопок диалога: уменьшить кегль, если подпись не входит."""

    def eventFilter(self, watched: QObject, event: QEvent) -> bool:
        if isinstance(watched, QPushButton) and event.type() in (
            QEvent.Type.Resize,
            QEvent.Type.Show,
        ):
            if isinstance(watched, WrappingPushButton):
                return False
            _fit_single_line_font(watched)
        return False


_FONT_FIT_FILTER: _FontFitFilter | None = None


def _font_fit_filter() -> _FontFitFilter:
    global _FONT_FIT_FILTER
    if _FONT_FIT_FILTER is None:
        _FONT_FIT_FILTER = _FontFitFilter()
    return _FONT_FIT_FILTER


def _fit_single_line_font(button: QPushButton) -> None:
    text = button.text()
    if not text:
        return
    rect = button.contentsRect().adjusted(6, 2, -6, -2)
    if rect.width() < 12:
        return
    font = QFont(button.font())
    if font.pointSize() <= 0:
        font.setPointSize(_DEFAULT_POINT_SIZE)
    for pt in range(font.pointSize(), _MIN_POINT_SIZE - 1, -1):
        font.setPointSize(pt)
        if QFontMetrics(font).horizontalAdvance(text) <= rect.width():
            if button.font().pointSize() != pt:
                button.setFont(font)
            return
    font.setPointSize(_MIN_POINT_SIZE)
    button.setFont(font)


def style_button(button: QPushButton, role: ButtonRole = "secondary") -> QPushButton:
    """
    Применить роль оформления к кнопке.

    Метрики (высота, padding, радиус) — из QSS; перенос — у WrappingPushButton.
    """
    button.setObjectName(_ROLE_OBJECT_NAME[role])
    button.setMinimumHeight(0)
    pol = button.sizePolicy()
    if isinstance(button, WrappingPushButton):
        button.setSizePolicy(pol.horizontalPolicy(), QSizePolicy.Policy.Minimum)
    elif pol.verticalPolicy() == QSizePolicy.Policy.Preferred:
        button.setSizePolicy(pol.horizontalPolicy(), QSizePolicy.Policy.Fixed)
        button.installEventFilter(_font_fit_filter())
    button.style().unpolish(button)
    button.style().polish(button)
    return button


def make_button(
    text: str,
    *,
    role: ButtonRole = "secondary",
    parent: QWidget | None = None,
    tooltip: str | None = None,
) -> WrappingPushButton:
    """Создать кнопку с единым оформлением и переносом подписи."""
    btn = WrappingPushButton(text, parent)
    if tooltip:
        btn.setToolTip(tooltip)
    return style_button(btn, role)  # type: ignore[return-value]


def style_dialog_buttons(box: QDialogButtonBox) -> QDialogButtonBox:
    """Выровнять кнопки QDialogButtonBox под primary/danger/secondary."""
    for std, role in _DIALOG_ROLE_MAP.items():
        btn = box.button(std)
        if btn is not None:
            style_button(btn, role)
    for btn in box.buttons():
        if not btn.objectName():
            style_button(btn, "secondary")
    return box
