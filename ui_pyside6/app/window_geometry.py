# -*- coding: utf-8 -*-
"""Геометрия главного окна Qt при переключении «технический протокол».

Без Qt/tk: только расчёт размеров (для тестов и MainWindow).
Размер и позиция окна не меняются — иначе на Windows окно «съезжает».
"""

from __future__ import annotations

from dataclasses import dataclass, field


TECH_SPLITTER_LEFT_RATIO = 0.28


@dataclass(frozen=True)
class GeometrySnapshot:
    """Сохранённый или целевой размер окна и сплиттера."""

    width: int
    height: int
    splitter_sizes: list[int] = field(default_factory=list)


@dataclass
class TechnicalGeometryState:
    """Запомнить обычный сплиттер и вернуть его после тех. режима."""

    _saved: GeometrySnapshot | None = None

    @property
    def active(self) -> bool:
        return self._saved is not None

    def enter_technical(
        self,
        *,
        width: int,
        height: int,
        splitter_sizes: list[int],
    ) -> GeometrySnapshot:
        """Сохранить сплиттер; размер окна оставить прежним."""
        if self._saved is None:
            self._saved = GeometrySnapshot(
                width=width,
                height=height,
                splitter_sizes=list(splitter_sizes),
            )
        total = sum(splitter_sizes) if splitter_sizes else width
        left = max(160, int(total * TECH_SPLITTER_LEFT_RATIO))
        right = max(240, total - left)
        return GeometrySnapshot(
            width=width,
            height=height,
            splitter_sizes=[left, right],
        )

    def leave_technical(
        self,
        *,
        current_width: int,
        current_height: int,
    ) -> GeometrySnapshot:
        """Вернуть сохранённый сплиттер; если не было — текущую геометрию."""
        if self._saved is None:
            return GeometrySnapshot(
                width=current_width,
                height=current_height,
                splitter_sizes=[],
            )
        snap = self._saved
        self._saved = None
        return snap
