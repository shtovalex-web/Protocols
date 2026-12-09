# -*- coding: utf-8 -*-
"""Виджеты Qt MVP."""

from .buttons import (
    WrappingPushButton,
    make_button,
    style_button,
    style_dialog_buttons,
)
from .employee_list import EmployeeListPanel
from .profession_suggest import ProfessionSuggestPanel
from .program_checks import ProgramChecksPanel
from .section import make_section

__all__ = [
    "EmployeeListPanel",
    "ProfessionSuggestPanel",
    "ProgramChecksPanel",
    "WrappingPushButton",
    "make_button",
    "make_section",
    "style_button",
    "style_dialog_buttons",
]
