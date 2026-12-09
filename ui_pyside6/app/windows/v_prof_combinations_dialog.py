# -*- coding: utf-8 -*-
"""Диалог совмещений программ «В» (паритет с tk VProfCombinationsDialog)."""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QDialog,
    QDialogButtonBox,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QRadioButton,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)

from ui_pyside6.app.widgets.buttons import style_dialog_buttons
from ui_pyside6.app.widgets.section import make_section
from v_prof_combinations_core import (
    VProfCombinationConfig,
    validate_combination_choice,
)
from v_program_registry_match import norm_profession_key


class VProfCombinationsDialog(QDialog):
    """
    По каждому ФИО: галочки должностей для «В» и радио «основная».
    Accepted → config(); Rejected → None.
    """

    def __init__(
        self,
        groups: list[tuple[str, str, list[str]]],
        *,
        initial_main_by_fio: dict[str, str] | None = None,
        initial_enabled_by_fio: dict[str, frozenset[str]] | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Совмещения — программы «В»")
        self.setMinimumSize(520, 320)
        self.resize(560, 400)
        self._groups = groups
        self._result: VProfCombinationConfig | None = None
        self._checks: dict[tuple[str, str], QCheckBox] = {}
        self._mains: dict[str, QButtonGroup] = {}
        self._main_radios: dict[tuple[str, str], QRadioButton] = {}
        init_main = initial_main_by_fio or {}
        init_enabled = initial_enabled_by_fio or {}

        root = QVBoxLayout(self)
        root.setContentsMargins(16, 16, 16, 12)
        root.setSpacing(12)

        hint = QLabel(
            "Для каждого сотрудника отметьте должности для программ «В» "
            "(шапка и таблица) и выберите основную — она будет в графе "
            "«Должность» протокола для этого человека."
        )
        hint.setWordWrap(True)
        hint.setObjectName("hintLabel")
        root.addWidget(hint)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        body = QWidget()
        body_layout = QVBoxLayout(body)
        body_layout.setContentsMargins(0, 0, 8, 0)
        body_layout.setSpacing(12)

        for fio_key, fio, profs in groups:
            box, box_layout = make_section(fio)
            enabled_set = init_enabled.get(fio_key)
            main_init = (init_main.get(fio_key) or "").strip()
            if not main_init and profs:
                main_init = profs[0]
            group = QButtonGroup(self)
            group.setExclusive(True)
            self._mains[fio_key] = group
            for pr in profs:
                pk = norm_profession_key(pr)
                row = QHBoxLayout()
                row.setSpacing(12)
                chk = QCheckBox(pr)
                enabled = True if enabled_set is None else pk in enabled_set
                chk.setChecked(enabled)
                self._checks[(fio_key, pk)] = chk
                row.addWidget(chk)
                radio = QRadioButton("основная")
                radio.setProperty("profession", pr)
                group.addButton(radio)
                self._main_radios[(fio_key, pk)] = radio
                if norm_profession_key(main_init) == pk:
                    radio.setChecked(True)
                row.addWidget(radio)
                row.addStretch(1)
                box_layout.addLayout(row)
            body_layout.addWidget(box)

        body_layout.addStretch(1)
        scroll.setWidget(body)
        root.addWidget(scroll, stretch=1)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        style_dialog_buttons(buttons)
        buttons.accepted.connect(self._on_ok)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

    def config(self) -> VProfCombinationConfig | None:
        return self._result

    def _on_ok(self) -> None:
        main_by_fio: dict[str, str] = {}
        enabled_by_fio: dict[str, frozenset[str]] = {}
        for fio_key, _fio, _profs in self._groups:
            enabled_keys: set[str] = set()
            for (fk, pk), chk in self._checks.items():
                if fk == fio_key and chk.isChecked():
                    enabled_keys.add(pk)
            main = ""
            for (fk, pk), radio in self._main_radios.items():
                if fk == fio_key and radio.isChecked():
                    main = str(radio.property("profession") or "")
                    break
            main_by_fio[fio_key] = main.strip()
            enabled_by_fio[fio_key] = frozenset(enabled_keys)

        err = validate_combination_choice(
            main_by_fio=main_by_fio,
            enabled_by_fio=enabled_by_fio,
            groups=self._groups,
        )
        if err:
            QMessageBox.warning(self, "Совмещения", err)
            return
        self._result = VProfCombinationConfig(
            main_by_fio=main_by_fio,
            enabled_by_fio=enabled_by_fio,
        )
        self.accept()
