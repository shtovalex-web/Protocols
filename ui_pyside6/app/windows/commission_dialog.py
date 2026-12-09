# -*- coding: utf-8 -*-
"""Окно «Приказ и комиссия» — паритет с tk 1.5.5 (пул komission, профили ОТ/тех)."""

from __future__ import annotations

import sqlite3
from collections.abc import Callable
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QPushButton,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPlainTextEdit,
    QScrollArea,
    QSizePolicy,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from commission_admin import (
    COMMISSION_KIND_OT,
    COMMISSION_KIND_TECH,
    COMMISSION_ORDER_APPROVER_PLACEHOLDER,
    COMMISSION_VENUE_PLACEHOLDER,
    CommissionState,
    delete_commission_profile,
    get_active_commission_profile_name,
    list_commission_profile_names,
    load_commission_profile,
    load_commission_protocol_context_from_db,
    load_commission_state_from_db,
    save_commission_profile,
    save_commission_state_to_db,
    set_active_commission_profile_name,
)
from employees_io import (
    EmployeeExcelError,
    EmployeeRecord,
    employee_unique_key,
    listbox_label_for_employee,
    load_commission_from_excel,
    sort_employees_by_fio_alphabet,
)
from ui_pyside6.app.widgets.buttons import style_button, style_dialog_buttons


class _CommissionKindPanel(QWidget):
    """Одна вкладка: профиль, реквизиты, пул, председатель, члены."""

    def __init__(
        self,
        *,
        kind: str,
        get_excel_path: Callable[[], Path],
        mirror_state: CommissionState | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._kind = kind
        self._get_excel_path = get_excel_path
        self._state = CommissionState()
        self._mirror = mirror_state
        self._build()
        self._load_initial()

    @property
    def state(self) -> CommissionState:
        return self._state

    def _build(self) -> None:
        root = QVBoxLayout(self)
        root.setSpacing(8)
        root.setContentsMargins(8, 8, 8, 8)

        prof_box = QGroupBox("Сохранённая комиссия (название / подразделение)")
        prof_l = QVBoxLayout(prof_box)
        prof_l.setContentsMargins(8, 12, 8, 8)
        self.profile_combo = QComboBox()
        self.profile_combo.setEditable(True)
        self.profile_combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self.profile_combo.currentIndexChanged.connect(self._on_profile_index)
        prof_l.addWidget(self.profile_combo)
        prof_btns = QHBoxLayout()
        btn_load = QPushButton("Загрузить")

        style_button(btn_load)
        btn_load.clicked.connect(self._load_selected_profile)
        btn_del = QPushButton("Удалить профиль")

        style_button(btn_del, "danger")
        btn_del.clicked.connect(self._delete_profile)
        prof_btns.addWidget(btn_load)
        prof_btns.addWidget(btn_del)
        prof_btns.addStretch(1)
        prof_l.addLayout(prof_btns)
        hint = QLabel(
            "Пример названия: «НПС и ЦТТ». Сохранение обновляет выбранный профиль "
            "и подставляет его в протокол."
        )
        hint.setObjectName("hintLabel")
        hint.setWordWrap(True)
        prof_l.addWidget(hint)
        root.addWidget(prof_box)

        form = QFormLayout()
        self.order_no = QLineEdit()
        self.order_date = QLineEdit()
        self.order_date.setPlaceholderText("ДД.ММ.ГГГГ")
        self.order_date.setProperty("role", "date")
        self.venue = QPlainTextEdit()
        self.venue.setFixedHeight(64)
        self.approver = QLineEdit()
        self.approver.setToolTip(
            f"Маркер шаблона {COMMISSION_ORDER_APPROVER_PLACEHOLDER}"
        )
        form.addRow("№ приказа о комиссии", self.order_no)
        form.addRow("Дата приказа", self.order_date)
        form.addRow("Подразделение (место проверки)", self.venue)
        form.addRow("Утвердил приказ", self.approver)
        root.addLayout(form)
        markers = QLabel(
            f"Маркеры шаблона: {COMMISSION_VENUE_PLACEHOLDER}, "
            f"{COMMISSION_ORDER_APPROVER_PLACEHOLDER}"
        )
        markers.setObjectName("hintLabel")
        markers.setWordWrap(True)
        root.addWidget(markers)

        pool_hint = QLabel(
            "Кандидаты — лист «komission»: строка 2 — подписи «ФИО»/«Должность»; "
            "с 3-й строки — председатель в A и B, члены в D и E. "
            "В списке — «ФИО — должность», без повторов."
        )
        pool_hint.setObjectName("hintLabel")
        pool_hint.setWordWrap(True)
        root.addWidget(pool_hint)

        self.pool_list = QListWidget()
        self.pool_list.setMinimumHeight(88)
        self.pool_list.setMaximumHeight(140)
        self.pool_list.setSizePolicy(
            QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed
        )
        root.addWidget(self.pool_list)

        pool_btns = QHBoxLayout()
        pool_btns.setSpacing(8)
        btn_refresh = QPushButton("Обновить из ODS")

        style_button(btn_refresh)
        btn_refresh.setToolTip(
            "Перечитать лист komission из файла сотрудников комплекта Qt (.ods)"
        )
        btn_refresh.clicked.connect(self.refresh_pool)
        btn_chair = QPushButton("Назначить председателем")

        style_button(btn_chair)
        btn_chair.clicked.connect(self._set_chair)
        btn_member = QPushButton("Добавить в члены комиссии")

        style_button(btn_member)
        btn_member.clicked.connect(self._add_member)
        for b in (btn_refresh, btn_chair, btn_member):
            b.setSizePolicy(QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Fixed)
            pool_btns.addWidget(b)
        pool_btns.addStretch(1)
        root.addLayout(pool_btns)

        chair_row = QHBoxLayout()
        chair_row.addWidget(QLabel("Председатель комиссии:"))
        self.lbl_chair = QLabel("— не выбран —")
        self.lbl_chair.setWordWrap(True)
        chair_row.addWidget(self.lbl_chair, stretch=1)
        btn_clear_chair = QPushButton("Сбросить")

        style_button(btn_clear_chair)
        btn_clear_chair.clicked.connect(self._clear_chair)
        chair_row.addWidget(btn_clear_chair)
        root.addLayout(chair_row)

        root.addWidget(QLabel("Члены комиссии:"))
        self.members_list = QListWidget()
        self.members_list.setMinimumHeight(72)
        self.members_list.setMaximumHeight(120)
        self.members_list.setSizePolicy(
            QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed
        )
        root.addWidget(self.members_list)
        mem_btns = QHBoxLayout()
        btn_rm = QPushButton("Удалить выбранного из членов")

        style_button(btn_rm, "danger")
        btn_rm.clicked.connect(self._remove_member)
        btn_clear_m = QPushButton("Очистить список членов")

        style_button(btn_clear_m, "danger")
        btn_clear_m.clicked.connect(self._clear_members)
        mem_btns.addWidget(btn_rm)
        mem_btns.addWidget(btn_clear_m)
        mem_btns.addStretch(1)
        root.addLayout(mem_btns)

        btn_save = QPushButton("Сохранить приказ и состав в базу данных")


        style_button(btn_save, "primary")
        btn_save.clicked.connect(self._save_to_db)
        root.addWidget(btn_save)
        root.addStretch(1)

    def _load_initial(self) -> None:
        self._refresh_profile_combo()
        active = get_active_commission_profile_name(self._kind)
        if active and load_commission_profile(active, self._kind):
            self.profile_combo.setEditText(active)
            self._apply_profile(active, show_message=False)
        else:
            self.load_from_db()
        self.refresh_pool(silent=True)

    def _refresh_profile_combo(self) -> None:
        names = list_commission_profile_names(self._kind)
        cur = self.profile_combo.currentText().strip()
        self.profile_combo.blockSignals(True)
        self.profile_combo.clear()
        self.profile_combo.addItems(names)
        if cur:
            self.profile_combo.setEditText(cur)
        self.profile_combo.blockSignals(False)

    def _on_profile_index(self, _idx: int) -> None:
        name = self.profile_combo.currentText().strip()
        if name and name in list_commission_profile_names(self._kind):
            self._apply_profile(name, show_message=False)

    def _apply_profile(self, name: str, *, show_message: bool = True) -> None:
        prof = load_commission_profile(name, self._kind)
        if prof is None:
            if show_message:
                QMessageBox.information(self, "Комиссия", f"Профиль «{name}» не найден.")
            return
        self.order_no.setText(prof["order_no"])
        self.order_date.setText(prof["order_date"])
        self.venue.setPlainText(prof["venue_subdivision"])
        self.approver.setText(prof["order_approver"])
        self._state.chair = prof["chair"]
        self._state.members = list(prof["members"])
        self._refresh_chair_label()
        self._refresh_members_list()
        try:
            save_commission_state_to_db(
                prof["order_no"],
                prof["order_date"],
                prof["chair"],
                prof["members"],
                kind=self._kind,
                venue_subdivision=prof["venue_subdivision"],
                order_approver=prof["order_approver"],
            )
        except sqlite3.Error as err:
            if show_message:
                QMessageBox.critical(self, "База данных", str(err))
            return
        set_active_commission_profile_name(name, kind=self._kind)
        self.profile_combo.setEditText(name)

    def _load_selected_profile(self) -> None:
        name = self.profile_combo.currentText().strip()
        if not name:
            QMessageBox.information(
                self,
                "Комиссия",
                "Выберите или введите название сохранённой комиссии.",
            )
            return
        self._apply_profile(name)

    def _delete_profile(self) -> None:
        name = self.profile_combo.currentText().strip()
        if not name:
            QMessageBox.information(self, "Комиссия", "Выберите профиль для удаления.")
            return
        if (
            QMessageBox.question(
                self, "Комиссия", f"Удалить сохранённый профиль «{name}»?"
            )
            != QMessageBox.StandardButton.Yes
        ):
            return
        try:
            delete_commission_profile(name, self._kind)
        except sqlite3.Error as err:
            QMessageBox.critical(self, "База данных", str(err))
            return
        self.profile_combo.setEditText("")
        self._refresh_profile_combo()

    def load_from_db(self) -> None:
        on, od, chair, members = load_commission_state_from_db(self._kind)
        venue, approver = load_commission_protocol_context_from_db(self._kind)
        self.order_no.setText(on)
        self.order_date.setText(od)
        self.venue.setPlainText(venue)
        self.approver.setText(approver)
        self._state.chair = chair
        self._state.members = list(members)
        self._refresh_chair_label()
        self._refresh_members_list()

    def refresh_pool(self, *, silent: bool = False) -> None:
        try:
            path = self._get_excel_path()
            pool = load_commission_from_excel(path)
            sort_employees_by_fio_alphabet(pool)
            self._state.pool = pool
        except (EmployeeExcelError, OSError, FileNotFoundError) as err:
            self._state.pool = []
            if not silent:
                QMessageBox.critical(self, "Лист комиссии", str(err))
        if self._mirror is not None:
            self._mirror.pool = list(self._state.pool)
        self.pool_list.clear()
        for idx, rec in enumerate(self._state.pool):
            item = QListWidgetItem(listbox_label_for_employee(rec))
            item.setData(int(Qt.ItemDataRole.UserRole), idx)
            self.pool_list.addItem(item)

    def _selected_pool_record(self) -> EmployeeRecord | None:
        item = self.pool_list.currentItem()
        if item is None:
            return None
        idx = item.data(int(Qt.ItemDataRole.UserRole))
        try:
            i = int(idx)
        except (TypeError, ValueError):
            return None
        if 0 <= i < len(self._state.pool):
            return self._state.pool[i]
        return None

    def _refresh_chair_label(self) -> None:
        if self._state.chair is None:
            self.lbl_chair.setText("— не выбран —")
        else:
            self.lbl_chair.setText(listbox_label_for_employee(self._state.chair))

    def _refresh_members_list(self) -> None:
        self.members_list.clear()
        for m in self._state.members:
            self.members_list.addItem(listbox_label_for_employee(m))

    def _strip_members_equal_chair(self) -> None:
        if self._state.chair is None:
            return
        k_ch = employee_unique_key(self._state.chair)
        self._state.members = [
            m for m in self._state.members if employee_unique_key(m) != k_ch
        ]
        self._refresh_members_list()

    def _set_chair(self) -> None:
        cand = self._selected_pool_record()
        if cand is None:
            QMessageBox.information(
                self, "Комиссия", "Выберите строку в списке кандидатов."
            )
            return
        self._state.chair = cand
        self._refresh_chair_label()
        self._strip_members_equal_chair()

    def _add_member(self) -> None:
        cand = self._selected_pool_record()
        if cand is None:
            QMessageBox.information(
                self, "Комиссия", "Выберите строку в списке кандидатов."
            )
            return
        k = employee_unique_key(cand)
        if self._state.chair and employee_unique_key(self._state.chair) == k:
            QMessageBox.information(
                self, "Комиссия", "Этот человек уже назначен председателем."
            )
            return
        if any(employee_unique_key(m) == k for m in self._state.members):
            QMessageBox.information(
                self, "Комиссия", "Этот человек уже в списке членов комиссии."
            )
            return
        self._state.members.append(cand)
        self._refresh_members_list()

    def _remove_member(self) -> None:
        row = self.members_list.currentRow()
        if row < 0:
            QMessageBox.information(
                self, "Комиссия", "Выберите члена комиссии в списке ниже."
            )
            return
        if 0 <= row < len(self._state.members):
            del self._state.members[row]
        self._refresh_members_list()

    def _clear_chair(self) -> None:
        self._state.chair = None
        self._refresh_chair_label()

    def _clear_members(self) -> None:
        self._state.members = []
        self._refresh_members_list()

    def _save_to_db(self) -> None:
        on = self.order_no.text().strip()
        od = self.order_date.text().strip()
        venue = self.venue.toPlainText().strip()
        approver = self.approver.text().strip()
        profile_name = self.profile_combo.currentText().strip()
        if not profile_name:
            profile_name = venue.splitlines()[0].strip() if venue else ""
        if not profile_name:
            QMessageBox.information(
                self,
                "Комиссия",
                "Введите название профиля (подразделение) в поле вверху, "
                "например «НПС и ЦТТ».",
            )
            return
        try:
            save_commission_profile(
                profile_name,
                self._kind,
                order_no=on,
                order_date=od,
                chair=self._state.chair,
                members=self._state.members,
                venue_subdivision=venue,
                order_approver=approver,
            )
            save_commission_state_to_db(
                on,
                od,
                self._state.chair,
                self._state.members,
                kind=self._kind,
                venue_subdivision=venue,
                order_approver=approver,
            )
        except sqlite3.Error as err:
            QMessageBox.critical(self, "База данных", str(err))
            return
        except ValueError as err:
            QMessageBox.warning(self, "Комиссия", str(err))
            return
        self._refresh_profile_combo()
        self.profile_combo.setEditText(profile_name)
        if self._kind == COMMISSION_KIND_TECH:
            msg = f"Профиль «{profile_name}» (тех. вопросы) сохранён."
        else:
            msg = (
                f"Профиль «{profile_name}» и активная комиссия "
                "для протокола сохранены."
            )
        QMessageBox.information(self, "Комиссия", msg)

    def current_venue_approver(self) -> tuple[str, str]:
        return self.venue.toPlainText().strip(), self.approver.text().strip()


class CommissionDialog(QDialog):
    """Две вкладки (ОТ / тех.) как в tk: выбор из пула komission + профили."""

    def __init__(
        self,
        *,
        get_excel_path: Callable[[], Path],
        parent: QWidget | None = None,
        settings_service: object | None = None,
    ) -> None:
        super().__init__(parent)
        # settings_service оставлен для обратной совместимости вызовов
        _ = settings_service
        self.setWindowTitle("Приказ и комиссия")
        self.resize(680, 620)
        self.setMinimumSize(560, 480)
        root = QVBoxLayout(self)
        root.setContentsMargins(10, 10, 10, 10)
        tabs = QTabWidget()
        root.addWidget(tabs, stretch=1)

        self.panel_ot = _CommissionKindPanel(
            kind=COMMISSION_KIND_OT,
            get_excel_path=get_excel_path,
        )
        self.panel_tech = _CommissionKindPanel(
            kind=COMMISSION_KIND_TECH,
            get_excel_path=get_excel_path,
            mirror_state=self.panel_ot.state,
        )
        self.panel_ot._mirror = self.panel_tech.state  # noqa: SLF001 — общий пул
        self.panel_tech.state.pool = list(self.panel_ot.state.pool)
        self.panel_tech.pool_list.clear()
        for idx, rec in enumerate(self.panel_tech.state.pool):
            item = QListWidgetItem(listbox_label_for_employee(rec))
            item.setData(int(Qt.ItemDataRole.UserRole), idx)
            self.panel_tech.pool_list.addItem(item)

        tabs.addTab(self._wrap_scroll(self.panel_ot), "Охрана труда")
        tabs.addTab(self._wrap_scroll(self.panel_tech), "Технич. вопросы")

        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        style_dialog_buttons(buttons)
        buttons.setSizePolicy(
            QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Fixed
        )
        buttons.rejected.connect(self.reject)
        buttons.accepted.connect(self.accept)
        root.addWidget(buttons)

    @staticmethod
    def _wrap_scroll(panel: QWidget) -> QScrollArea:
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        scroll.setWidget(panel)
        return scroll

    def ot_venue_approver(self) -> tuple[str, str]:
        return self.panel_ot.current_venue_approver()
