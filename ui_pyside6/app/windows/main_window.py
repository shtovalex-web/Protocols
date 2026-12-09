# -*- coding: utf-8 -*-
"""Главное окно Qt: вертикальный срез + меню паритета (фаза 4)."""

from __future__ import annotations

import traceback
from pathlib import Path

from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QAction, QActionGroup, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QSizePolicy,
    QSplitter,
    QStatusBar,
    QVBoxLayout,
    QWidget,
)

from employees_io import EmployeeExcelError, format_fio_filename_surname_initials
from protocol_docx import default_protocol_save_filename
from app_paths import application_error_log_path
from protocol_errors import append_error_journal
from protocol_paths import protocols_output_dir
from ui_pyside6.app.mvp_controller import (
    CHECK_TYPE_OPTIONS,
    GRADE_OPTIONS,
    ProtocolMvpController,
    ProtocolMvpError,
)
from ui_pyside6.app.services.forms_catalog import FormsCatalog, FormsCatalogError
from ui_pyside6.app.services.settings_service import SettingsService
from ui_pyside6.app.theme import SCHEME_CHOICES, apply_theme_for_scheme
from ui_pyside6.app.widgets.buttons import style_button
from ui_pyside6.app.widgets.employee_list import EmployeeListPanel
from ui_pyside6.app.widgets.profession_suggest import ProfessionSuggestPanel
from ui_pyside6.app.widgets.program_checks import ProgramChecksPanel
from ui_pyside6.app.widgets.section import make_section
from ui_pyside6.app.window_geometry import TechnicalGeometryState
from ui_pyside6.app.services.trained_registry_service import TrainedRegistryService
from ui_pyside6.app.windows.about_dialog import AboutDialog
from ui_pyside6.app.windows.add_employee_dialog import AddEmployeeDialog
from ui_pyside6.app.windows.archive_dialog import ArchiveDialog
from ui_pyside6.app.windows.commission_dialog import CommissionDialog
from ui_pyside6.app.windows.journal_dialog import JournalDialog
from ui_pyside6.app.windows.mintrud_dialog import MintrudDialog
from ui_pyside6.app.windows.settings_dialog import SettingsDialog
from ui_pyside6.app.windows.text_help_dialog import TextHelpDialog
from ui_pyside6.app.windows.v_prof_combinations_dialog import VProfCombinationsDialog
from ui_pyside6.app.services.employees_service import EmployeesService
from ui_pyside6.app.services.journal_service import JournalService
from v_prof_combinations_core import (
    expand_records_with_fio_professions,
    needs_combinations_dialog,
    professions_by_fio,
)


class MainWindow(QMainWindow):
    """Главный сценарий: Администрирование / Минтруд / Вид / Справка."""

    def __init__(
        self,
        *,
        controller: ProtocolMvpController,
        settings_service: SettingsService | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._ctrl = controller
        self._settings = settings_service or SettingsService()
        self._tech_geometry = TechnicalGeometryState()
        from protocol_app_info import APP_WINDOW_TITLE
        from ui_pyside6.app.app_icon import apply_app_icon

        self.setWindowTitle(APP_WINDOW_TITLE)
        apply_app_icon(window=self)
        from ui_pyside6.app.window_sizing import apply_main_window_geometry

        apply_main_window_geometry(self)
        # Если Data_base / Programs_base лежат у exe — сразу прописать пути
        from ui_pyside6.app.services.user_workbooks import bind_settings_to_beside_exe

        bind_settings_to_beside_exe(self._settings)
        self._apply_path_overrides_from_settings()
        self._build_menu()
        self._build_ui()
        self._bind_keyboard_shortcuts()
        # Сразу перечитать с диска (overrides + сброс кэша) — не ждать F5
        self._invalidate_data_caches()
        self._reload_employees_from_forms()
        self._sync_from_controller()
        self._remember_workbook_stamps()
        QTimer.singleShot(0, self._prompt_data_bases_at_startup)

    def _bind_keyboard_shortcuts(self) -> None:
        """F5 — обновить базы; Ctrl+F — поиск сотрудников (как в tk 1.5.5)."""
        sc_f5 = QShortcut(QKeySequence(Qt.Key.Key_F5), self)
        sc_f5.setObjectName("shortcut_refresh_bases")
        sc_f5.setContext(Qt.ShortcutContext.WindowShortcut)
        sc_f5.activated.connect(self._refresh_data_bases)

        sc_find = QShortcut(QKeySequence.StandardKey.Find, self)
        sc_find.setObjectName("shortcut_focus_employee_search")
        sc_find.setContext(Qt.ShortcutContext.WindowShortcut)
        sc_find.activated.connect(self._focus_employee_search)

    def _focus_employee_search(self) -> None:
        """Ctrl+F: фокус и выделение текста в поле «Поиск» списка сотрудников."""
        edit = self.employee_panel.filter_edit
        edit.setFocus(Qt.FocusReason.ShortcutFocusReason)
        edit.selectAll()

    def _build_menu(self) -> None:
        mbar = self.menuBar()
        assert mbar is not None

        # === Администрирование (как в tk + журнал/архив для Qt) ===
        adm = mbar.addMenu("Администрирование")
        assert adm is not None
        act_settings = adm.addAction("Настройки и данные…")
        assert act_settings is not None
        act_settings.triggered.connect(self._open_settings)
        act_commission = adm.addAction("Приказ и комиссия…")
        assert act_commission is not None
        act_commission.triggered.connect(self._open_commission)
        act_recovery = adm.addAction("Выгрузка шаблонов восстановления…")
        assert act_recovery is not None
        act_recovery.triggered.connect(self._export_recovery_templates)
        adm.addSeparator()
        act_journal = adm.addAction("Журнал протоколов…")
        assert act_journal is not None
        act_journal.triggered.connect(self._open_journal)
        act_archive = adm.addAction("Архив сотрудников…")
        assert act_archive is not None
        act_archive.triggered.connect(self._open_archive)

        # === Минтруд ===
        mintrud = mbar.addMenu("Минтруд")
        assert mintrud is not None
        act_employer = mintrud.addAction("Реквизиты работодателя…")
        assert act_employer is not None
        act_employer.triggered.connect(self._open_mintrud)
        act_pick_reg = mintrud.addAction("Файл реестра обученных (.xlsx)…")
        assert act_pick_reg is not None
        act_pick_reg.triggered.connect(self._pick_trained_registry)
        act_rebuild = mintrud.addAction(
            "Пересформировать протокол (номера реестра)…"
        )
        assert act_rebuild is not None
        act_rebuild.setToolTip(
            "Пересобрать протокол с регистрационными номерами из файла реестра"
        )
        act_rebuild.triggered.connect(self._on_rebuild_from_registry)
        mintrud.addSeparator()
        act_export = mintrud.addAction("Шаблон для загрузки на сайт…")
        assert act_export is not None
        act_export.triggered.connect(self._open_mintrud)

        # === Вид ===
        view = mbar.addMenu("Вид")
        assert view is not None
        schemes = view.addMenu("Цветовая схема")
        assert schemes is not None
        self._scheme_actions = QActionGroup(self)
        self._scheme_actions.setExclusive(True)
        current = self._settings.get_ui_color_scheme()
        for sid, label in SCHEME_CHOICES:
            act = QAction(label, self)
            act.setCheckable(True)
            act.setData(sid)
            if sid == current:
                act.setChecked(True)
            act.triggered.connect(self._on_scheme_action)
            self._scheme_actions.addAction(act)
            schemes.addAction(act)

        # === Справка (автообновление вне scope Qt) ===
        help_m = mbar.addMenu("Справка")
        assert help_m is not None
        act_faq = help_m.addAction("Справка и FAQ…")
        assert act_faq is not None
        act_faq.triggered.connect(self._open_faq)
        act_keys = help_m.addAction("Горячие клавиши…")
        assert act_keys is not None
        act_keys.triggered.connect(self._open_hotkeys)
        act_log = help_m.addAction("Журнал доработок…")
        assert act_log is not None
        act_log.triggered.connect(self._open_changelog)
        act_err = help_m.addAction("Журнал ошибок…")
        assert act_err is not None
        act_err.setToolTip(
            "protocol_errors_journal.txt — сбои UI и необработанные исключения"
        )
        act_err.triggered.connect(self._open_error_journal)
        help_m.addSeparator()
        act_about = help_m.addAction("О программе…")
        assert act_about is not None
        act_about.triggered.connect(self._open_about)

    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        outer = QVBoxLayout(central)
        outer.setContentsMargins(16, 16, 16, 12)
        outer.setSpacing(12)

        splitter = QSplitter(Qt.Orientation.Horizontal)

        left, left_layout = make_section("Сотрудники")
        self.employee_panel = EmployeeListPanel()
        self.employee_panel.filter_changed.connect(self._on_filter)
        self.employee_panel.selection_changed.connect(self._on_selection)
        left_layout.addWidget(self.employee_panel, stretch=1)
        emp_btns = QHBoxLayout()
        emp_btns.setSpacing(8)
        self.btn_refresh_bases = QPushButton("Обновить базы")
        style_button(self.btn_refresh_bases)
        self.btn_refresh_bases.setToolTip(
            "Сотрудники и справочник программ с диска (Data_base / Programs_base). F5."
        )
        self.btn_refresh_bases.clicked.connect(self._refresh_data_bases)
        emp_btns.addWidget(self.btn_refresh_bases)
        self.btn_add_employee = QPushButton("Добавить…")
        style_button(self.btn_add_employee)
        self.btn_add_employee.setToolTip("Новая строка в файле сотрудников (Data_base)")
        self.btn_add_employee.clicked.connect(self._add_employee)
        emp_btns.addWidget(self.btn_add_employee)
        self.btn_archive_selected = QPushButton("В архив…")
        style_button(self.btn_archive_selected)
        self.btn_archive_selected.setToolTip(
            "Перенести выбранных на лист rabotnik_archive"
        )
        self.btn_archive_selected.clicked.connect(self._archive_selected_employees)
        emp_btns.addWidget(self.btn_archive_selected)
        self.btn_open_archive = QPushButton("Архив…")
        style_button(self.btn_open_archive)
        self.btn_open_archive.setToolTip("Восстановление сотрудников из архива")
        self.btn_open_archive.clicked.connect(self._open_archive)
        emp_btns.addWidget(self.btn_open_archive)
        emp_btns.addStretch(1)
        left_layout.addLayout(emp_btns)
        splitter.addWidget(left)

        right = QWidget()
        right_layout = QVBoxLayout(right)
        right_layout.setContentsMargins(0, 0, 0, 0)
        right_layout.setSpacing(12)

        person, person_layout = make_section("Участник")
        person_form = QFormLayout()
        self.fio_edit = QLineEdit()
        self.fio_edit.setReadOnly(True)
        self.fio_edit.setPlaceholderText("Выберите сотрудника в списке слева")
        person_form.addRow("ФИО", self.fio_edit)
        self.profession_edit = QLineEdit()
        self.profession_edit.setPlaceholderText("Должность (поиск по V_PROF)…")
        self.profession_edit.setToolTip(
            "Основная должность для программ «В». Похожие из листа V_PROF — ниже; "
            "«Подставить» или двойной щелчок — как в 1.5.5."
        )
        self.profession_edit.textChanged.connect(self._on_profession_text_changed)
        person_form.addRow("Должность", self.profession_edit)
        person_layout.addLayout(person_form)
        self.profession_suggest = ProfessionSuggestPanel()
        self.profession_suggest.profession_chosen.connect(self._on_profession_chosen)
        person_layout.addWidget(self.profession_suggest)
        right_layout.addWidget(person)

        form, form_layout = make_section("Реквизиты протокола")
        row = QHBoxLayout()
        row.addWidget(QLabel("№"))
        self.protocol_no_edit = QLineEdit()
        self.protocol_no_edit.setMaximumWidth(100)
        self.protocol_no_edit.setToolTip(
            "Номер протокола (без даты). Сохраняется при выходе и после формирования."
        )
        self.protocol_no_edit.editingFinished.connect(self._persist_protocol_no_field)
        row.addWidget(self.protocol_no_edit)
        row.addWidget(QLabel("Дата"))
        self.date_edit = QLineEdit()
        self.date_edit.setProperty("role", "date")
        self.date_edit.setPlaceholderText("ДД.ММ.ГГГГ")
        self.date_edit.setMinimumWidth(120)
        self.date_edit.setMaximumWidth(150)
        row.addWidget(self.date_edit)
        row.addWidget(QLabel("Оценка"))
        self.grade_combo = QComboBox()
        self.grade_combo.setEditable(False)
        self.grade_combo.addItems(list(GRADE_OPTIONS))
        self.grade_combo.setCurrentText(GRADE_OPTIONS[0])
        self.grade_combo.setMinimumWidth(180)
        self.grade_combo.setMaximumWidth(240)
        self.grade_combo.setToolTip(
            "Оценка в протоколе: удовлетворительно или неудовлетворительно (как в 1.5.5)."
        )
        row.addWidget(self.grade_combo)
        row.addWidget(QLabel("Проверка знаний"))
        self.check_type_combo = QComboBox()
        self.check_type_combo.setEditable(False)
        self.check_type_combo.addItems(list(CHECK_TYPE_OPTIONS))
        self.check_type_combo.setCurrentText(CHECK_TYPE_OPTIONS[0])
        self.check_type_combo.setMinimumWidth(120)
        self.check_type_combo.setMaximumWidth(160)
        self.check_type_combo.setToolTip(
            "Тип проверки знаний в протоколе: плановая или внеплановая (как в 1.5.5)."
        )
        row.addWidget(self.check_type_combo)
        row.addStretch(1)
        form_layout.addLayout(row)

        form_layout.addWidget(QLabel("Программы обучения"))
        self.program_panel = ProgramChecksPanel()
        form_layout.addWidget(self.program_panel)

        self.tech_check = QCheckBox("Технич. протокол (лист Tech_V)")
        self.tech_check.setToolTip(
            "Отдельный шаблон tehnicheskiy: программа с листа Tech_V; "
            "реестр Минтруда не используется. Размер окна не меняется — "
            "сжимается только список сотрудников."
        )
        self.tech_check.toggled.connect(self._on_technical_toggled)
        form_layout.addWidget(self.tech_check)

        self.tech_program_label = QLabel("Программа по листу Tech_V:")
        self.tech_program_combo = QComboBox()
        # Длинные названия Tech_V не должны раздувать окно по ширине
        self.tech_program_combo.setSizeAdjustPolicy(
            QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon
        )
        self.tech_program_combo.setMinimumContentsLength(24)
        self.tech_program_combo.setSizePolicy(
            QSizePolicy.Policy.Expanding,
            QSizePolicy.Policy.Fixed,
        )
        self.tech_program_combo.setToolTip(
            "Строки листа Tech_V с наименованием программы (подставляются в ODT)."
        )
        self.tech_program_combo.currentIndexChanged.connect(self._on_tech_program_changed)
        form_layout.addWidget(self.tech_program_label)
        form_layout.addWidget(self.tech_program_combo)
        self.tech_program_label.hide()
        self.tech_program_combo.hide()
        right_layout.addWidget(form)
        right_layout.addStretch(1)

        actions = QHBoxLayout()
        actions.setSpacing(8)
        btn_policy = QSizePolicy(
            QSizePolicy.Policy.Minimum,
            QSizePolicy.Policy.Fixed,
        )
        self.btn_build = QPushButton("Сформировать")
        style_button(self.btn_build, "primary")
        self.btn_build.setToolTip("Собрать протокол (без встроенного предпросмотра)")
        self.btn_build.clicked.connect(self._on_build)
        actions.addWidget(self.btn_build)

        self.btn_save = QPushButton("Сохранить протокол…")
        style_button(self.btn_save)
        self.btn_save.setToolTip(
            "Сохранить протокол: .odt (AlterOffice) или .docx (Word) — "
            "одно содержание"
        )
        self.btn_save.clicked.connect(self._on_save_protocol)
        actions.addWidget(self.btn_save)

        self.btn_pdf = QPushButton("Сохранить PDF…")
        style_button(self.btn_pdf)
        self.btn_pdf.setToolTip("PDF из ODT через AlterOffice / LibreOffice (без Word)")
        self.btn_pdf.clicked.connect(self._on_save_pdf)
        actions.addWidget(self.btn_pdf)

        self.btn_journal = QPushButton("В журнал")
        style_button(self.btn_journal)
        self.btn_journal.setToolTip("Записать протокол в protocols.db")
        self.btn_journal.clicked.connect(self._on_journal)
        actions.addWidget(self.btn_journal)

        self.btn_batch = QPushButton("По одному в папку…")
        style_button(self.btn_batch)
        self.btn_batch.setToolTip(
            "Для каждого выбранного сотрудника — отдельный ODT и запись в журнал"
        )
        self.btn_batch.clicked.connect(self._on_batch)
        actions.addWidget(self.btn_batch)

        self.btn_registry = QPushButton("Из реестра")
        style_button(self.btn_registry)
        self.btn_registry.setToolTip(
            "Пересобрать протокол, подставив номера из файла реестра обученных"
        )
        self.btn_registry.clicked.connect(self._on_rebuild_from_registry)
        actions.addWidget(self.btn_registry)
        for btn in (
            self.btn_build,
            self.btn_save,
            self.btn_pdf,
            self.btn_journal,
            self.btn_batch,
            self.btn_registry,
        ):
            btn.setSizePolicy(btn_policy)
        actions.addStretch(1)
        right_layout.addLayout(actions)

        self._splitter = splitter
        splitter.addWidget(right)
        splitter.setStretchFactor(0, 2)
        splitter.setStretchFactor(1, 3)
        outer.addWidget(splitter, stretch=1)

        status = QStatusBar()
        self.setStatusBar(status)
        self._set_status("Готово к формированию протокола")

    def _sync_from_controller(self) -> None:
        self.employee_panel.set_employees(self._ctrl.employees)
        self.protocol_no_edit.setText(self._ctrl.protocol_no)
        self.date_edit.setText(self._ctrl.date_str)
        g_idx = self.grade_combo.findText(self._ctrl.grade)
        self.grade_combo.setCurrentIndex(g_idx if g_idx >= 0 else 0)
        idx = self.check_type_combo.findText(self._ctrl.check_type)
        self.check_type_combo.setCurrentIndex(idx if idx >= 0 else 0)
        tech = self._ctrl.technical_protocol
        self.tech_check.blockSignals(True)
        self.tech_check.setChecked(tech)
        self.tech_check.blockSignals(False)
        self.program_panel.set_ot_programs_enabled(not tech)
        if not tech:
            self.program_panel.set_selected_keys(self._ctrl.program_keys)
        self._set_tech_widgets_visible(tech)
        self._sync_participant_fields_from_selection()

    def _persist_protocol_no_field(self) -> None:
        """Как в tk: запомнить номер из поля в last_protocol_no.json."""
        self._ctrl.set_protocol_no(self.protocol_no_edit.text())
        self._ctrl.persist_protocol_no()

    def closeEvent(self, event) -> None:  # noqa: N802
        try:
            self._persist_protocol_no_field()
        except Exception:
            pass
        super().closeEvent(event)

    def _apply_form_to_controller(self) -> None:
        self._ctrl.set_filter(self.employee_panel.filter_text())
        self._ctrl.select_employees(self.employee_panel.selected_employees())
        self._ctrl.set_protocol_no(self.protocol_no_edit.text())
        self._ctrl.set_date(self.date_edit.text())
        self._ctrl.set_grade(self.grade_combo.currentText())
        self._ctrl.set_check_type(self.check_type_combo.currentText())
        self._ctrl.set_face_sheet_profession(self.profession_edit.text())
        self._ctrl.set_technical_protocol(self.tech_check.isChecked())
        if self.tech_check.isChecked():
            self._ctrl.select_tech_program(self.tech_program_combo.currentIndex())
            override = self._settings.get_tech_protocol_template_path()
            # Битый путь не блокирует сборку — FormsCatalog подставит комплект
            self._ctrl.set_tech_template_override(override or None)
        else:
            self._ctrl.set_program_keys(self.program_panel.selected_keys())
            self._ctrl.set_tech_template_override(None)
        self._sync_commission_into_controller()

    def _sync_commission_into_controller(self) -> None:
        """Подставить в протокол комиссию ОТ или TECH (председатель / члены)."""
        try:
            from commission_admin import (
                COMMISSION_KIND_OT,
                COMMISSION_KIND_TECH,
                load_commission_protocol_context_from_db,
                load_commission_state_from_db,
            )
        except ImportError:
            commission = self._settings.get_commission_ot()
            self._ctrl.set_commission_fields(
                venue=commission["venue"],
                approver=commission["approver"],
            )
            return
        kind = (
            COMMISSION_KIND_TECH
            if self.tech_check.isChecked()
            else COMMISSION_KIND_OT
        )
        try:
            _on, _od, chair, members = load_commission_state_from_db(kind)
            venue, approver = load_commission_protocol_context_from_db(kind)
        except OSError:
            commission = self._settings.get_commission_ot()
            self._ctrl.set_commission_fields(
                venue=commission["venue"],
                approver=commission["approver"],
            )
            return
        chair_fio = (chair.fio or "").strip() if chair is not None else ""
        members_fio = "\n".join(
            (m.fio or "").strip() for m in members if (m.fio or "").strip()
        )
        if not venue and not approver and kind == COMMISSION_KIND_OT:
            commission = self._settings.get_commission_ot()
            venue = venue or commission["venue"]
            approver = approver or commission["approver"]
        self._ctrl.set_commission_fields(
            venue=venue,
            approver=approver,
            chair_fio=chair_fio,
            members_fio=members_fio,
        )

    def _set_tech_widgets_visible(self, visible: bool) -> None:
        self.tech_program_label.setVisible(visible)
        self.tech_program_combo.setVisible(visible)

    def _reload_tech_programs(self, *, silent: bool = False) -> None:
        try:
            path = self._programs_workbook_path()
            rows = self._ctrl.load_tech_programs_from_workbook(path)
        except (FormsCatalogError, EmployeeExcelError, OSError, FileNotFoundError) as err:
            self.tech_program_combo.clear()
            self._ctrl.set_tech_programs([])
            if not silent:
                self._show_error(err)
            return
        self.tech_program_combo.blockSignals(True)
        self.tech_program_combo.clear()
        for i, row in enumerate(rows):
            label = f"{i + 1}. {row.program_name.strip()}"
            if row.approver.strip():
                label = f"{label} — {row.approver.strip()}"
            self.tech_program_combo.addItem(label)
        self.tech_program_combo.blockSignals(False)
        if rows:
            self.tech_program_combo.setCurrentIndex(0)
            self._ctrl.select_tech_program(0)
        elif not silent:
            QMessageBox.warning(
                self,
                "Лист Tech_V",
                "В файле программ нет строк листа Tech_V с наименованием.\n"
                "Проверьте Programs_base.ods (комплект Формы).",
            )

    def _apply_technical_geometry(self, enabled: bool) -> None:
        """Только сплиттер и компактный список — позицию/размер окна не трогаем."""
        sizes = self._splitter.sizes()
        if enabled:
            snap = self._tech_geometry.enter_technical(
                width=self.width(),
                height=self.height(),
                splitter_sizes=sizes if len(sizes) >= 2 else [400, 700],
            )
            if snap.splitter_sizes:
                self._splitter.setSizes(snap.splitter_sizes)
            self.employee_panel.set_compact(True)
        else:
            snap = self._tech_geometry.leave_technical(
                current_width=self.width(),
                current_height=self.height(),
            )
            if snap.splitter_sizes:
                self._splitter.setSizes(snap.splitter_sizes)
            self.employee_panel.set_compact(False)

    def _on_technical_toggled(self, checked: bool) -> None:
        # Запомнить размер: показ длинного combo не должен «разъехать» окно
        locked = self.size()
        self._ctrl.set_technical_protocol(checked)
        self.program_panel.set_ot_programs_enabled(not checked)
        self._set_tech_widgets_visible(checked)
        if checked:
            self._reload_tech_programs()
        self._sync_commission_into_controller()
        self._apply_technical_geometry(checked)
        if self.size() != locked:
            self.resize(locked)
        mode = "технический" if checked else "охрана труда"
        self._set_status(f"Режим: {mode}")

    def _on_tech_program_changed(self, index: int) -> None:
        if index >= 0:
            self._ctrl.select_tech_program(index)

    def _on_filter(self, text: str) -> None:
        self._ctrl.set_filter(text)

    def _on_selection(self) -> None:
        self._ctrl.select_employees(self.employee_panel.selected_employees())
        self._ctrl.clear_v_prof_combination_config()
        self._sync_participant_fields_from_selection()

    def _ensure_v_prof_combinations(self) -> bool:
        """
        Диалог выбора основной профессии / совмещений.

        Если у выбранного ФИО несколько должностей (в т.ч. две строки в списке) —
        окно открывается при каждом формировании (не только при программе «В»).
        False — пользователь отменил.
        """
        if self.tech_check.isChecked():
            return True
        selected = self.employee_panel.selected_employees()
        if not selected:
            return True
        persons = expand_records_with_fio_professions(
            selected,
            list(self._ctrl.employees),
        )
        if not needs_combinations_dialog(persons):
            self._ctrl.clear_v_prof_combination_config()
            self._ctrl.remember_v_prof_selection_signature(persons)
            return True
        groups = professions_by_fio(persons)
        prev = self._ctrl.v_prof_combination_config
        dlg = VProfCombinationsDialog(
            groups,
            initial_main_by_fio=prev.main_by_fio if prev else None,
            initial_enabled_by_fio=prev.enabled_by_fio if prev else None,
            parent=self,
        )
        if dlg.exec() != dlg.DialogCode.Accepted:
            return False
        result = dlg.config()
        if result is None:
            return False
        self._ctrl.set_v_prof_combination_config(result)
        self._ctrl.remember_v_prof_selection_signature(persons)
        if len(groups) == 1:
            only_key = groups[0][0]
            main_one = result.main_by_fio.get(only_key, "")
            if main_one:
                self.profession_edit.blockSignals(True)
                self.profession_edit.setText(main_one)
                self.profession_edit.blockSignals(False)
                self._ctrl.set_face_sheet_profession(main_one)
                self._refresh_profession_suggest()
        return True

    def _programs_workbook_path(self) -> Path:
        raw = self._settings.get_programs_workbook_override()
        if raw:
            return Path(raw)
        cat = FormsCatalog.for_user_workdir()
        try:
            return cat.programs_workbook_for_openpyxl()
        except FormsCatalogError:
            return cat.programs_workbook_raw()

    def _sync_participant_fields_from_selection(self) -> None:
        selected = self.employee_panel.selected_employees()
        if not selected:
            self.fio_edit.clear()
            self.profession_edit.blockSignals(True)
            self.profession_edit.clear()
            self.profession_edit.blockSignals(False)
            self.profession_suggest.clear()
            self._ctrl.set_face_sheet_profession("")
            return
        first = selected[0]
        if len(selected) == 1:
            self.fio_edit.setText((first.fio or "").strip())
        else:
            self.fio_edit.setText(f"Выбрано сотрудников: {len(selected)}")
        prof = (first.profession or "").strip()
        self.profession_edit.blockSignals(True)
        self.profession_edit.setText(prof)
        self.profession_edit.blockSignals(False)
        self._ctrl.set_face_sheet_profession(prof)
        self._refresh_profession_suggest()

    def _refresh_profession_suggest(self) -> None:
        self.profession_suggest.refresh_from_query(
            self._programs_workbook_path(),
            self.profession_edit.text(),
        )

    def _on_profession_text_changed(self, _text: str) -> None:
        self._ctrl.set_face_sheet_profession(self.profession_edit.text())
        self._refresh_profession_suggest()

    def _on_profession_chosen(self, profession: str) -> None:
        self.profession_edit.blockSignals(True)
        self.profession_edit.setText(profession)
        self.profession_edit.blockSignals(False)
        self._ctrl.set_face_sheet_profession(profession)
        self._refresh_profession_suggest()
        self._set_status(f"Должность из V_PROF: {profession}")

    def _set_status(self, text: str) -> None:
        if self.statusBar() is not None:
            self.statusBar().showMessage(text)

    def _show_error(self, err: Exception) -> None:
        tb = traceback.format_exc()
        if not tb or tb.strip() == "NoneType: None":
            tb = None
        append_error_journal(
            "ProtocolOOT",
            str(err),
            traceback_text=tb,
        )
        QMessageBox.warning(self, "ProtocolOOT", str(err))
        self._set_status(str(err))

    def _registry_service(self) -> TrainedRegistryService:
        """Сервис реестра на контроллере (создать при отсутствии)."""
        if self._ctrl.trained_registry_service is None:
            self._ctrl.trained_registry_service = TrainedRegistryService(self._settings)
        return self._ctrl.trained_registry_service

    def _ensure_registry_for_ot_build(self) -> bool:
        """
        Перед формированием ОТ: если пути к реестру ещё нет — спросить файл
        и сразу сохранить путь (один и тот же дополняемый .xlsx на следующие разы).
        Тех. протокол — без опроса. Отмена в диалоге — прервать формирование.
        """
        if self._ctrl.technical_protocol:
            return True
        reg = self._registry_service()
        if reg.usable_path() is not None:
            return True
        answer = QMessageBox.question(
            self,
            "Реестр обученных",
            "Указать файл реестра обученных Минтруда для подстановки "
            "регистрационных номеров в протокол?\n\n"
            "Указанный путь сохранится в настройках — "
            "тот же дополняемый файл будет использоваться дальше.\n\n"
            "«Нет» — сформировать без номеров из реестра.",
            QMessageBox.StandardButton.Yes
            | QMessageBox.StandardButton.No
            | QMessageBox.StandardButton.Cancel,
            QMessageBox.StandardButton.Yes,
        )
        if answer == QMessageBox.StandardButton.Cancel:
            return False
        if answer == QMessageBox.StandardButton.No:
            return True
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Реестр обученных",
            "",
            "Excel (*.xlsx);;Все файлы (*.*)",
        )
        if not path:
            # Файл не выбран — продолжаем без реестра
            return True
        reg.set_path(path)
        self._set_status(reg.status_message())
        return True

    def _prepare_build_or_cancel(self) -> bool:
        """Диалог совмещений «В» (если нужен) + перенос полей + опрос реестра."""
        if not self._ensure_v_prof_combinations():
            return False
        self._apply_form_to_controller()
        if not self._ensure_registry_for_ot_build():
            return False
        return True

    def _on_build(self) -> None:
        try:
            if not self._prepare_build_or_cancel():
                return
            self._ctrl.build_preview()
            jid = self._ctrl.save_journal()
        except (ProtocolMvpError, OSError, ValueError) as err:
            self._show_error(err)
            return
        self._set_status(f"Протокол сформирован, журнал id={jid}")
        QMessageBox.information(
            self,
            "ProtocolOOT",
            f"Протокол сформирован и записан в журнал (id={jid}).\n"
            "Сохраните ODT/PDF при необходимости.",
        )

    def _on_rebuild_from_registry(self) -> None:
        try:
            if not self._prepare_build_or_cancel():
                return
            self._ctrl.rebuild_from_registry()
            jid = self._ctrl.save_journal()
        except (ProtocolMvpError, OSError, ValueError) as err:
            self._show_error(err)
            return
        self._set_status(f"Протокол обновлён из реестра, журнал id={jid}")
        QMessageBox.information(
            self,
            "ProtocolOOT",
            f"Номера из реестра подставлены, журнал обновлён (id={jid}).\n"
            "Сохраните ODT при необходимости.",
        )

    def _suggested_protocol_path(self, extension: str) -> str:
        """Путь по умолчанию: Protokol/ рядом с exe — «№ + фамилия И.О. + дата»."""
        folder = protocols_output_dir()
        selected = self._ctrl.selected_employees
        person_suffix = ""
        if len(selected) == 1:
            person_suffix = format_fio_filename_surname_initials(selected[0].fio)
        name = default_protocol_save_filename(
            self._ctrl.protocol_no,
            self._ctrl.date_str,
            extension,
            person_suffix=person_suffix,
        )
        return str(folder / name)

    def _on_save_protocol(self) -> None:
        """Сохранить ODT или DOCX (содержание одинаковое; DOCX — конвертация из ODT)."""
        try:
            if not self._prepare_build_or_cancel():
                return
            path_str, selected_filter = QFileDialog.getSaveFileName(
                self,
                "Сохранить протокол",
                self._suggested_protocol_path(".odt"),
                "OpenDocument Text (*.odt);;Word (*.docx)",
            )
            if not path_str:
                return
            path = Path(path_str)
            filt = (selected_filter or "").lower()
            if path.suffix.lower() not in {".odt", ".docx"}:
                if "docx" in filt or "word" in filt:
                    path = path.with_suffix(".docx")
                else:
                    path = path.with_suffix(".odt")
            saved = self._ctrl.save_protocol(path)
            self._persist_protocol_no_field()
        except (ProtocolMvpError, OSError, ValueError) as err:
            self._show_error(err)
            return
        self._set_status(f"Сохранено: {saved}")
        QMessageBox.information(self, "ProtocolOOT", f"Файл сохранён:\n{saved}")

    def _on_save_odt(self) -> None:
        """Совместимость: то же, что «Сохранить протокол…»."""
        self._on_save_protocol()

    def _on_save_pdf(self) -> None:
        try:
            if not self._prepare_build_or_cancel():
                return
            path_str, _filter = QFileDialog.getSaveFileName(
                self,
                "Сохранить PDF",
                self._suggested_protocol_path(".pdf"),
                "PDF (*.pdf)",
            )
            if not path_str:
                return
            saved = self._ctrl.save_pdf(Path(path_str))
            self._persist_protocol_no_field()
        except (ProtocolMvpError, OSError, ValueError) as err:
            self._show_error(err)
            return
        self._set_status(f"PDF: {saved}")
        QMessageBox.information(self, "ProtocolOOT", f"PDF сохранён:\n{saved}")

    def _on_journal(self) -> None:
        try:
            if not self._prepare_build_or_cancel():
                return
            jid = self._ctrl.save_journal()
            self._persist_protocol_no_field()
        except (ProtocolMvpError, OSError, ValueError) as err:
            self._show_error(err)
            return
        self._set_status(f"Запись в журнале id={jid}")
        QMessageBox.information(
            self,
            "ProtocolOOT",
            f"Протокол записан в журнал (id={jid}).",
        )

    def _on_batch(self) -> None:
        try:
            if not self._prepare_build_or_cancel():
                return
            folder = QFileDialog.getExistingDirectory(
                self,
                "Папка для протоколов (по одному файлу на сотрудника)",
                str(protocols_output_dir()),
            )
            if not folder:
                return
            out = Path(folder)
            existing = self._ctrl.list_existing_batch_odt(out)
            allow_overwrite = False
            if existing:
                answer = QMessageBox.question(
                    self,
                    "Перезапись партии",
                    f"В папке уже есть {len(existing)} одноимённых ODT.\n"
                    "Перезаписать файлы и обновить журнал?",
                )
                if answer != QMessageBox.StandardButton.Yes:
                    return
                allow_overwrite = True

            def _progress(done: int, total: int, fio: str) -> None:
                self._set_status(f"Партия: {done}/{total} — {fio}")

            result = self._ctrl.run_batch_to_folder(
                out,
                allow_overwrite=allow_overwrite,
                progress=_progress,
            )
        except (ProtocolMvpError, OSError, ValueError) as err:
            self._show_error(err)
            return

        self.protocol_no_edit.setText(self._ctrl.protocol_no)
        errors = [it for it in result.items if it.error]
        msg = (
            f"Готово: {result.ok_count} из {len(result.items)}.\n"
            f"Папка:\n{result.folder}"
        )
        if errors:
            msg += "\n\nОшибки:\n" + "\n".join(
                f"• {it.fio}: {it.error}" for it in errors[:8]
            )
        self._set_status(f"Партия: {result.ok_count}/{len(result.items)}")
        QMessageBox.information(self, "Партия «по одному»", msg)

    def _apply_color_scheme(self, scheme_id: str) -> None:
        sid = (scheme_id or "nordic").strip() or "nordic"
        self._settings.set_ui_color_scheme(sid)
        app = QApplication.instance()
        if isinstance(app, QApplication):
            apply_theme_for_scheme(app, sid)
        for act in self._scheme_actions.actions():
            act.setChecked(str(act.data()) == sid)
        self._set_status(f"Схема: {sid}")

    def _on_scheme_action(self) -> None:
        act = self._scheme_actions.checkedAction()
        if act is None:
            return
        self._apply_color_scheme(str(act.data() or "nordic"))

    def _employees_workbook_path(self) -> Path:
        from employees_io import remap_qt_bundled_forms_path

        raw = self._settings.get_employees_workbook_override()
        if raw:
            return remap_qt_bundled_forms_path(Path(raw))
        return FormsCatalog.for_user_workdir().employees_workbook_raw()

    def _apply_path_overrides_from_settings(self) -> None:
        emp = self._settings.get_employees_workbook_override()
        prog = self._settings.get_programs_workbook_override()
        ot = self._settings.get_protocol_template_ot_override()
        tech = self._settings.get_tech_protocol_template_path()
        self._ctrl.set_programs_workbook(Path(prog) if prog else None)
        self._ctrl.set_ot_template_override(Path(ot) if ot else None)
        self._ctrl.set_tech_template_override(Path(tech) if tech else None)

    def _reload_employees_from_forms(self) -> None:
        try:
            path = self._employees_workbook_path()
            employees = EmployeesService(path).load()
        except (FormsCatalogError, EmployeeExcelError, OSError, FileNotFoundError) as err:
            self._show_error(err)
            return
        self._ctrl.set_employees(employees)
        self.employee_panel.set_employees(self._ctrl.employees)
        self._set_status(f"Сотрудники: {len(employees)}")

    def _remember_workbook_stamps(self) -> None:
        """Запомнить mtime/size текущих файлов сотрудников и программ."""
        from ui_pyside6.app.services.workbook_watch import workbook_stamp

        try:
            self._settings.set_employees_workbook_seen_stamp(
                workbook_stamp(self._employees_workbook_path())
            )
        except (FormsCatalogError, OSError, FileNotFoundError):
            pass
        try:
            self._settings.set_programs_workbook_seen_stamp(
                workbook_stamp(self._programs_workbook_path())
            )
        except (FormsCatalogError, OSError, FileNotFoundError):
            pass

    def _pick_workbook_path(self, title: str, start: str = "") -> str:
        path, _ = QFileDialog.getOpenFileName(
            self,
            title,
            start,
            "Электронные таблицы (*.ods *.xlsx *.xlsm);;Все файлы (*.*)",
        )
        return (path or "").strip()

    def _prompt_data_bases_at_startup(self) -> None:
        """
        Если Data_base / Programs_base изменились с прошлого запуска —
        спросить файлы и предложить сохранить пути.
        """
        from ui_pyside6.app.services.workbook_watch import workbook_needs_update_prompt

        try:
            emp_path = self._employees_workbook_path()
        except (FormsCatalogError, OSError, FileNotFoundError):
            emp_path = Path()
        try:
            prog_path = self._programs_workbook_path()
        except (FormsCatalogError, OSError, FileNotFoundError):
            prog_path = Path()

        emp_ask = workbook_needs_update_prompt(
            emp_path, self._settings.get_employees_workbook_seen_stamp()
        )
        prog_ask = workbook_needs_update_prompt(
            prog_path, self._settings.get_programs_workbook_seen_stamp()
        )
        if not emp_ask and not prog_ask:
            return

        parts: list[str] = []
        if emp_ask:
            parts.append("сотрудников (Data_base)")
        if prog_ask:
            parts.append("программ (Programs_base)")
        what = " и ".join(parts)
        answer = QMessageBox.question(
            self,
            "Обновление баз",
            f"Обнаружены изменения в файле {what}.\n\n"
            "Указать актуальные файлы сейчас?\n\n"
            "«Нет» — перечитать текущие пути с диска.",
            QMessageBox.StandardButton.Yes
            | QMessageBox.StandardButton.No
            | QMessageBox.StandardButton.Cancel,
            QMessageBox.StandardButton.Yes,
        )
        if answer == QMessageBox.StandardButton.Cancel:
            return
        if answer == QMessageBox.StandardButton.Yes:
            if emp_ask:
                picked = self._pick_workbook_path(
                    "Файл сотрудников (Data_base)",
                    str(emp_path.parent if emp_path else ""),
                )
                if picked:
                    remember = QMessageBox.question(
                        self,
                        "Сохранить путь",
                        "Сохранить путь к файлу сотрудников для следующих запусков?\n\n"
                        f"{picked}",
                        QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                        QMessageBox.StandardButton.Yes,
                    )
                    if remember == QMessageBox.StandardButton.Yes:
                        self._settings.set_employees_workbook_override(picked)
            if prog_ask:
                picked = self._pick_workbook_path(
                    "Файл программ (Programs_base)",
                    str(prog_path.parent if prog_path else ""),
                )
                if picked:
                    remember = QMessageBox.question(
                        self,
                        "Сохранить путь",
                        "Сохранить путь к файлу программ для следующих запусков?\n\n"
                        f"{picked}",
                        QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                        QMessageBox.StandardButton.Yes,
                    )
                    if remember == QMessageBox.StandardButton.Yes:
                        self._settings.set_programs_workbook_override(picked)

        self._apply_path_overrides_from_settings()
        self._invalidate_data_caches()
        self._reload_employees_from_forms()
        if self.tech_check.isChecked():
            self._reload_tech_programs(silent=True)
        self._refresh_profession_suggest()
        self._remember_workbook_stamps()
        self._set_status(f"Базы: сотрудников {len(self._ctrl.employees)}")

    def _invalidate_data_caches(self) -> None:
        """Сброс кэша сотрудников и справочника программ перед перечитыванием."""
        from excel_data_cache import (
            invalidate_employees_cache_for_path,
            invalidate_program_catalog_cache_for_path,
        )

        try:
            emp = self._employees_workbook_path()
            if emp.is_file():
                invalidate_employees_cache_for_path(emp)
            # соседний xlsx после правок ODS — отдельный ключ кэша
            from employees_io import employees_workbook_writable_path

            writable = employees_workbook_writable_path(emp)
            if writable.is_file() and writable.resolve() != emp.resolve():
                invalidate_employees_cache_for_path(writable)
        except (FormsCatalogError, OSError, FileNotFoundError):
            pass
        try:
            prog = self._programs_workbook_path()
            invalidate_program_catalog_cache_for_path(prog)
        except (FormsCatalogError, OSError, FileNotFoundError):
            pass

    def _refresh_data_bases(self) -> None:
        """F5: кэш сброшен, сотрудники и Tech_V перечитаны с диска."""
        self._apply_path_overrides_from_settings()
        self._invalidate_data_caches()
        self._reload_employees_from_forms()
        if self.tech_check.isChecked():
            self._reload_tech_programs(silent=True)
        self._refresh_profession_suggest()
        self._remember_workbook_stamps()
        n = len(self._ctrl.employees)
        self._set_status(f"Базы обновлены. Сотрудников: {n}")
        QMessageBox.information(
            self,
            "Базы обновлены",
            "Кэш сброшен, сотрудники и справочник программ перечитаны с диска "
            "(Data_base / Programs_base).",
        )

    def _add_employee(self) -> None:
        dlg = AddEmployeeDialog(parent=self)
        if not dlg.exec():
            return
        record = dlg.record()
        if record is None:
            return
        try:
            path = self._employees_workbook_path()
            n = EmployeesService(path).add(record)
        except (FormsCatalogError, EmployeeExcelError, OSError, FileNotFoundError) as err:
            self._show_error(err)
            return
        note = f"Сотрудник добавлен:\n{record.fio}"
        if n > 1:
            note += f"\n\nДобавлено строк: {n} (должность и совмещение)."
        QMessageBox.information(self, "Сотрудники", note)
        self._invalidate_data_caches()
        self._reload_employees_from_forms()

    def _archive_selected_employees(self) -> None:
        """«В архив…» у списка — перенос выбранных на rabotnik_archive (как tk 1.5.5)."""
        chosen = self.employee_panel.selected_employees()
        if not chosen:
            QMessageBox.information(
                self,
                "Архив",
                "Выберите одного или нескольких сотрудников в списке.",
            )
            return
        preview = "\n".join(f"• {r.fio}" for r in chosen[:8])
        extra = f"\n… и ещё {len(chosen) - 8}." if len(chosen) > 8 else ""
        answer = QMessageBox.question(
            self,
            "Перенос в архив",
            f"Перенести в архив (лист rabotnik_archive) выбранных сотрудников "
            f"({len(chosen)} шт.)?\n\n{preview}{extra}\n\n"
            "Строки будут удалены с листа сотрудников; "
            "восстановление — кнопка «Архив…».",
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        try:
            path = self._employees_workbook_path()
            result = EmployeesService(path).archive(chosen)
        except (FormsCatalogError, EmployeeExcelError, OSError, FileNotFoundError) as err:
            self._show_error(err)
            return
        n = result.moved
        note = f"В архив перенесено записей: {n}."
        if n < len(chosen):
            missing = len(chosen) - n
            QMessageBox.warning(
                self,
                "Архив",
                f"Перенесено {n} из {len(chosen)}. "
                f"Не найдено в файле: {missing} "
                "(возможно, список устарел — нажмите F5).",
            )
            note += f" Не найдено в файле: {missing}."
        else:
            QMessageBox.information(self, "Архив", note)
        self._invalidate_data_caches()
        self._reload_employees_from_forms()
        self._set_status(note)

    def _open_settings(self) -> None:
        self._apply_path_overrides_from_settings()
        dlg = SettingsDialog(
            settings_service=self._settings,
            parent=self,
            on_reload_employees=self._reload_employees_from_forms,
            on_add_employee=self._add_employee,
            on_open_archive=self._open_archive,
            on_open_journal_ot=lambda: self._open_journal(JournalService.KIND_OT),
            on_open_journal_tech=lambda: self._open_journal(JournalService.KIND_TECH),
            on_clear_journals=self._clear_all_journals,
            on_apply_scheme=self._apply_color_scheme,
            initial_registry_no=self._ctrl.manual_registry_no,
            initial_extra_theme=self._ctrl.extra_theme,
        )
        if dlg.exec():
            self._ctrl.set_manual_registry_no(dlg.manual_registry_no())
            self._ctrl.set_extra_theme(dlg.extra_theme())
            self._apply_path_overrides_from_settings()
            self._apply_color_scheme(dlg.scheme_id())
            if self._ctrl.trained_registry_service is None:
                self._ctrl.trained_registry_service = TrainedRegistryService(
                    self._settings
                )

    def _clear_all_journals(self) -> None:
        journal = self._ctrl.journal_service
        if journal is None:
            QMessageBox.information(self, "Журналы", "Журнал не подключён.")
            return
        n = journal.clear(None)
        QMessageBox.information(
            self, "Журналы", f"Удалено записей: {n}."
        )
        self._set_status(f"Журналы очищены ({n})")

    def _open_commission(self) -> None:
        dlg = CommissionDialog(
            get_excel_path=self._employees_workbook_path,
            settings_service=self._settings,
            parent=self,
        )
        dlg.exec()
        venue_ot, approver_ot = dlg.ot_venue_approver()
        # Полная синхронизация (venue/approver + председатель/члены ОТ или TECH)
        self._sync_commission_into_controller()
        try:
            from commission_admin import (
                COMMISSION_KIND_OT,
                load_commission_protocol_context_from_db,
                load_commission_state_from_db,
            )

            on, od, _ch, _mem = load_commission_state_from_db(COMMISSION_KIND_OT)
            v, a = load_commission_protocol_context_from_db(COMMISSION_KIND_OT)
            self._settings.set_commission_ot(
                order_no=on,
                order_date=od,
                venue=v or venue_ot,
                approver=a or approver_ot,
            )
        except OSError:
            pass

    def _export_recovery_templates(self) -> None:
        from employees_io import EmployeeExcelError
        from protocol_recovery import export_recovery_templates_to_folder

        folder = QFileDialog.getExistingDirectory(
            self,
            "Папка для шаблонов восстановления (protocols.db, Data_base.xlsx, …)",
        )
        if not folder:
            return
        try:
            done, missing = export_recovery_templates_to_folder(Path(folder))
        except (EmployeeExcelError, OSError, ValueError) as err:
            self._show_error(err)
            return
        msg = f"Папка:\n{folder}\n\nСоздано и скопировано файлов: {len(done)}."
        if missing:
            msg += (
                "\n\nНе найдены обязательные файлы (добавьте вручную):\n"
                + "\n".join(missing[:12])
            )
            msg += (
                "\n\nWord-инструкции и .docx бланки необязательны на Linux: "
                "достаточно ODT; DOCX при сохранении заполняется из шаблона "
                "без установленного Word."
            )
        QMessageBox.information(self, "Шаблоны восстановления", msg)
        self._set_status(f"Выгрузка восстановления: {len(done)} файлов")

    def _open_journal(self, protocol_kind: str | None = None) -> None:
        journal = self._ctrl.journal_service
        if journal is None:
            QMessageBox.information(self, "Журнал", "Журнал не подключён.")
            return
        dlg = JournalDialog(
            journal_service=journal,
            protocol_kind=protocol_kind,
            controller=self._ctrl,
            parent=self,
        )
        dlg.exec()

    def _open_archive(self) -> None:
        try:
            svc = EmployeesService(self._employees_workbook_path())
        except (FormsCatalogError, OSError, FileNotFoundError):
            svc = None
        dlg = ArchiveDialog(employees_service=svc, parent=self)
        dlg.exec()
        # После восстановления — перечитать список
        self._reload_employees_from_forms()

    def _open_mintrud(self) -> None:
        dlg = MintrudDialog(db_path=self._settings.db_path, parent=self)
        dlg.exec()

    def _pick_trained_registry(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Реестр обученных",
            "",
            "Excel (*.xlsx);;Все файлы (*.*)",
        )
        if not path:
            return
        reg = self._registry_service()
        reg.set_path(path)
        status = reg.status_message()
        idx = reg.load_index()
        if idx is None and reg.path_status() == "ok":
            QMessageBox.warning(
                self,
                "Реестр",
                f"{status}\n\nФайл сохранён, но таблицу разобрать не удалось.\n"
                "Нужны колонки «Номер в реестре» и ФИО.",
            )
        else:
            QMessageBox.information(self, "Реестр", status)
        self._set_status(status)

    def _open_faq(self) -> None:
        if not TextHelpDialog.open_faq(self):
            QMessageBox.warning(
                self,
                "Справка и FAQ",
                "Файл FAQ.md / FAQ.txt не найден в комплекте программы.",
            )

    def _open_hotkeys(self) -> None:
        QMessageBox.information(
            self,
            "Горячие клавиши",
            "F5 — обновить базы с диска (сотрудники и справочник программ).\n"
            "Ctrl+F — поле поиска по списку сотрудников.\n"
            "«Сформировать» / «Сохранить» — при отсутствии пути спросят файл реестра; "
            "путь сразу сохраняется (один дополняемый файл).\n"
            "«Из реестра» / меню Минтруд — пересборка номеров из уже указанного файла.\n\n"
            "В списке сотрудников: Ctrl и Shift — выбор нескольких строк.",
        )

    def _open_changelog(self) -> None:
        if not TextHelpDialog.open_changelog(self):
            QMessageBox.warning(
                self,
                "Журнал доработок",
                "Файл ЖУРНАЛ_ДОРАБОТОК.md не найден в комплекте программы.",
            )

    def _open_error_journal(self) -> None:
        """Открыть protocol_errors_journal.txt в системном редакторе."""
        from PySide6.QtCore import QUrl
        from PySide6.QtGui import QDesktopServices

        path = application_error_log_path()
        if not path.is_file():
            QMessageBox.information(
                self,
                "Журнал ошибок",
                f"Пока пусто — файл появится после первой ошибки:\n{path}",
            )
            return
        if not QDesktopServices.openUrl(QUrl.fromLocalFile(str(path))):
            QMessageBox.warning(
                self,
                "Журнал ошибок",
                f"Не удалось открыть файл:\n{path}",
            )

    def _open_about(self) -> None:
        dlg = AboutDialog(parent=self)
        dlg.exec()

    # === Хуки для тестов ===

    def employee_list_count(self) -> int:
        return self.employee_panel.count()

    def set_filter_text(self, text: str) -> None:
        self.employee_panel.set_filter_text(text)
