# План перехода UI на PySide6

## Цель

Заменить слой **tkinter** на **PySide6**, сохранив:

- поведение функций 1.5.5 (протоколы, журнал, Минтруд, Excel);
- файлы данных пользователя (`protocols.db`, Excel, `Protokol/`, `Mintrud/`);
- сборки Windows/Linux.

**Не цель первого этапа:** переписывать DOCX/Excel/SQL «с нуля».

---

## Принципы

1. **Strangler fig:** Qt живёт в `ui_pyside6/`, tk остаётся продакшеном до приёмки.  
2. **UI тонкий:** окна только отображают и вызывают сервисы.  
3. **Один вертикальный срез раньше «всех окон»:** сотрудник → протокол → файл.  
4. **Паритет сценариев** важнее красоты; тема — после рабочего среза (QSS + nordic).  
5. **Тесты:** новые unit на сервисы; GUI — точечные (pytest-qt по возможности).  
6. **152-ФЗ:** не ослаблять обезличивание логов при переносе диалогов ошибок.  
7. **Форматы Qt (Windows = Linux), двойной комплект:**  
   ``ui_pyside6/Формы/<APP_PACKAGE_VERSION>/`` — протоколы **`.odt` и `.docx`**,  
   сотрудники/программы **`.ods` и `.xlsx`** (при наличии обоих приоритет ODF);  
   оформление данных одинаковое; шаблон Минтруда — **`.xlsx`**; выгрузка — `.xlsx`+`.xml`.  
   Рабочая копия: ``forms_qt/<версия>/`` (`ensure_qt_forms_workdir`).

### Бэклог после фазы 1 (не блокирует сервисы)

| Тема | Оценка |
|------|--------|
| PDF через AlterOffice/LO вместо Word COM | средне |
| Нативное ODS (odfpy) без soffice | большой рефакторинг |

---

## Фазы

### Фаза 0 — Подготовка (сейчас)

- [x] Карта функций 1.5.5  
- [x] Трекинг  
- [x] Каталог `ui_pyside6/`  
- [x] Автообновление статусов TRACKING после `verify_project` (`tracking_criteria.py`)  
- [x] Добавить `PySide6` в `requirements-dev.txt` (не в прод-зависимости, пока tk)  
- [x] Решение: одна ветка **`feature/pyside6`** (не коммитить Qt-миграцию в `main` до приёмки; слияние в `main` — только по явному согласованию)

После реализации пункта с критерием: добейтесь зелёного `python tools/verify_project.py --no-launch` — статус в TRACKING обновится сам (или `python tools/update_pyside6_tracking.py`).  

### Фаза 1 — Антикоррупционный слой (1–2 итерации)

Вынести из tk-зависимостей:

| Сервис | Сейчас смешано с | Цель |
|--------|------------------|------|
| EmployeesService | `protocol_ui` + `employees_io` | ✅ `ui_pyside6/app/services/employees_service.py` (load/add/archive/restore, без tk) |
| ProtocolBuildService | `protocol_ui` + `protocol_docx` | ✅ ODT-канон (`protocol_odt` + preview); DOCX только легаси-шаблон |
| JournalService | `protocol_journal` | ✅ `journal_service.py` (save/list/delete/clear, опц. db_path) |
| MintrudService | `mintrud_export` + UI выбора | ✅ `mintrud_service.py` (export selected ids → xlsx+xml) |
| SettingsService | `commission_admin` settings | ✅ `settings_service.py` (get/set/app_settings, без tk) |

Правило: **ни одного** `import tkinter` в сервисах, которые зовёт Qt  
(прямо и транзитивно при `import ui_pyside6.app.services`).  
Охрана: `tests/test_qt_services_no_tkinter.py`. Домен `commission_admin` без UI;  
панель tk — `commission_admin_ui` (ленивый import).

### Фаза 2 — Каркас Qt ✅

```
ui_pyside6/app/
  __main__.py                 # QApplication + тема из settings
  windows/main_window.py      # меню + центральный виджет
  windows/                    # диалоги (настройки, журнал, …)
  widgets/                    # EmployeeList, ProgramChecks, …
  services/                   # обёртки без tk
  styles/theme_nordic.qss     # QSS (схемы → файл через theme.py)
  theme.py                    # apply_theme / apply_theme_for_scheme
```

Меню 1:1: **Администрирование / Минтруд / Вид / Справка**  
- Адм.: настройки, приказ и комиссия, выгрузка восстановления (+ журнал/архив для Qt)  
- Минтруд: реквизиты, файл реестра, пересборка номеров, шаблон на сайт  
- Вид: цветовая схема  
- Справка: FAQ, горячие клавиши, журнал доработок, о программе  
  («Проверить обновления» — вне scope Qt, см. запрет UpdateService)  
Тест: `tests/test_qt_menu_parity.py`.

### Фаза 3 — Вертикальный срез (MVP Qt)

Порядок экранов:

1. ✅ Список сотрудников + фильтр + выбор (`EmployeeListPanel`)  
2. ✅ Поля № / дата / программы B·ПП·СИЗ·В (`ProgramChecksPanel`)  
3. ✅ «Сформировать» → предпросмотр текста  
4. ✅ Сохранить ODT (без PDF / без Word)  
5. ✅ Запись в журнал (`JournalService`)  

Запуск: `запуск_qt.bat` / `py -3 main_qt.py` / `py -3 -m ui_pyside6.app`  
Логика без UI: `mvp_controller.ProtocolMvpController`.  
Тема: `app/styles/theme_nordic.qss`.

Критерий готовности MVP: тот же `protocols.db` и тот же шаблон, что у tk.

### Фаза 4 — Паритет окон

По приоритету пользователя (типичный день):

1. ✅ Настройки и данные — `SettingsDialog` (паритет вкладок с tk 1.5.5)  
2. ✅ Комиссия (ОТ/тех., пул komission, профили) — `CommissionDialog`  
3. ✅ PDF из ODT через AlterOffice/LibreOffice (`export_odt_as_pdf`, кнопка в MainWindow)  
4. ✅ Партия «по одному» — `run_batch_to_folder` / кнопка «По одному в папку…»  
5. ✅ Журнал + выгрузка Минтруд — `JournalDialog` / `MintrudDialog`  
6. ✅ Архив сотрудников — `ArchiveDialog`  
7. ✅ Реестр обученных + пересборка номеров (`TrainedRegistryService`, кнопка «Из реестра»)  
8. ✅ Справка / about — `AboutDialog` (FAQ/changelog — позже)  
9. ✅ Технический протокол + смена геометрии (`TechnicalGeometryState`, Tech_V)  
10. ✅ Темы (QSS nordic) — сделано в фазе 3; переключение схем в настройках  

Меню главного окна: Администрирование / Минтруд / Справка.  
Каждый пункт: сценарий из FEATURE_MAP → Qt → отметить в TRACKING.

### Фаза 5 — Сборка

- [x] PyInstaller Windows Qt: `build_windows_exe_qt.py` / `.bat`, `protocol_oot_qt.spec`, тонкий PySide6 (QtCore/Gui/Widgets + platforms/styles/imageformats, без `collect-all`), вход `main_qt.py`, формы ODS/ODT в `--add-data`  
  Запуск: `py -3.12 build_windows_exe_qt.py` (предпочтительно 3.12) или `build_windows_exe_qt.bat`  
  (bat: ASCII-сообщения; вывод `D:\ProtocolOOT_builds\Windows\<версия>-qt`)  
- [ ] Проверить Linux (platform plugin `xcb` / wayland) — smoke Qt на ВМ  
- Эталон / linux_port sync — расширить список исходников (Qt уже в sync при правках)  

### Фаза 6 — Переключение

1. ✅ `main_qt.py` / `PROTOCOL_UI=qt|tk` / `запуск_qt.bat` / `запуск_tk.bat`  
2. Внутренняя приёмка по чеклисту сценариев  
3. Релиз (например 1.6.0) с записью в `ЖУРНАЛ_ДОРАБОТОК`  
4. ✅ tk UI в `archive/tk_ui/` (шимы на live-путях; **обращение** — `запуск_tk.bat`; **возврат** — `py -3 tools/tk_ui_archive.py restore`)  

---

## Соответствие tk → Qt (шпаргалка)

Быстрый поиск «где это в Qt / где tk-эталон». Пути Qt — от `ui_pyside6/app/`.  
Код tk UI сейчас в `archive/tk_ui/modules/` (live-шимы на старых именах модулей).

### Виджеты

| tkinter | PySide6 (у нас) |
|---------|-----------------|
| `tk.Tk` / `Toplevel` | `QMainWindow` / `QDialog` |
| `ttk.Frame` / `LabelFrame` | `QWidget` / `QGroupBox` |
| `Listbox` | `QListWidget` (`EmployeeListPanel`, пул комиссии) |
| `ttk.Entry` / `Combobox` | `QLineEdit` / `QComboBox` |
| `tk.Text` preview | `QPlainTextEdit` |
| `ttk.Checkbutton` | `QCheckBox` (`ProgramChecksPanel`) |
| `messagebox` | `QMessageBox` |
| `filedialog` | `QFileDialog` |
| `Menu` | `QMenuBar` + `QAction` |
| `after()` | `QTimer` (пока мало; долгие операции — см. ниже) |
| grab_set modal | `QDialog.exec()` |
| ttk Style / `ui_theme` | QSS `styles/theme_nordic.qss` + `theme.py` |
| `bind` / события | signals/slots (`clicked`, `currentChanged`, …) |
| `StringVar` / `BooleanVar` | свойства виджета / поля контроллера |

Долгие операции: `QThread` + signals (улучшение vs блокирующий UI 1.5.5; в MVP ещё не везде).

### Модули / окна

| tk (1.5.5 / archive) | Qt | Примечание |
|----------------------|----|------------|
| `main.py` → `ProtocolApp` | `main_qt.py` → `app/__main__.py` | Переключатель: `PROTOCOL_UI` |
| `protocol_ui.py` | `windows/main_window.py` + `mvp_controller.py` | Контроллер без UI |
| список сотрудников (в `protocol_ui`) | `widgets/employee_list.py` | |
| программы B/PP/SIZ/V | `widgets/program_checks.py` | |
| настройки (в `protocol_ui`) | `windows/settings_dialog.py` + `SettingsService` | Паритет вкладок 1.5.5 |
| `commission_admin_ui.py` | `windows/commission_dialog.py` | Пул `komission`, профили ОТ/тех |
| журнал (меню) | `windows/journal_dialog.py` + `JournalService` | ОТ / тех. |
| архив сотрудников | `windows/archive_dialog.py` + `EmployeesService` | |
| `employee_editor_dialog.py` | `windows/add_employee_dialog.py` | |
| Минтруд (меню) | `windows/mintrud_dialog.py` + `MintrudService` | Выгрузка `.xlsx`+`.xml` |
| реестр обученных | `TrainedRegistryService` | Меню + «Из реестра» |
| `faq_viewer.py` / `changelog_dialog.py` | `windows/text_help_dialog.py` | |
| `protocol_app_info.py` | `windows/about_dialog.py` | |
| `ui_theme.py` / схемы | `theme.py` + QSS | id схем те же; палитры различаются |
| геометрия главного окна | `window_geometry.py` | Тех. окно: **без** `resize` |
| пути Excel / шаблоны | `FormsCatalog` + overrides в settings | см. «Файлы» ниже |
| `protocol_docx` (сборка) | `ProtocolBuildService` + `protocol_odt` | DOCX — легаси tk |
| `v_prof_combinations` (диалог) | `windows/v_prof_combinations_dialog.py` + `v_prof_combinations_core` | логика общая |
| `desktop_updater` / UpdateService | — | **Не** в Qt |

### Файлы данных и шаблонов

| Назначение | tk (1.5.5) | Qt |
|------------|------------|-----|
| Сотрудники | `Data_base.xlsx` (пользователь) | `Формы/<версия>/Data_base.ods` → `forms_qt/<версия>/` |
| Программы | `Programs_base.xlsx` / **`Programs_base_OT.xlsx`** (предпочтительно) | `Programs_base.ods` рядом; OT — матрица с «программой А» |
| Шаблон Минтруда | `Шаблон_Минтруд_XSD_УМН.xlsx` | **тот же `.xlsx`** (не ODS) |
| Протокол ОТ / тех. | DOCX-шаблоны | `default_protocol*.odt` |
| Журнал / БД | `protocols.db` | тот же файл (общий домен) |
| Выгрузка на портал | `.xlsx` + `.xml` | то же (`MintrudService`) |
| Версия комплекта форм | — | `APP_PACKAGE_VERSION`; bump: `tools/bump_qt_forms_version.py` |

Каталог: `ui_pyside6/Формы/<APP_PACKAGE_VERSION>/`. Рабочая копия пользователя: `forms_qt/<версия>/` (`ensure_qt_forms_workdir`).

### Сервисы Qt (тонкий UI)

| Сервис | За что отвечает |
|--------|-----------------|
| `EmployeesService` | список / архив / добавление |
| `SettingsService` | пути, реквизиты, overrides |
| `JournalService` | журнал протоколов |
| `MintrudService` | портал xlsx+xml |
| `TrainedRegistryService` | реестр обученных |
| `FormsCatalog` | сырые пути + ODS→кэш для openpyxl |
| `ProtocolBuildService` | сборка ODT |

Домен **общий** (не дублировать в Qt): `employees_io`, `commission_admin` (без UI), `protocol_journal`, `protocol_docx`, `mintrud_*`, `desktop_updater` (только tk/.exe).

### Запуск и откат tk

| Действие | Команда |
|----------|---------|
| tk | `запуск_tk.bat` / `PROTOCOL_UI=tk` / `py -3 -m archive.tk_ui` |
| Qt | `запуск_qt.bat` / `PROTOCOL_UI=qt` / `main_qt.py` |
| Архив tk UI | `py -3 tools/tk_ui_archive.py archive` |
| Вернуть tk на live | `py -3 tools/tk_ui_archive.py restore` |
| Новый комплект Формы | `py -3 tools/bump_qt_forms_version.py <версия>` |

### Сверка функционала (Tkinter 1.5.5 ↔ PySide6)

Аудит: события/меню/горячие клавиши → signals/slots; логика данных; состояния чекбоксов/combobox.  
Срез: `archive/tk_ui` vs `ui_pyside6/app`. Canvas: `tk-qt-parity-report`.  
Итого по пунктам ниже: **ОК** / **Изменено** (есть аналог, формат или UX иной) / **Отсутствует**.

#### Меню

| Функция / кнопка в Tkinter | Аналог в PySide6 | Статус |
|----------------------------|------------------|--------|
| Адм. → Настройки и данные… | `SettingsDialog` | ОК |
| Адм. → Приказ и комиссия… | `CommissionDialog` | ОК |
| Адм. → Выгрузка шаблонов восстановления… | `protocol_recovery` | ОК |
| Адм. → Журнал / Архив (из админки) | отдельные пункты меню + настройки | Изменено |
| Минтруд → Реквизиты работодателя… | `MintrudDialog` | ОК |
| Минтруд → Файл реестра обученных… | `TrainedRegistryService` | ОК |
| Минтруд → Пересформировать протокол (номера)… | меню + «Из реестра» | ОК |
| Минтруд → Шаблон для загрузки на сайт… | `MintrudService` (xlsx+xml) | ОК |
| Вид → Цветовая схема | QActionGroup + `apply_theme_for_scheme` | ОК |
| Справка → FAQ / клавиши / журнал / О программе | `TextHelpDialog` / `AboutDialog` | ОК |
| Справка → Проверить обновления | вне scope Qt (`UpdateService`) | Отсутствует |

#### Главное окно: кнопки и блоки

| Функция / кнопка в Tkinter | Аналог в PySide6 | Статус |
|----------------------------|------------------|--------|
| Список сотрудников + поиск | `EmployeeListPanel` | ОК |
| Группы по подразделениям (свёртка) | `EmployeeListPanel` + заголовки ▾/▸ | ОК |
| Обновить базы с диска (кнопка + F5) | `btn_refresh_bases` + F5 → `_refresh_data_bases` | ОК |
| Добавить… / В архив… / Архив… (у списка) | кнопки у списка + меню | ОК |
| Участник: ФИО + должность + похожие V_PROF | блок + `ProfessionSuggestPanel` | ОК |
| Диалог совмещений программ «В» | `VProfCombinationsDialog` (Qt) + core | ОК |
| № протокола / дата | `QLineEdit` | ОК |
| Оценка (Combobox readonly) | `grade_combo` (удовл./неудовл.) | ОК |
| Проверка знаний (Combobox: плановая/внеплановая) | `check_type_combo` → controller | ОК |
| Чекбоксы программ B / ПП / СИЗ / В | `ProgramChecksPanel` | ОК |
| Технич. протокол + Combobox Tech_V | `QCheckBox` + `QComboBox` | ОК |
| Сформировать протокол | «Сформировать» → `ProtocolBuildService` | ОК |
| Предпросмотр… (отдельное окно) | убран намеренно | Отсутствует |
| Сохранить DOCX | «Сохранить ODT…» | Изменено |
| Сохранить PDF (Word COM / fpdf) | PDF из ODT (AlterOffice/LO) | Изменено |
| По одному в папку… | `run_batch_to_folder` | ОК |
| Кнопка реестра Минтруда | «Из реестра» | ОК |
| Запись в журнал | «В журнал» | ОК |

#### Горячие клавиши

| Функция / кнопка в Tkinter | Аналог в PySide6 | Статус |
|----------------------------|------------------|--------|
| F5 — обновить базы | `QShortcut` → `_refresh_data_bases` | ОК |
| Ctrl+F — фокус в поиск | `QShortcut(Find)` → `_focus_employee_search` | ОК |
| Ctrl+V / ПКМ «Вставить» | стандарт Qt | ОК |

#### Состояния (чекбоксы / combobox)

| Функция / кнопка в Tkinter | Аналог в PySide6 | Статус |
|----------------------------|------------------|--------|
| Чекбоксы B/PP/SIZ/V → program keys | `ProgramChecksPanel` → controller | ОК |
| Тех. протокол выключает ОТ-программы | `set_ot_programs_enabled` + TECH | ОК |
| Combobox Tech_V | `currentIndexChanged` → `select_tech_program` | ОК |
| Combobox оценки / типа проверки | `grade_combo` + `check_type_combo` | ОК |
| Цветовая схема → ui_theme | QActionGroup + theme | ОК |

#### Логика и данные

| Функция / кнопка в Tkinter | Аналог в PySide6 | Статус |
|----------------------------|------------------|--------|
| Сотрудники Excel `Data_base.xlsx` | ODS + `EmployeesService` | Изменено |
| Программы / V_PROF из Excel | `Programs_base.ods` + кэш openpyxl | Изменено |
| Сборка протокола DOCX | ODT `fill_protocol_odt` (упрощённые слоты) | Изменено |
| Журнал upsert | `JournalService` → тот же домен | ОК |
| Минтруд xlsx+xml / реестр номеров | `MintrudService` + `TrainedRegistryService` | ОК |
| Комиссия ОТ/TECH | `CommissionDialog` + `commission_admin` | ОК |
| Автообновление `desktop_updater` | намеренно не в Qt | Отсутствует |
| Окно «Что нового» после обновления | нет | Отсутствует |

#### Бэклог паритета UI — контроль (открыто / не переносим)

Чеклист для закрытия пробелов сверки. Отмечать `[x]` после реализации и теста.

**Сделать (паритет с tk):**

- [x] **F5** — `QShortcut`: обновить базы (reload ODS / employees+programs)
- [x] **Ctrl+F** — `QShortcut`: фокус в поле поиска сотрудников
- [x] **Тип проверки знаний** — Combobox (плановая / внеплановая), не константа «плановая»
- [x] **Оценка** — Combobox readonly (как в 1.5.5), вместо свободного `QLineEdit`
- [x] **«В архив»** — кнопка у списка на главном окне
- [x] **Группы по подразделениям** — свёртка/группировка в списке сотрудников
- [x] **Совмещения программ «В»** — диалог как `v_prof_combinations` в tk
- [x] **Полнота ODT ≈ DOCX/V_PROF** — слои 1–3 (якоря + таблицы; полный посимвольный diff DOCX не требуется):
  - [x] Слой 1: таблицы результатов (клонирование строк ФИО, оценка, check_type, v_prof_main)
  - [x] Слой 2: якоря `program_titles` / абзацы «по программе»; фильтр блоков B/PP/V
  - [x] Слой 3: строки V_PROF через `build_fg_lines_for_selected_programs` + выборочный тест паритета
  - [x] Шапка комиссии (приказ/председатель/члены из payload) + подписи без дублей колонок
  - [x] FG: «Б» — все профессии; ПП/СИЗ — только основная (`_fg_lines_b_all_pp_siz_main`)
- [x] **Приёмка:** выборочный diff протокола ОТ и технического с tk на одних данных (`test_qt_tk_protocol_selective_diff`)
- [ ] **Фаза 5:** Linux smoke Qt **onedir** на ALT-ВМ (прогон `./build.sh` после `pack_linux_build.py --zip`)
- [x] **Фаза 5:** сборка PyInstaller Qt **onedir** Windows (`build_windows_exe_qt.py`, `protocol_oot_qt.spec`)
- [x] **Фаза 5:** комплект Linux Qt **onedir** (`protocol_oot_linux_qt.spec`, `build_release_linux.py`, `pack_linux_build.py --zip`)

**Намеренно не переносим (контроль «не делаем»):**

- [x] ~~UpdateService / «Проверить обновления»~~ — вне scope Qt
- [x] ~~Окно «Что нового» после обновления~~ — вне scope Qt
- [x] ~~Отдельное окно предпросмотра~~ — убрано по решению (как 1.5.5 без preview в Qt)

**Частично (есть аналог, не 1:1 — закрывать только если нужен полный паритет):**

- [x] Обновление баз: кнопка на главном (`Обновить базы` + F5; в настройках — «Загрузить из файла»)
- [x] Архив: быстрый доступ с главного vs только меню/настройки
- [x] Формат сохранения: **ODT и DOCX** (сборка ODT; DOCX через `export_odt_as_docx`; тест `test_qt_dual_formats` / `test_qt_save_odt_canon`)
- [x] PDF: Word COM tk ↔ AlterOffice/LO Qt (канон Qt: `export_odt_as_pdf`; smoke `test_odt_to_pdf` — mock + живой aoffice/soffice)
- [x] Источники данных: **ODS и XLSX** (приоритет ODS; Минтруд `.xlsx`; тест `test_qt_dual_formats`)

---

## Риски

| Риск | Митигация |
|------|-----------|
| Раздувание UI копипастой | Сервисы + `mvp_controller`; tk UI в `archive/tk_ui` |
| Word COM / PDF только Windows | PDF в Qt через AlterOffice/LibreOffice (`export_odt_as_pdf`) |
| PyInstaller + Qt plugins | Фаза 5; отдельный smoke frozen |
| Два UI в одном релизе | `PROTOCOL_UI` + два bat; в инструкции одна «официальная» |
| Тема nordic vs схемы tk | Маппинг id → QSS; пока один файл палитры |
| ODT ≠ полный DOCX/V_PROF | Долг в журнале; расширять `protocol_odt` точечно |

---

## Критерии приёмки паритета

- [x] Пункты меню 1.5.5 (кроме автообновления) открываются в Qt  
- [x] Сверка функционала (таблица выше) зафиксирована в плане  
- [x] Протокол ОТ и технический совпадают с tk на одних данных (выборочный diff; `test_qt_tk_protocol_selective_diff`; TECH ODT — таблица работников как в DOCX)  
- [x] Закрыт бэклог паритета UI (F5/Ctrl+F, тип проверки, оценка Combobox, группы, «В архив», совмещения «В») — см. чеклист выше; тесты `test_qt_shortcut_*`, `test_qt_check_type`, `test_qt_grade_combo`, `test_qt_employee_groups`, `test_qt_archive_button`, `test_qt_v_prof_combinations`
- [x] Журнал upsert через `JournalService` (те же правила БД)  
- [x] Минтруд xlsx+xml (диалог + сервис)  
- [x] Архив/восстановление сотрудников  
- [x] Настройки и комиссия (пул / профили)  
- [x] `python tools/verify_project.py --no-launch` зелёный  
- [ ] Linux smoke Qt (фаза 5)  
- [x] Сборка PyInstaller Qt (фаза 5): `build_windows_exe_qt.py` + `protocol_oot_qt.spec` (Q14 Windows)  

---

## Оценка порядка работ (ориентир)

| Фаза | Объём |
|------|--------|
| 0–1 | небольшой / средний рефакторинг |
| 2–3 | средний (MVP) |
| 4 | большой (все диалоги) |
| 5–6 | средний (сборка + релиз) |

Точные сроки зависят от того, делается ли фаза 1 до кода Qt или «по ходу» (хуже).
