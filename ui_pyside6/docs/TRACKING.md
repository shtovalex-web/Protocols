# Трекинг: доработки и перенос UI

Обновляйте статусы по мере работы.  
**База:** версия **1.5.5**. Легенда: `done` · `polish` · `todo` · `qt` · `blocked`.

**Автообновление:** после успешного `python tools/verify_project.py` (или `--no-launch`) статусы пунктов с критериями в `ui_pyside6/tracking_criteria.py` синхронизируются с артефактами в репозитории. Вручную: `python tools/update_pyside6_tracking.py`. Отключить в verify: `--no-tracking-update`.

Как пользоваться:

- `done` — в tk-приложении готово и не требует правок сейчас  
- `polish` — работает, есть известный долг  
- `todo` — нужно сделать в продукте (можно ещё на tk)  
- `qt` — задача именно слоя PySide6  
- `blocked` — ждёт решения / зависимости  
- пункты без критерия (и `blocked`) скрипт не трогает; для `P*` с `only_promote` — только повышение  

---

## A. Продукт 1.5.5 (функциональность)

| ID | Тема | Статус | Где смотреть | Комментарий |
|----|------|--------|--------------|-------------|
| P01 | Главная форма: сотрудники + участник + программы | done | `protocol_ui.py` | Крупный монолит |
| P02 | Формирование DOCX / предпросмотр | done | `protocol_docx.py` | |
| P03 | PDF Word + таймаут | done | `protocol_output.py` | polish: UX прогресса |
| P04 | Партия «по одному» | done | `protocol_ui` + journal | |
| P05 | Журнал upsert (+ФИО) | done | `protocol_journal.py` | |
| P06 | Архив / восстановление сотрудников | done | `employees_io.py` | polish: UX сообщений |
| P07 | Редактирование Excel без потери формул | done | `employees_io.py` | |
| P08 | Профили комиссии ОТ/тех | done | `commission_admin.py` | |
| P09 | Склонение pymorphy3 | done | `russian_genitive.py` | polish: без морфологии — только warning |
| P10 | Минтруд xlsx+xml | done | `mintrud_export.py` | |
| P11 | Реестр обученных | done | `mintrud_trained_registry.py` | |
| P12 | Цветовые схемы | done | `ui_theme.py` | qt: перенос палитр в QSS |
| P13 | Автообновление Windows | done | `desktop_updater/` | qt: диалоги Qt |
| P14 | Linux-сборка / wheels | done | `linux_port/`, pack | polish по окружениям ALT |
| P15 | Обезличивание ПДн в логах | done | `protocol_errors.py` | |
| P16 | Модальные окна поверх главного | done | `_make_modal` | qt: QDialog modality |
| P17 | Bundle ODT/ODS | done | `bundle_integration.py` | polish: без LO на ПК |
| P18 | Выгрузка восстановления | done | `protocol_recovery.py` | |
| P19 | Фоновая генерация без блокировки UI | todo | — | Сейчас сознательно sync |
| P20 | Разбить `protocol_ui.py` на окна/сервисы | todo | `ProtocolOHT_next/` | Ускорит Qt |
| P21 | E2E / GUI-тесты ключевых сценариев | todo | `tests/` | |
| P22 | Справка `docs/help.md` в стиле правил проекта | todo | `docs/`, `bundle/` | Сейчас FAQ+инструкции |

---

## B. Миграция PySide6

| ID | Этап | Статус | Артефакт |
|----|------|--------|----------|
| Q00 | Папка `ui_pyside6/` + карта + план | done | этот каталог |
| Q01 | Каркас `QApplication` + главное окно + меню Вид | done | `app/__main__.py` + `windows/main_window.py` |
| Q02 | Вынести сервисы без tk (journal, paths, employees load) | done | Employees…Settings; UpdateService вне scope |
| Q03 | Тема nordic/QSS (паритет с `ui_theme`) | done | `app/styles/theme_nordic.qss` |
| Q04 | Главный экран: список сотрудников + фильтр | done | `windows/main_window.py` + `EmployeeListPanel` |
| Q05 | Блок участник / реквизиты / программы | done | MVP: №/дата/оценка + ProgramChecks |
| Q06 | Формирование + предпросмотр (QTextEdit / QWeb?) | done | `QPlainTextEdit` + `ProtocolMvpController` |
| Q07 | Сохранение PDF/DOCX + диалоги файлов | done | ODT + PDF (AlterOffice) + журнал |
| Q08 | Окно настроек (вкладки) | done | `settings_dialog.py` |
| Q09 | Комиссия (профили) | polish | реквизиты ОТ; полные профили — позже |
| Q10 | Журнал протоколов | done | `journal_dialog.py` |
| Q11 | Минтруд: реквизиты + выгрузка + реестр | done | `mintrud_dialog.py` + `TrainedRegistryService` |
| Q12 | Сотрудники: add / archive / restore | polish | архив+restore; add — позже |
| Q13 | Справка / FAQ / changelog / about | polish | `about_dialog.py`; FAQ — позже |
| Q14 | Сборка PyInstaller Windows+Linux на Qt | todo | Windows: `build_windows_exe_qt.py` + `protocol_oot_qt.spec`; Linux smoke — отдельно |
| Q15 | Параллельный запуск `main_qt.py` / флаг | done | `main_qt.py` + `запуск_qt.bat` |
| Q16 | Переключение прод-точки входа | blocked | после приёмки паритета |
| Q17 | Удаление/архив tk-UI | blocked | не раньше стабильного Qt |

---

## C. Приоритет ближайших шагов

1. FAQ / полные профили комиссии / add сотрудника (тех. протокол и реестр в Qt — готово).

## C2. Бэклог (оценка)

| ID | Тема | Оценка | Комментарий |
|----|------|--------|-------------|
| B01 | Нативное чтение ODS без LO/AlterOffice (odfpy) | большой рефакторинг | пока конвертация через soffice |
| B02 | PDF через AlterOffice/LibreOffice вместо Word COM | средне | на Linux уже overlay; Windows — рядом с AlterOffice |
| B03 | SettingsService | done | `settings_service.py` — get/set без tk |
| B04 | Поиск AlterOffice `aoffice.exe` | done | Start Menu `.lnk` → program/; staging ASCII |

Конвертация ODF: **AlterOffice** (основной на рабочих ПК) или LibreOffice; не MS Excel/Word.

---

## D. Журнал правок трекинга

| Дата | Что изменили |
|------|----------------|
| 2026-11-25 | автообновление после проверки: Q14: done→todo |
| 2026-11-23 | Qt Формы/<версия>/: ODS сотрудники/программы; Минтруд — xlsx |
| 2026-11-23 | Qt Формы/<версия>/ без Excel tk; ODS-only сотрудники/программы |
| 2026-11-23 | MIGRATION_PLAN: шпаргалка tk→Qt (виджеты + модули + запуск) |
| 2026-11-23 | Tk UI → archive/tk_ui (shim+restore); PROTOCOL_UI=tk|qt; запуск_tk.bat |
| 2026-11-23 | Комиссия Qt: пул komission + назначение председателя/членов (паритет 1.5.5) |
| 2026-11-23 | Настройки Qt = tk 1.5.5 (файлы/шаблоны/прочее); QSS padding без смены цветов |
| 2026-11-25 | Фаза 5: PyInstaller Qt Windows (`build_windows_exe_qt.py`, collect-all PySide6, Q14) |
| 2026-11-25 | Канон данных Qt = ODS (не Excel tk); приёмка `test_qt_data_sources_canon_ods_not_tk_excel` |
| 2026-11-25 | PDF Qt: smoke AlterOffice/LO (`test_odt_to_pdf` live); без Word COM |
| 2026-11-25 | Приёмка: выборочный diff OT/TECH Qt↔tk (`test_qt_tk_protocol_selective_diff`); TECH ODT — таблица работников |
| 2026-11-25 | Критерий приёмки: бэклог UI-паритета закрыт (F5/Ctrl+F/тип/оценка/группы/архив/V) |
| 2026-11-25 | Канон сохранения Qt = ODT (не DOCX): `test_qt_save_odt_canon`; пункт MIGRATION_PLAN закрыт |
| 2026-11-25 | ODT: члены комиссии в шапке — 2 столбца с таб-стопом; единый шрифт; дедуп Б/ПП/СИЗ; «Обновить базы» |
| 2026-11-23 | UI: QSS padding, тех.режим без resize; настройки 3 вкладки; долг vs tk в журнале |
| 2026-11-23 | Меню Qt 1:1 с tk (FAQ/changelog/recovery; без автообновления) |
| 2026-11-23 | Правило без tkinter в Qt-сервисах: commission_admin_ui + тест-гард |
| 2026-11-23 | Фаза 2 каркас: меню «Вид», Q01 criteria → MainWindow |
| 2026-11-23 | Qt: технический протокол + геометрия окна (фаза 4.9) |
| 2026-11-23 | Qt: реестр обученных + пересборка номеров (фаза 4.7) |
| 2026-11-23 | автообновление после проверки: Q01: done→todo |
| 2026-11-23 | автообновление после проверки: Q01: done→todo |
| 2026-11-23 | Партия «по одному» (ODT+журнал в папку) |
| 2026-11-23 | PDF из ODT через AlterOffice (`export_odt_as_pdf`) |
| 2026-11-23 | Минтруд остаётся xlsx+xml (не ODS); протоколы — ODT |
| 2026-11-23 | Фаза 4: меню + настройки/журнал/комиссия/Минтруд/архив/about |
| 2026-11-23 | Протоколы Qt только ODT (без Word / ODT→DOCX) |
| 2026-11-23 | Фаза 3 MVP Qt: MainWindow + nordic QSS + контроллер |
| 2026-11-23 | UpdateService / автообновление убраны из плана Qt-миграции |
| 2026-11-23 | SettingsService (B03); AlterOffice через ярлыки меню Пуск |
| 2026-11-23 | автообновление после проверки: Q02: todo→done |
| 2026-11-23 | бэклог B01–B05; поиск soffice включает AlterOffice |
| 2026-11-23 | `Формы/`: ODF-каталог + FormsCatalog (Linux без MS Office) |
| 2026-11-23 | ветка работ: `feature/pyside6` (фаза 0 закрыта) |
| 2026-11-23 | автообновление после проверки: Q01: todo→done |
| 2026-11-23 | Создан срез по 1.5.5; стартовые статусы |
