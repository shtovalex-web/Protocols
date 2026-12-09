# Архитектура целевого UI (PySide6)

## Слои

```
┌─────────────────────────────────────────┐
│  ui_pyside6/app  (окна, виджеты, QSS)   │  ← только Qt
├─────────────────────────────────────────┤
│  ui_pyside6/app/services (адаптеры)     │  ← тонкие обёртки
├─────────────────────────────────────────┤
│  Корень + ProtocolOHT_next (домен)      │  ← Excel, DOCX, SQLite, Минтруд
├─────────────────────────────────────────┤
│  Файлы пользователя / bundle / data/    │
└─────────────────────────────────────────┘
```

Текущий tk: слои 1–2 смешаны в `protocol_ui.py` + частично в `commission_admin.py`.  
Цель миграции — вернуть UI наверх, домен вниз.

## Зависимости (разрешено / запрещено)

| Модуль | Может импортировать |
|--------|---------------------|
| `app/windows/*` | Qt, widgets, services, **не** openpyxl/docx напрямую |
| `app/services/*` | доменные модули корня / `ProtocolOHT_next` без tk |
| `employees_io`, `protocol_docx`, … | stdlib, openpyxl, docx, sqlite — **без** Qt и tk |
| `main.py` (tk) | как сейчас, до фазы 6 |

## Модели UI

Минимальный набор (без лишних фреймворков):

- `EmployeeListModel` — обёртка над `list[EmployeeRecord]`  
- `ProtocolFormState` — №, дата, флаги программ, tech mode  
- Сигналы Qt: `employeesChanged`, `protocolBuilt(path|text)`, `errorOccurred(msg)`

## Тема

- Источник правды палитр на переходный период: `ProtocolOHT_next/ui_theme.py`  
- В Qt: `app/styles/*.qss` + константы цветов (синхронизировать id схем: grafik / … / nordic)  
- Skill desktop-ui-style: для Qt — по запросу; для tk — nordic уже в skill

## Точки входа

| Файл | Роль |
|------|------|
| `main.py` | прод tk 1.5.5 |
| `ui_pyside6/app/__main__.py` | экспериментальный Qt |
| (позже) `main_qt.py` или env | переключение |

## Шаблоны Qt (`Формы/<версия>/`)

Независимы от Excel tk. Каждая версия каркаса (`APP_PACKAGE_VERSION`) — свой каталог.

| Путь | Роль |
|------|------|
| `ui_pyside6/Формы/<версия>/*.ods` | сотрудники, программы |
| `ui_pyside6/Формы/<версия>/Шаблон_Минтруд_XSD_УМН.xlsx` | шаблон Минтруда (Excel, не ODS) |
| `ui_pyside6/Формы/<версия>/*.odt` | протоколы ОТ / тех. |
| `forms_qt/<версия>/` | рабочая копия у пользователя |
| `FormsCatalog` / `bundled_forms_dir` | ODS-only для данных; выгрузка Минтруда → xlsx+xml |

**Выгрузка:** протоколы → `.odt`; Минтруд на портал → `.xlsx` + `.xml`.  
Временный XLSX-кэш из ODS — только внутри openpyxl.  
Прод tk — `bundle/`; Qt — `*.from_forms_catalog()`.

## Файлы, которые трогать осторожно

Не менять семантику без записи в журнал:

- upsert журнала  
- расчёт программ / V_PROF  
- выгрузка Минтруд  
- пути frozen / каталог data/
