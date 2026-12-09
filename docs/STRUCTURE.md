# Структура репозитория

## Исходники и комплект

| Путь | Назначение |
|------|------------|
| `main.py` | Точка входа |
| `ProtocolOHT_next/` | UI, DOCX, журнал, пути |
| `*.py` в корне | Модули данных (Excel, Минтруд, комиссия…) |
| `bundle/` | **Канонический комплект** шаблонов Word, FAQ, XSD, инструкции |
| `tools/` | Проверка, сборка эталона, синхронизация GitHub, уборка |
| `tests/` | Unit-тесты (`python -m unittest discover -s tests`) |
| `docs/` | Документация для разработчиков (`LINUX_BRANCH.md`, `LINUX_DIST.md`) |
| `ui_pyside6/` | Параллельный каркас и план перехода UI на **PySide6** (прод пока tkinter 1.5.5); см. `ui_pyside6/README.md` |
| `ui_pyside6/Формы/` | ODF-шаблоны (`.ods`/`.odt`) для Qt/Linux без MS Excel/Word |

## Портируемые / сборочные копии

| Путь | Назначение |
|------|------------|
| `эталон_сборки/` | Портативная копия для Windows (`tools/update_etalon.py`) — **не в git**, только локально |
| `linux_port/` | Порт на Linux; ветка **`linux`** — см. `docs/LINUX_BRANCH.md`. `release/docx_templates/` — **не в git** (вендор при сборке) |
| `ProtocolOHT_onefile/` | Результат PyInstaller (в `.gitignore`) |
| `ProtocolOOT_linux_build/` | Автономный комплект исходников для сборки на Linux-ВМ (`tools/pack_linux_build.py --zip`) |
| `dist_package_layout.py` | Раскладка готового onedir: `data/docs`, `data/templates`, README в `_internal` |

Готовый onedir (Windows/Linux): `ProtocolOOT_qt` + `_internal/` + `data/{docs,forms_qt,templates}` + `Protokol/` + `Mintrud/`.

## Рабочие данные (локально, в `.gitignore`)

| Путь | Назначение |
|------|------------|
| `protocols.db`, `last_protocol_no.json` | Журнал и настройки (пути к базам — в `app_settings`) |
| `Data_base.xlsx`, `Programs_base.xlsx` | **Канон у exe** — рабочие базы рядом с программой |
| `forms_qt/<версия>/` | Рабочая копия комплекта форм + копия баз после «Выгрузить…» |
| `Protokol/`, `Mintrud/` | Сохранённые протоколы и выгрузки / реестры |
| `local/dist/` | ZIP-сборки Linux и прочие артефакты |
| `local/tmp/` | Временные ODT и `.tmp_*` |

В Qt: **Настройки → Выгрузить базу сотрудников…** / **Выгрузить справочник программ…** — копирует файл рядом с программой и в `forms_qt/`, прописывает путь в настройках.

## Уборка

```bash
python tools/tidy_workspace.py          # что будет удалено
python tools/tidy_workspace.py --apply  # кэши, сборки, linux_port/app, дубликаты bundle/ в корне
python tools/tidy_workspace.py --organize --apply  # ZIP/tmp/реестр из корня → local/, docs/, Mintrud/
python tools/tidy_workspace.py --etalon-only --apply  # мусор в корне эталон_сборки/
```

Или `tidy_workspace.bat` в корне.

Удаляются: `__pycache__`, `.ruff_cache`, `ProtocolOOT_linux_build/`, `ProtocolOOT_linux_build_test_tmp/`, сгенерированный `linux_port/app/`, дубликаты шаблонов в корне (если есть в `bundle/`), случайные `protocols.db` и копии шаблонов в корне `эталон_сборки/` (комплект — в `data/`).

**Не удаляются:** `protocols.db`, Excel и папки `Protokol/`, `Mintrud/` в корне проекта.

## Проверка

```bash
python tools/verify_project.py --no-launch
```

ruff → импорты → unit-тесты.
