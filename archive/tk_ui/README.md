# Архив tk-оболочки ProtocolOOT

Tk UI (1.5.x) вынесен сюда **с сохранением обращения и возврата**.

## Обращение (запуск tk)

| Способ | Команда |
|--------|---------|
| Явный bat | `запуск_tk.bat` |
| Переменная | `set PROTOCOL_UI=tk` → `py -3 main.py` |
| Модуль | `py -3 -m archive.tk_ui.run` |

Qt (параллельно): `запуск_qt.bat` / `PROTOCOL_UI=qt` / `main_qt.py`.

## Возврат кода на live-пути

```text
py -3 tools/tk_ui_archive.py restore
```

Снова убрать в архив (на live остаются шимы):

```text
py -3 tools/tk_ui_archive.py archive
py -3 tools/tk_ui_archive.py status
```

## Состав

Список файлов — `MANIFEST.json`. Реализации — каталог `modules/`.  
На прежних путях (`ProtocolOHT_next/protocol_ui.py`, `commission_admin_ui.py`, …) лежат **шимы**, которые грузят код отсюда через `loader.py`.

Доменные модули без UI (`commission_admin.py`, `employees_io.py`, `protocol_docx.py`, …) **не архивируются** — ими пользуются и Qt, и tk.
