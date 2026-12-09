# Services

Тонкие обёртки над модулями корня репозитория и `ProtocolOHT_next/`.

| Модуль | Статус |
|--------|--------|
| `forms_catalog.py` | готово — `ui_pyside6/Формы` (.ods/.odt) для Linux |
| `employees_service.py` | готово — load/add/archive/restore (+ `from_forms_catalog`) |
| `protocol_build_service.py` | готово — build preview + docx (+ `from_forms_catalog`) |
| `journal_service.py` | готово — save/list/delete/clear + export meta |
| `mintrud_service.py` | готово — export selected ids (+ `from_forms_catalog`) |
| `settings_service.py` | следующий (средне) |
| `update_service.py` | после Settings (средне) |

Правило: без `import tkinter` и без виджетов Qt внутри доменных вызовов.  
Проверка: `tests/test_qt_services_no_tkinter.py` (AST + чистый subprocess-import).

```python
from ui_pyside6.app.services import EmployeesService
from employees_io import EmployeeRecord

svc = EmployeesService(Path("Data_base.xlsx"))
rows = svc.load()
svc.add(EmployeeRecord(fio="…", profession="…"), backup=True)
```

