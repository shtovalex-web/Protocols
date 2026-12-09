# Шаблоны Qt — свой комплект на каждую версию

**Независимо от Excel tk** (`Data_base.xlsx` в корне / у пользователя).

При смене версии каркаса создаётся **новый** подкаталог (копия предыдущего комплекта):

```text
py -3 tools/bump_qt_forms_version.py 0.3.0-mvp
py -3 tools/bump_qt_forms_version.py --ensure
```

Структура:

```text
Формы/
  README.md
  0.2.0-mvp/          ← APP_PACKAGE_VERSION
    Data_base.ods
    Programs_base.ods
    Шаблон_Минтруд_XSD_УМН.xlsx
    default_protocol.odt
    default_protocol_tehnicheskiy.odt
```

| Файл | Назначение |
|------|------------|
| `Data_base.ods` | Сотрудники (лист rabotnik), лист komission |
| `Programs_base.ods` | Программы обучения |
| `Шаблон_Минтруд_XSD_УМН.xlsx` | Шаблон Минтруда (**Excel**, maps/XSD портала — не ODS) |
| `default_protocol.odt` | Протокол ОТ |
| `default_protocol_tehnicheskiy.odt` | Технический протокол |

**Канон Qt (Win = Linux):**
- протоколы → `.odt`;
- сотрудники/программы → **только `.ods`**;
- шаблон Минтруда → **`.xlsx`** (как в tk); выгрузка на сайт → `.xlsx` + `.xml`.

Доступ: `FormsCatalog` / `bundled_forms_dir()` / `ensure_qt_forms_workdir()`  
(рабочая копия: `<каталог_программы>/forms_qt/<версия>/`).

```text
set PROTOCOLOOT_SOFFICE=D:\Program Files\AlterOffice\program\aoffice.exe
```
