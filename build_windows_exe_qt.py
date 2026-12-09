# -*- coding: utf-8 -*-
"""
Сборка Qt-клиента ProtocolOOT (PySide6) в папку (PyInstaller --onedir).

Отличие от build_windows_exe.py (tk onefile):
  - вход: main_qt.py;
  - ``--onedir``: ProtocolOOT_qt.exe + _internal/ (без одного огромного onefile);
  - тонкий PySide6 (QtCore/Gui/Widgets + platforms/styles/imageformats);
  - в data/ — инструкции, FAQ, журнал; формы ODS/XLSX + ODT/DOCX из ``ui_pyside6/Формы/<версия>/``.

Запуск:
    py -3.12 -m pip install -r requirements.txt -r requirements-build.txt
    py -3.12 -m pip install PySide6
    py -3.12 build_windows_exe_qt.py
    py -3.12 build_windows_exe_qt.py "D:\\out\\1.6.0-qt"
    py -3 build_windows_exe_qt.py --print-args
    py -3 build_windows_exe_qt.py --print-version

Предпочтителен Python 3.12.
"""

from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent
BUNDLE_DIR = ROOT / "bundle"
NEXT = ROOT / "ProtocolOHT_next"
DEFAULT_OUT_DIR = ROOT / "ProtocolOHT_onedir_qt"
EXE_NAME = "ProtocolOOT_qt"
WORK = ROOT / "_pyinstaller_build_onedir_qt"
SPEC_NAME = "protocol_oot_qt.spec"

DIST_README = """Папка готовой сборки ProtocolOOT Qt (onedir)

Запуск: ProtocolOOT_qt.exe

Не трогайте:
  _internal/     — библиотеки Python/Qt (без них программа не стартует)

Справка и шаблоны:
  data/docs/       — FAQ, инструкции, журнал доработок
  data/forms_qt/   — формы ODS/ODT (сотрудники, программы, бланк)
  data/templates/  — шаблон Минтруда, иконка

Рабочие папки (создаются при работе / в комплекте пустые):
  Protokol/   — сохранённые протоколы
  Mintrud/    — выгрузки на портал
  protocols.db — журнал и настройки (пустая схема при поставке)

Переносите комплект целиком: exe + _internal + data (+ рабочие папки при переезде).
Для PDF/ODT нужен AlterOffice или LibreOffice.
Версия: «Справка» → «О программе…».
"""


def _ensure_project_paths() -> None:
    """ProtocolOHT_next + корень — до импортов ui_pyside6.app.services.*."""
    root_s, next_s = str(ROOT), str(NEXT)
    # как main_qt.py: сначала next, затем root
    while next_s in sys.path:
        sys.path.remove(next_s)
    while root_s in sys.path:
        sys.path.remove(root_s)
    sys.path.insert(0, next_s)
    sys.path.insert(1, root_s)


_ensure_project_paths()

from app_paths import application_resource_data_subdir_name

DATA_SUBDIR = application_resource_data_subdir_name()

# Домен общий с tk (без commission_admin_ui / protocol_ui / desktop_updater UI).
_PYI_HIDDEN = [
    "app_paths",
    "program_keys",
    "commission_admin",
    "employees_io",
    "excel_data_cache",
    "docx_template_protection",
    "programs_v_prof",
    "v_prof_combinations",
    "v_prof_combinations_core",
    "mintrud_export",
    "mintrud_trained_registry",
    "v_program_registry_match",
    "russian_genitive",
    "protocol_db",
    "protocol_errors",
    "protocol_paths",
    "protocol_journal",
    "protocol_docx",
    "protocol_output",
    "protocol_recovery",
    "protocol_app_info",
    "bundle_integration",
    "ui_pyside6",
    "ui_pyside6.app",
    "ui_pyside6.app.__main__",
    "ui_pyside6.bootstrap_paths",
]

_PYI_COLLECT_SUBMODULES = ("openpyxl", "pymorphy3", "fontTools")
_PYI_EXTRA_HIDDEN = (
    "docx",
    "docx.oxml",
    "fontTools",
    "fontTools.varLib",
    "fontTools.varLib.iup",
    "_overlapped",
    "asyncio.windows_events",
)

# Тонкий Qt: только виджеты + плагины platforms/styles/imageformats (без collect-all).
_PYSIDE6_HIDDEN = (
    "PySide6.QtCore",
    "PySide6.QtGui",
    "PySide6.QtWidgets",
    "shiboken6",
)
_PYSIDE6_PLUGIN_SUBDIRS = ("platforms", "styles", "imageformats")
_PYSIDE6_EXCLUDE = (
    "PySide6.QtWebEngine",
    "PySide6.QtWebEngineCore",
    "PySide6.QtWebEngineWidgets",
    "PySide6.QtWebEngineQuick",
    "PySide6.QtWebChannel",
    "PySide6.QtQml",
    "PySide6.QtQuick",
    "PySide6.QtQuickWidgets",
    "PySide6.QtQuick3D",
    "PySide6.QtMultimedia",
    "PySide6.QtMultimediaWidgets",
    "PySide6.QtBluetooth",
    "PySide6.QtNfc",
    "PySide6.QtPositioning",
    "PySide6.QtLocation",
    "PySide6.QtSensors",
    "PySide6.QtSerialPort",
    "PySide6.Qt3DCore",
    "PySide6.Qt3DRender",
    "PySide6.QtCharts",
    "PySide6.QtDataVisualization",
    "PySide6.QtPdf",
    "PySide6.QtPdfWidgets",
    "PySide6.QtDesigner",
    "PySide6.QtTest",
    "PySide6.QtSvg",
    "PySide6.QtSvgWidgets",
    "tkinter",
    "commission_admin_ui",
    "protocol_ui",
)

# Справка и шаблоны в data/ рядом с exe; формы Qt копируются отдельно.
BUNDLE_FILES = [
    "icon.ico",
    "icon.png",
    "Шаблон_Минтруд_XSD_УМН.xlsx",
    "ЖУРНАЛ_ДОРАБОТОК.md",
    "FAQ.md",
    "ИНСТРУКЦИЯ_для_пользователя.md",
    "ПОДРОБНАЯ_ИНСТРУКЦИЯ_для_пользователя.md",
    "ПОДРОБНАЯ_ИНСТРУКЦИЯ_для_пользователя.docx",
    "ИНСТРУКЦИЯ_оформление_протоколов_Минтруд.md",
    "ИНСТРУКЦИЯ_оформление_протоколов_Минтруд.docx",
]

# Комплект форм: двойной формат ODF + Word/Excel; без before_edit / кэшей.
_FORMS_SHIP_NAMES = frozenset(
    {
        "Data_base.ods",
        "Data_base.xlsx",
        "Programs_base.ods",
        "Programs_base.xlsx",
        "Programs_base_OT.xlsx",
        "Programs_base_OT.ods",
        "default_protocol.odt",
        "default_protocol.docx",
        "default_protocol_tehnicheskiy.odt",
        "default_protocol_tehnicheskiy.docx",
        "Шаблон_Минтруд_XSD_УМН.xlsx",
        "Шаблон_Минтруд_XSD_УМН.ods",
    }
)

# Рабочие данные пользователя рядом с exe — не поставлять и вычищать из папки сборки.
_RUNTIME_DIRT_NAMES = (
    "protocols.db",
    "protocols.db-journal",
    "protocols.db-wal",
    "protocols.db-shm",
    ".office_cache",
    "Protokol",
    "Mintrud",
    "qt_launch_error.log",
    "error.log",
)


def _bundle_src(name: str) -> Path:
    p = BUNDLE_DIR / name
    if p.is_file():
        return p
    return ROOT / name


def _app_version() -> str:
    _ensure_project_paths()
    from protocol_app_info import APP_VERSION

    return (APP_VERSION or "").strip()


def _qt_forms_src() -> Path:
    """Каталог Формы/<версия>/ без опоры на sys.path вызывающего."""
    _ensure_project_paths()
    from ui_pyside6.app import APP_PACKAGE_VERSION
    from ui_pyside6.app.services.forms_catalog import bundled_forms_dir

    return bundled_forms_dir(APP_PACKAGE_VERSION)


def _write_empty_data_base_ods(dest: Path) -> Path:
    """Пустой Data_base.ods для поставки (только заголовки, без сотрудников)."""
    import tempfile

    _ensure_project_paths()
    from bundle_integration import export_workbook_as_ods
    from employees_io import write_template_data_base_workbook

    dest = Path(dest)
    dest.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="protoot_empty_db_") as tmp:
        xlsx = Path(tmp) / "Data_base.xlsx"
        write_template_data_base_workbook(xlsx)
        return export_workbook_as_ods(xlsx, dest)


def _write_empty_data_base_xlsx(dest: Path) -> Path:
    """Пустой Data_base.xlsx для поставки (только заголовки)."""
    _ensure_project_paths()
    from employees_io import write_template_data_base_workbook

    dest = Path(dest)
    dest.parent.mkdir(parents=True, exist_ok=True)
    write_template_data_base_workbook(dest)
    return dest


def _stage_clean_forms_dir(staging_root: Path) -> Path:
    """Скопировать в staging шаблоны: Data_base — пустой (ods+xlsx), остальное — как в исходниках."""
    src = _qt_forms_src()
    dest = staging_root / "forms_clean" / src.name
    if dest.exists():
        shutil.rmtree(dest)
    dest.mkdir(parents=True, exist_ok=True)
    copied = 0
    skip_data = {"Data_base.ods", "Data_base.xlsx"}
    for name in sorted(_FORMS_SHIP_NAMES):
        if name in skip_data:
            continue
        item = src / name
        if item.is_file():
            shutil.copy2(item, dest / name)
            copied += 1
    _write_empty_data_base_ods(dest / "Data_base.ods")
    _write_empty_data_base_xlsx(dest / "Data_base.xlsx")
    copied += 2
    if copied == 0:
        raise FileNotFoundError(f"Нет шаблонов форм для сборки в {src}")
    return dest


def _clean_runtime_dirt(out_dir: Path) -> list[str]:
    """Удалить protocols.db, кэши и прочие пользовательские артефакты из папки сборки."""
    removed: list[str] = []
    for name in _RUNTIME_DIRT_NAMES:
        path = out_dir / name
        if not path.exists():
            continue
        try:
            if path.is_dir():
                shutil.rmtree(path)
            else:
                path.unlink()
            removed.append(name)
        except OSError as err:
            print(f"  Внимание: не удалось удалить {name}: {err}", file=sys.stderr)
    return removed


def _write_empty_protocols_db(out_dir: Path) -> Path:
    """Пустая схема БД рядом с exe (без журнала/комиссии/кэша данных пользователя)."""
    _ensure_project_paths()
    from protocol_db import init_protocols_db_file

    db_path = out_dir / "protocols.db"
    if db_path.exists():
        db_path.unlink()
    init_protocols_db_file(db_path)
    return db_path


def _sep_add_data() -> str:
    return ";" if sys.platform == "win32" else ":"


def _pyside6_plugin_datas() -> list[tuple[Path, str]]:
    """Только нужные Qt-плагины (не весь пакет PySide6)."""
    import PySide6

    base = Path(PySide6.__file__).resolve().parent / "plugins"
    out: list[tuple[Path, str]] = []
    for sub in _PYSIDE6_PLUGIN_SUBDIRS:
        src = base / sub
        if src.is_dir():
            out.append((src, f"PySide6/plugins/{sub}"))
    return out


def build_pyinstaller_args(
    *,
    out_dir: Path,
    work_dir: Path | None = None,
    forms_dir: Path | None = None,
) -> list[str]:
    """Аргументы ``python -m PyInstaller`` для Qt onefile (без запуска)."""
    work = work_dir or WORK
    forms = forms_dir if forms_dir is not None else _qt_forms_src()
    forms_dest = f"ui_pyside6/Формы/{forms.name}"
    sep = _sep_add_data()
    styles = ROOT / "ui_pyside6" / "app" / "styles"
    args: list[str] = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--onedir",
        "--windowed",
        f"--name={EXE_NAME}",
        f"--distpath={out_dir}",
        f"--workpath={work}",
        f"--specpath={ROOT}",
        f"--paths={NEXT}",
        f"--paths={ROOT}",
        f"--add-data={forms}{sep}{forms_dest}",
        "--collect-data=docx",
    ]
    if styles.is_dir():
        args.append(f"--add-data={styles}{sep}ui_pyside6/app/styles")
    for src, dest in _pyside6_plugin_datas():
        args.append(f"--add-data={src}{sep}{dest}")
    ico = _bundle_src("icon.ico")
    if ico.is_file():
        args.append(f"--icon={ico}")
    for mod in _PYI_HIDDEN:
        args.append(f"--hidden-import={mod}")
    for mod in _PYI_EXTRA_HIDDEN:
        args.append(f"--hidden-import={mod}")
    for mod in _PYSIDE6_HIDDEN:
        args.append(f"--hidden-import={mod}")
    for mod in _PYSIDE6_EXCLUDE:
        args.append(f"--exclude-module={mod}")
    for pkg in _PYI_COLLECT_SUBMODULES:
        args.append(f"--collect-submodules={pkg}")
    try:
        import pymorphy3_dicts_ru  # noqa: F401

        args.append("--collect-data=pymorphy3_dicts_ru")
    except ImportError:
        pass
    args.append(str(ROOT / "main_qt.py"))
    return args


def write_spec_file(path: Path | None = None) -> Path:
    """Записать ``protocol_oot_qt.spec`` (маркер фазы 5 / Q14). Пути — относительно SPECPATH."""
    dest = path or (ROOT / SPEC_NAME)
    forms = _qt_forms_src()
    forms_rel = forms.relative_to(ROOT).as_posix()
    forms_dest = f"ui_pyside6/Формы/{forms.name}"
    hidden = list(_PYI_HIDDEN) + list(_PYI_EXTRA_HIDDEN) + list(_PYSIDE6_HIDDEN)
    excludes = list(_PYSIDE6_EXCLUDE)
    plugin_lines = ",\n    ".join(
        f'(str(_PS / "plugins" / "{sub}"), "PySide6/plugins/{sub}")'
        for sub in _PYSIDE6_PLUGIN_SUBDIRS
    )
    content = f'''# -*- mode: python ; coding: utf-8 -*-
# Автогенерация: build_windows_exe_qt.write_spec_file() — тонкая сборка без collect-all.
# Сборка: py -3.12 -m PyInstaller --noconfirm {SPEC_NAME}

from pathlib import Path

import PySide6

block_cipher = None
_SPEC_ROOT = Path(SPECPATH).resolve()
_NEXT = _SPEC_ROOT / "ProtocolOHT_next"
_FORMS = _SPEC_ROOT / "{forms_rel}"
_FORMS_DEST = r"{forms_dest}"
_PS = Path(PySide6.__file__).resolve().parent
_STYLES = _SPEC_ROOT / "ui_pyside6" / "app" / "styles"

_datas = [
    (str(_FORMS), _FORMS_DEST),
    (str(_STYLES), "ui_pyside6/app/styles"),
    {plugin_lines},
]

a = Analysis(
    [str(_SPEC_ROOT / "main_qt.py")],
    pathex=[str(_NEXT), str(_SPEC_ROOT)],
    binaries=[],
    datas=_datas,
    hiddenimports={hidden!r},
    hookspath=[],
    hooksconfig={{}},
    runtime_hooks=[],
    excludes={excludes!r},
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="{EXE_NAME}",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="{EXE_NAME}",
)
'''
    dest.write_text(content, encoding="utf-8")
    return dest


def _flatten_onedir_into(out_dir: Path, staged_dir: Path) -> Path:
    """Перенести содержимое ``dist/ProtocolOOT_qt/`` в ``out_dir`` (exe + _internal)."""
    exe = staged_dir / f"{EXE_NAME}.exe"
    if not exe.is_file():
        raise FileNotFoundError(f"Не найден {exe}")
    if staged_dir.resolve() == out_dir.resolve():
        return exe
    out_dir.mkdir(parents=True, exist_ok=True)
    for item in list(staged_dir.iterdir()):
        dest = out_dir / item.name
        if dest.exists():
            if dest.is_dir():
                shutil.rmtree(dest)
            else:
                dest.unlink()
        shutil.move(str(item), str(dest))
    try:
        staged_dir.rmdir()
    except OSError:
        pass
    return out_dir / f"{EXE_NAME}.exe"


def _copy_bundle_asset(src: Path, dst: Path) -> bool:
    try:
        shutil.copy2(src, dst)
        return True
    except OSError as error:
        print(f"  Внимание: не удалось скопировать {dst.name}: {error}", file=sys.stderr)
        return False


def _copy_qt_forms_to_data(data_dir: Path, forms_dir: Path | None = None) -> int:
    """Дублировать очищенный комплект Форм в data/ рядом с exe."""
    src = forms_dir if forms_dir is not None else _stage_clean_forms_dir(WORK)
    dest = data_dir / "forms_qt" / src.name
    if dest.exists():
        shutil.rmtree(dest)
    shutil.copytree(src, dest)
    return sum(1 for _ in dest.rglob("*") if _.is_file())


def _write_update_info(data_dir: Path) -> Path:
    _ensure_project_paths()
    from protocol_app_info import APP_VERSION
    from update_info import write_update_info

    version = (APP_VERSION or "").strip()
    if not version:
        raise ValueError("APP_VERSION пуст")
    return write_update_info(
        data_dir,
        version=f"{version}-qt",
        released=date.today().isoformat(),
    )


def main() -> int:
    os.chdir(ROOT)
    if len(sys.argv) == 2 and sys.argv[1] == "--print-version":
        version = _app_version()
        if not version:
            print("?", file=sys.stderr)
            return 1
        print(version)
        return 0

    if len(sys.argv) == 2 and sys.argv[1] == "--print-args":
        args = build_pyinstaller_args(out_dir=DEFAULT_OUT_DIR)
        print(json.dumps(args, ensure_ascii=False, indent=2))
        return 0

    if len(sys.argv) == 2 and sys.argv[1] == "--write-spec":
        path = write_spec_file()
        print(path)
        return 0

    try:
        import PyInstaller  # noqa: F401
    except ImportError:
        print(
            "Установите PyInstaller: py -3.12 -m pip install -r requirements-build.txt",
            file=sys.stderr,
        )
        return 1

    try:
        import PySide6  # noqa: F401
    except ImportError:
        print("Установите PySide6: py -3.12 -m pip install PySide6", file=sys.stderr)
        return 1

    if sys.version_info >= (3, 14):
        print(
            "\nВНИМАНИЕ: Python 3.14+ — для onefile предпочтителен py -3.12 "
            "build_windows_exe_qt.py …\n",
            file=sys.stderr,
        )

    # Актуализировать spec рядом со скриптом (артефакт Q14).
    write_spec_file()

    if len(sys.argv) > 1:
        out_arg = " ".join(sys.argv[1:]).strip().strip('"')
        out_dir = Path(out_arg).expanduser().resolve()
    else:
        out_dir = DEFAULT_OUT_DIR
    out_dir.mkdir(parents=True, exist_ok=True)

    # Не тащить старые protocols.db / .office_cache из прошлой выкладки.
    dirt = _clean_runtime_dirt(out_dir)
    if dirt:
        print("Очистка папки сборки от рабочих данных:", ", ".join(dirt))

    WORK.mkdir(parents=True, exist_ok=True)
    clean_forms = _stage_clean_forms_dir(WORK)
    print(
        f"Формы в комплект: {clean_forms} "
        f"({len(list(clean_forms.iterdir()))} файлов; Data_base пустой, Programs_base как есть)"
    )

    # PyInstaller кладёт onedir в distpath/<name>/; затем выравниваем в out_dir.
    args = build_pyinstaller_args(out_dir=out_dir, forms_dir=clean_forms)
    print(
        "PyInstaller Qt: --onedir --windowed, slim PySide6 "
        "(QtCore/Gui/Widgets + platforms/styles/imageformats), выход:",
        out_dir,
    )
    r = subprocess.run(args, cwd=str(ROOT))
    if r.returncode != 0:
        return r.returncode

    staged = out_dir / EXE_NAME
    try:
        exe = _flatten_onedir_into(out_dir, staged)
    except FileNotFoundError as err:
        print("Ошибка:", err, file=sys.stderr)
        return 1
    if not exe.is_file():
        print("Ошибка: не найден", exe, file=sys.stderr)
        return 1
    if not (out_dir / "_internal").is_dir():
        print("Ошибка: нет папки _internal (ожидался onedir).", file=sys.stderr)
        return 1

    data_dir = out_dir / DATA_SUBDIR
    data_dir.mkdir(parents=True, exist_ok=True)
    for name in BUNDLE_FILES:
        src = _bundle_src(name)
        if src.is_file():
            _copy_bundle_asset(src, data_dir / name)
    faq_src = _bundle_src("FAQ.md")
    if faq_src.is_file():
        _copy_bundle_asset(faq_src, data_dir / "FAQ.txt")
    n_forms = _copy_qt_forms_to_data(data_dir, forms_dir=clean_forms)
    try:
        _write_update_info(data_dir)
    except (ImportError, ValueError, OSError) as err:
        print(f"  Внимание: update_info.json: {err}", file=sys.stderr)

    (out_dir / "ИНСТРУКЦИЯ_папки_сборки.txt").write_text(DIST_README, encoding="utf-8")

    # Снова вычистить runtime-dirt и положить пустую БД (схема без данных).
    _clean_runtime_dirt(out_dir)
    try:
        db = _write_empty_protocols_db(out_dir)
        print(f"  protocols.db: пустая схема ({db})")
    except (OSError, ImportError, ValueError) as err:
        print(f"  Внимание: пустая БД не создана: {err}", file=sys.stderr)

    from dist_package_layout import finalize_release_root

    finalize_release_root(out_dir)
    print("  раскладка: data/docs, data/templates, Protokol/, Mintrud/")

    print(f"Готово: {exe}")
    print(f"  onedir: exe + _internal/; data/: формы Qt ({n_forms} файлов) + инструкции; БД пустая")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
