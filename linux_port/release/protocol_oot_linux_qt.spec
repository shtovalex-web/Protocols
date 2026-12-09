# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller: ProtocolOOT Qt (Linux, --onedir) — ProtocolOOT_qt + _internal/."""

from pathlib import Path

import PySide6
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

_spec_dir = Path(SPECPATH).resolve()
linux_port = _spec_dir.parent
app = linux_port / "app"
next_dir = app / "ProtocolOHT_next"
bundle = app / "bundle"
forms_root = app / "ui_pyside6" / "Формы"
styles = app / "ui_pyside6" / "app" / "styles"
_ps = Path(PySide6.__file__).resolve().parent

# Версия форм: первый подкаталог Формы/ или плоский каталог
_forms_src = forms_root
if forms_root.is_dir():
    version_dirs = sorted(
        [p for p in forms_root.iterdir() if p.is_dir() and not p.name.startswith(".")],
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    if version_dirs:
        _forms_src = version_dirs[0]
_forms_dest = f"ui_pyside6/Формы/{_forms_src.name}" if _forms_src != forms_root else "ui_pyside6/Формы"

icon_ico = bundle / "icon.ico"
if not icon_ico.is_file():
    icon_ico = app / "icon.ico"

datas = []
if _forms_src.is_dir():
    datas.append((str(_forms_src), _forms_dest))
if styles.is_dir():
    datas.append((str(styles), "ui_pyside6/app/styles"))
for sub in ("platforms", "styles", "imageformats"):
    plug = _ps / "plugins" / sub
    if plug.is_dir():
        datas.append((str(plug), f"PySide6/plugins/{sub}"))
if icon_ico.is_file():
    datas.append((str(icon_ico), "."))

hiddenimports = [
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
    "docx",
    "docx.oxml",
    "openpyxl",
    "pymorphy3",
    "pymorphy3_dicts_ru",
    "fontTools",
    "PySide6.QtCore",
    "PySide6.QtGui",
    "PySide6.QtWidgets",
    "shiboken6",
]
hiddenimports += collect_submodules("openpyxl")
hiddenimports += collect_submodules("pymorphy3")

excludes = [
    "PySide6.QtWebEngine",
    "PySide6.QtWebEngineCore",
    "PySide6.QtWebEngineWidgets",
    "PySide6.QtQml",
    "PySide6.QtQuick",
    "PySide6.QtMultimedia",
    "PySide6.Qt3DCore",
    "PySide6.QtCharts",
    "PySide6.QtDesigner",
    "PySide6.QtTest",
    "tkinter",
    "commission_admin_ui",
    "protocol_ui",
    "pytest",
    "pre_commit",
]

datas += collect_data_files("docx")
try:
    datas += collect_data_files("pymorphy3_dicts_ru")
except Exception:
    pass

a = Analysis(
    [str(app / "main_qt.py")],
    pathex=[str(next_dir), str(app)],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=excludes,
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="ProtocolOOT_qt",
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
    icon=str(icon_ico) if icon_ico.is_file() else None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="ProtocolOOT_qt",
)
