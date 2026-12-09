# -*- mode: python ; coding: utf-8 -*-
# Автогенерация: build_windows_exe_qt.write_spec_file() — тонкая сборка без collect-all.
# Сборка: py -3.12 -m PyInstaller --noconfirm protocol_oot_qt.spec

from pathlib import Path

import PySide6

block_cipher = None
_SPEC_ROOT = Path(SPECPATH).resolve()
_NEXT = _SPEC_ROOT / "ProtocolOHT_next"
_FORMS = _SPEC_ROOT / "ui_pyside6/Формы/0.2.0-mvp"
_FORMS_DEST = r"ui_pyside6/Формы/0.2.0-mvp"
_PS = Path(PySide6.__file__).resolve().parent
_STYLES = _SPEC_ROOT / "ui_pyside6" / "app" / "styles"

_datas = [
    (str(_FORMS), _FORMS_DEST),
    (str(_STYLES), "ui_pyside6/app/styles"),
    (str(_PS / "plugins" / "platforms"), "PySide6/plugins/platforms"),
    (str(_PS / "plugins" / "styles"), "PySide6/plugins/styles"),
    (str(_PS / "plugins" / "imageformats"), "PySide6/plugins/imageformats"),
]

a = Analysis(
    [str(_SPEC_ROOT / "main_qt.py")],
    pathex=[str(_NEXT), str(_SPEC_ROOT)],
    binaries=[],
    datas=_datas,
    hiddenimports=['app_paths', 'program_keys', 'commission_admin', 'employees_io', 'excel_data_cache', 'docx_template_protection', 'programs_v_prof', 'v_prof_combinations', 'v_prof_combinations_core', 'mintrud_export', 'mintrud_trained_registry', 'v_program_registry_match', 'russian_genitive', 'protocol_db', 'protocol_errors', 'protocol_paths', 'protocol_journal', 'protocol_docx', 'protocol_output', 'protocol_recovery', 'protocol_app_info', 'bundle_integration', 'ui_pyside6', 'ui_pyside6.app', 'ui_pyside6.app.__main__', 'ui_pyside6.bootstrap_paths', 'docx', 'docx.oxml', 'fontTools', 'fontTools.varLib', 'fontTools.varLib.iup', '_overlapped', 'asyncio.windows_events', 'PySide6.QtCore', 'PySide6.QtGui', 'PySide6.QtWidgets', 'shiboken6'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['PySide6.QtWebEngine', 'PySide6.QtWebEngineCore', 'PySide6.QtWebEngineWidgets', 'PySide6.QtWebEngineQuick', 'PySide6.QtWebChannel', 'PySide6.QtQml', 'PySide6.QtQuick', 'PySide6.QtQuickWidgets', 'PySide6.QtQuick3D', 'PySide6.QtMultimedia', 'PySide6.QtMultimediaWidgets', 'PySide6.QtBluetooth', 'PySide6.QtNfc', 'PySide6.QtPositioning', 'PySide6.QtLocation', 'PySide6.QtSensors', 'PySide6.QtSerialPort', 'PySide6.Qt3DCore', 'PySide6.Qt3DRender', 'PySide6.QtCharts', 'PySide6.QtDataVisualization', 'PySide6.QtPdf', 'PySide6.QtPdfWidgets', 'PySide6.QtDesigner', 'PySide6.QtTest', 'PySide6.QtSvg', 'PySide6.QtSvgWidgets', 'tkinter', 'commission_admin_ui', 'protocol_ui'],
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
