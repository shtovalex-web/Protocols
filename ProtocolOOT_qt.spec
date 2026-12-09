# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_data_files
from PyInstaller.utils.hooks import collect_submodules

datas = [('D:\\Проекты Курсор\\формирование протоколов\\_pyinstaller_build_onedir_qt\\forms_clean\\0.2.0-mvp', 'ui_pyside6/Формы/0.2.0-mvp'), ('D:\\Проекты Курсор\\формирование протоколов\\ui_pyside6\\app\\styles', 'ui_pyside6/app/styles'), ('C:\\Python314\\Lib\\site-packages\\PySide6\\plugins\\platforms', 'PySide6/plugins/platforms'), ('C:\\Python314\\Lib\\site-packages\\PySide6\\plugins\\styles', 'PySide6/plugins/styles'), ('C:\\Python314\\Lib\\site-packages\\PySide6\\plugins\\imageformats', 'PySide6/plugins/imageformats')]
hiddenimports = ['app_paths', 'program_keys', 'commission_admin', 'employees_io', 'excel_data_cache', 'docx_template_protection', 'programs_v_prof', 'v_prof_combinations', 'v_prof_combinations_core', 'mintrud_export', 'mintrud_trained_registry', 'v_program_registry_match', 'russian_genitive', 'protocol_db', 'protocol_errors', 'protocol_paths', 'protocol_journal', 'protocol_docx', 'protocol_output', 'protocol_recovery', 'protocol_app_info', 'bundle_integration', 'ui_pyside6', 'ui_pyside6.app', 'ui_pyside6.app.__main__', 'ui_pyside6.bootstrap_paths', 'docx', 'docx.oxml', 'fontTools', 'fontTools.varLib', 'fontTools.varLib.iup', '_overlapped', 'asyncio.windows_events', 'PySide6.QtCore', 'PySide6.QtGui', 'PySide6.QtWidgets', 'shiboken6']
datas += collect_data_files('docx')
datas += collect_data_files('pymorphy3_dicts_ru')
hiddenimports += collect_submodules('openpyxl')
hiddenimports += collect_submodules('pymorphy3')
hiddenimports += collect_submodules('fontTools')


a = Analysis(
    ['D:\\Проекты Курсор\\формирование протоколов\\main_qt.py'],
    pathex=['D:\\Проекты Курсор\\формирование протоколов\\ProtocolOHT_next', 'D:\\Проекты Курсор\\формирование протоколов'],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['PySide6.QtWebEngine', 'PySide6.QtWebEngineCore', 'PySide6.QtWebEngineWidgets', 'PySide6.QtWebEngineQuick', 'PySide6.QtWebChannel', 'PySide6.QtQml', 'PySide6.QtQuick', 'PySide6.QtQuickWidgets', 'PySide6.QtQuick3D', 'PySide6.QtMultimedia', 'PySide6.QtMultimediaWidgets', 'PySide6.QtBluetooth', 'PySide6.QtNfc', 'PySide6.QtPositioning', 'PySide6.QtLocation', 'PySide6.QtSensors', 'PySide6.QtSerialPort', 'PySide6.Qt3DCore', 'PySide6.Qt3DRender', 'PySide6.QtCharts', 'PySide6.QtDataVisualization', 'PySide6.QtPdf', 'PySide6.QtPdfWidgets', 'PySide6.QtDesigner', 'PySide6.QtTest', 'PySide6.QtSvg', 'PySide6.QtSvgWidgets', 'tkinter', 'commission_admin_ui', 'protocol_ui'],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='ProtocolOOT_qt',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['D:\\Проекты Курсор\\формирование протоколов\\bundle\\icon.ico'],
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='ProtocolOOT_qt',
)
