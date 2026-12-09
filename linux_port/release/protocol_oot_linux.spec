# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller: ProtocolOOT (Linux, один бинарник, tkinter)."""

from pathlib import Path

from PyInstaller.utils.hooks import collect_all, collect_data_files, collect_submodules

# SPECPATH — каталог со .spec (release/)
_spec_dir = Path(SPECPATH).resolve()
linux_port = _spec_dir.parent
app = linux_port / "app"
next_dir = app / "ProtocolOHT_next"
bundle = app / "bundle"
hooks_dir = _spec_dir / "hooks"

datas = []
binaries = []
icon_ico = bundle / "icon.ico"
if not icon_ico.is_file():
    icon_ico = app / "icon.ico"
if icon_ico.is_file():
    datas.append((str(icon_ico), "."))

hiddenimports = [
    "app_paths",
    "program_keys",
    "clipboard_ui",
    "commission_admin",
    "employees_io",
    "excel_data_cache",
    "docx_template_protection",
    "programs_v_prof",
    "v_prof_combinations",
    "faq_viewer",
    "mintrud_export",
    "mintrud_trained_registry",
    "v_program_registry_match",
    "russian_genitive",
    "fpdf",
    "protocol_db",
    "protocol_errors",
    "protocol_paths",
    "protocol_journal",
    "protocol_docx",
    "protocol_output",
    "protocol_recovery",
    "protocol_app_info",
    "protocol_ui",
    "protocol_embedded_assets",
    "protocol_updater_config",
    "startup_update",
    "update_config",
    "update_scan",
    "update_installer",
    "update_data_installer",
    "update_info",
    "update_manifest",
    "update_bundle_files",
    "update_success",
    "pending_changelog",
    "changelog_dialog",
    "version_compare",
    "windows_app_bundle",
    "desktop_updater",
    "docx",
    "docx.oxml",
    "openpyxl",
    "pymorphy2",
    "pymorphy2_dicts_ru",
    "pymorphy3",
    "pymorphy3_dicts_ru",
]
hiddenimports += collect_submodules("openpyxl")
hiddenimports += collect_submodules("pymorphy2")
hiddenimports += collect_submodules("desktop_updater")

# python-docx: templates обязательны (иначе FileNotFoundError default-header.xml в onefile)
docx_datas, docx_binaries, docx_hidden = collect_all("docx")
datas += docx_datas
binaries += docx_binaries
hiddenimports += docx_hidden
datas += collect_data_files("docx")
# Вендор в комплекте — пофайлово (PyInstaller datas = файл → каталог назначения)
_vendored_templates = _spec_dir / "docx_templates"
_template_root = _vendored_templates
if not (_template_root / "default-header.xml").is_file():
    try:
        import docx as _docx_pkg

        _template_root = Path(_docx_pkg.__file__).resolve().parent / "templates"
    except Exception as exc:  # noqa: BLE001
        print("WARN: docx templates:", exc)
        _template_root = _vendored_templates
if _template_root.is_dir():
    for _f in _template_root.rglob("*"):
        if not _f.is_file():
            continue
        _rel = _f.relative_to(_template_root).as_posix()
        _dest = "docx/templates"
        if "/" in _rel:
            _dest = "docx/templates/" + str(Path(_rel).parent).replace("\\", "/")
        datas.append((str(_f), _dest))

if not any("default-header.xml" in str(s).replace("\\", "/") for s, _ in datas):
    raise SystemExit(
        "PyInstaller: в datas нет default-header.xml — нужен release/docx_templates/ "
        "или python-docx в venv"
    )
print(f"docx datas OK (entries={len(datas)}, collect_all={len(docx_datas)})")

datas += collect_data_files("pymorphy2_dicts_ru")
import importlib.util

if importlib.util.find_spec("pymorphy3_dicts_ru") is not None:
    datas += collect_data_files("pymorphy3_dicts_ru")
    hiddenimports += collect_submodules("pymorphy3")

a = Analysis(
    [str(app / "main.py")],
    pathex=[str(next_dir), str(app)],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[str(hooks_dir)] if hooks_dir.is_dir() else [],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["pytest", "pre_commit"],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name="ProtocolOOT",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=str(icon_ico) if icon_ico.is_file() else None,
)
