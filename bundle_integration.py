# -*- coding: utf-8 -*-
"""Файлы комплекта bundle/: поиск .docx/.odt, .xlsx/.ods и конвертация для openpyxl/python-docx."""

from __future__ import annotations

import logging
import os
import shutil
import subprocess
import sys
from pathlib import Path

from app_paths import application_bundle_dir, application_exe_dir, application_user_dir

_logger = logging.getLogger(__name__)

OPENPYXL_EXTENSIONS = frozenset({".xlsx", ".xlsm"})
WORD_TEMPLATE_EXTENSIONS = frozenset({".docx", ".docm"})
LIBREOFFICE_SPREADSHEET_EXTENSIONS = frozenset({".ods", ".xls"})
LIBREOFFICE_WORD_EXTENSIONS = frozenset({".odt"})


class BundleOfficeConvertError(Exception):
    """Не удалось прочитать ODS/ODT — нет LibreOffice/AlterOffice или ошибка конвертации."""


def subprocess_no_window_kwargs() -> dict[str, int]:
    """kwargs для ``subprocess.run``/``Popen``: без мигающей консоли (PyInstaller --windowed)."""
    if sys.platform != "win32":
        return {}
    # CREATE_NO_WINDOW = 0x08000000; getattr — на случай урезанных сборок stdlib
    flag = int(getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000))
    return {"creationflags": flag}


def office_cache_dir() -> Path:
    p = application_user_dir() / ".office_cache"
    p.mkdir(parents=True, exist_ok=True)
    return p


_OFFICE_SUITE_DIR_NAMES: tuple[str, ...] = (
    "AlterOffice",
    "АльтОфис",
    "LibreOffice",
    "OpenOffice",
    "OpenOffice 4",
    "R7-Office",
    "Р7-Офис",
)

# AlterOffice (ПК пользователя): D:\Program Files\AlterOffice\program\aoffice.exe
_WINDOWS_SUITE_EXE_REL: tuple[Path, ...] = (
    Path("program") / "aoffice.exe",
    Path("program") / "soffice.exe",
    Path("program") / "aoffice.com",
    Path("App") / "soffice.exe",
    Path("soffice.exe"),
    Path("aoffice.exe"),
)


def _windows_program_files_roots() -> tuple[Path, ...]:
    """Корни Program Files на всех доступных дисках (C:, D:, …)."""
    roots: list[Path] = []
    for env_key in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
        root = os.environ.get(env_key)
        if root:
            roots.append(Path(root))
    for letter in "CDEFGHIJKLMNOPQRSTUVWXYZ":
        for name in ("Program Files", "Program Files (x86)"):
            p = Path(f"{letter}:/{name}")
            if p.is_dir():
                roots.append(p)
    seen: set[str] = set()
    out: list[Path] = []
    for r in roots:
        key = str(r).lower()
        if key in seen:
            continue
        seen.add(key)
        out.append(r)
    return tuple(out)


def _ps_single_quote(value: str) -> str:
    """Экранирование строки для одинарных кавычек PowerShell."""
    return "'" + value.replace("'", "''") + "'"


def _resolve_windows_lnk_target(lnk: Path) -> Path | None:
    """Цель ярлыка .lnk через WScript.Shell (Windows)."""
    if sys.platform != "win32" or not lnk.is_file():
        return None
    script = (
        f"$s=(New-Object -ComObject WScript.Shell)"
        f".CreateShortcut({_ps_single_quote(str(lnk))});"
        "$s.TargetPath"
    )
    try:
        completed = subprocess.run(
            [
                "powershell",
                "-NoProfile",
                "-NonInteractive",
                "-ExecutionPolicy",
                "Bypass",
                "-Command",
                script,
            ],
            capture_output=True,
            text=True,
            timeout=20,
            check=False,
            **subprocess_no_window_kwargs(),
        )
    except (OSError, subprocess.TimeoutExpired):
        return None
    target = (completed.stdout or "").strip().strip('"')
    if not target:
        return None
    return Path(target)


def _install_base_from_suite_exe(exe: Path) -> Path | None:
    """Из ``…/AlterOffice/program/acell.exe`` → ``…/AlterOffice``."""
    try:
        resolved = exe.resolve()
    except OSError:
        resolved = exe
    parent = resolved.parent
    if parent.name.lower() == "program":
        return parent.parent
    return parent


def _alteroffice_start_menu_dirs() -> tuple[Path, ...]:
    """Каталоги ярлыков AlterOffice в меню Пуск (machine + user)."""
    dirs: list[Path] = [
        Path(r"C:\ProgramData\Microsoft\Windows\Start Menu\Programs\AlterOffice"),
    ]
    appdata = os.environ.get("APPDATA")
    if appdata:
        dirs.append(
            Path(appdata) / "Microsoft" / "Windows" / "Start Menu" / "Programs" / "AlterOffice"
        )
    return tuple(dirs)


def _bases_from_start_menu_shortcuts(
    menu_dirs: tuple[Path, ...] | None = None,
) -> tuple[Path, ...]:
    """Каталоги установки AlterOffice по ярлыкам меню Пуск (ACell/AText → program/)."""
    bases: list[Path] = []
    for menu in menu_dirs if menu_dirs is not None else _alteroffice_start_menu_dirs():
        if not menu.is_dir():
            continue
        for lnk in sorted(menu.glob("*.lnk")):
            target = _resolve_windows_lnk_target(lnk)
            if target is None:
                continue
            base = _install_base_from_suite_exe(target)
            if base is not None:
                bases.append(base)
    seen: set[str] = set()
    out: list[Path] = []
    for b in bases:
        key = str(b).lower()
        if key in seen:
            continue
        seen.add(key)
        out.append(b)
    return tuple(out)


def _windows_office_suite_bases() -> tuple[Path, ...]:
    """Типовые каталоги установки AlterOffice / LO / совместимых пакетов (Windows)."""
    bases: list[Path] = []
    for root_p in _windows_program_files_roots():
        for name in _OFFICE_SUITE_DIR_NAMES:
            bases.append(root_p / name)
        for vendor in (
            "Новые облачные технологии",
            "New Cloud Technologies",
        ):
            bases.append(root_p / vendor / "AlterOffice")
    # Ярлыки меню Пуск (ACell.lnk → D:\…\AlterOffice\program\acell.exe)
    bases.extend(_bases_from_start_menu_shortcuts())
    # Частые пути, если ярлыки недоступны
    bases.append(Path(r"D:\Program Files\AlterOffice"))
    bases.append(Path(r"C:\Program Files\AlterOffice"))
    seen: set[str] = set()
    out: list[Path] = []
    for b in bases:
        key = str(b).lower()
        if key in seen:
            continue
        seen.add(key)
        out.append(b)
    return tuple(out)


def find_office_suite_soffice() -> str | None:
    """Путь к конвертеру ODF (AlterOffice ``aoffice.exe`` / LibreOffice ``soffice``).

    Порядок: ``PROTOCOLOOT_SOFFICE`` → PATH → каталоги установки Windows
    (в т.ч. ``D:\\Program Files\\AlterOffice``).
    """
    env = (os.environ.get("PROTOCOLOOT_SOFFICE") or "").strip().strip('"')
    if env:
        p = Path(env)
        if p.is_file():
            return str(p.resolve())
    for name in ("soffice", "aoffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    if sys.platform == "win32":
        for base in _windows_office_suite_bases():
            for rel in _WINDOWS_SUITE_EXE_REL:
                exe = base / rel
                if exe.is_file():
                    return str(exe.resolve())
    return None


def _path_needs_ascii_staging(path: Path) -> bool:
    """AlterOffice часто не открывает исходник, если в пути есть не-ASCII (напр. «Формы»)."""
    try:
        str(path).encode("ascii")
    except UnicodeEncodeError:
        return True
    return False


def _libreoffice_soffice() -> str | None:
    """Совместимое имя: то же, что ``find_office_suite_soffice``."""
    return find_office_suite_soffice()


def find_bundle_asset(stem: str, *extensions: str) -> Path | None:
    """Ищет файл в bundle/ и в каталоге программы (stem + расширение)."""
    ext_list = extensions or (".xlsx", ".docx")
    dirs: list[Path] = []
    for d in (application_bundle_dir(), application_exe_dir()):
        if d not in dirs:
            dirs.append(d)
    for folder in dirs:
        for ext in ext_list:
            if not ext.startswith("."):
                ext = f".{ext}"
            p = folder / f"{stem}{ext}"
            if p.is_file():
                return p.resolve()
    return None


def _cache_target(source: Path, target_ext: str) -> Path:
    ext = target_ext if target_ext.startswith(".") else f".{target_ext}"
    stamp = int(source.stat().st_mtime)
    safe = source.name.replace(" ", "_")
    return office_cache_dir() / f"{safe}.{stamp}{ext}"


def _convert_via_libreoffice(source: Path, target_ext: str) -> Path:
    src = source.expanduser().resolve()
    if not src.is_file():
        raise BundleOfficeConvertError(f"Файл не найден:\n{src}")
    ext = target_ext.lstrip(".").lower()
    cached = _cache_target(src, ext)
    if cached.is_file() and cached.stat().st_mtime >= src.stat().st_mtime:
        return cached
    lo = find_office_suite_soffice()
    if lo is None:
        raise BundleOfficeConvertError(
            f"Для файла «{src.name}» нужна конвертация в .{ext} через "
            "AlterOffice (aoffice.exe) или LibreOffice (soffice).\n"
            "Установите AlterOffice/LibreOffice, задайте "
            "PROTOCOLOOT_SOFFICE=полный\\путь\\к\\aoffice.exe "
            "(пример: D:\\Program Files\\AlterOffice\\program\\aoffice.exe) "
            "или положите рядом с программой версию "
            f"в формате .{ext} (например из bundle/ скопируйте .xlsx / .docx)."
        )
    out_dir = office_cache_dir()
    if cached.is_file():
        try:
            cached.unlink()
        except OSError:
            pass
    # Staging: AlterOffice не загружает файлы из путей с кириллицей («Формы» и т.п.).
    convert_src = src
    staged: Path | None = None
    if _path_needs_ascii_staging(src):
        safe_name = f"src_{int(src.stat().st_mtime)}_{src.suffix.lstrip('.') or 'bin'}"
        staged = out_dir / safe_name
        try:
            shutil.copy2(src, staged)
            convert_src = staged
        except OSError as e:
            raise BundleOfficeConvertError(
                f"Не удалось скопировать «{src.name}» во временный каталог для AlterOffice:\n{e}"
            ) from e
    cmd = [
        lo,
        "--headless",
        "--norestore",
        "--convert-to",
        ext,
        "--outdir",
        str(out_dir),
        str(convert_src),
    ]
    try:
        proc = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            timeout=180,
            check=False,
            **subprocess_no_window_kwargs(),
        )
    except OSError as e:
        raise BundleOfficeConvertError(
            f"Не удалось запустить AlterOffice/LibreOffice:\n{e}"
        ) from e
    except subprocess.TimeoutExpired as e:
        raise BundleOfficeConvertError(
            f"Конвертация «{src.name}» заняла слишком много времени."
        ) from e
    finally:
        if staged is not None and staged.is_file():
            try:
                staged.unlink()
            except OSError:
                pass
    produced = out_dir / f"{convert_src.stem}.{ext}"
    if proc.returncode != 0 or not produced.is_file():
        err = (proc.stderr or proc.stdout or "").strip()
        raise BundleOfficeConvertError(
            f"AlterOffice/LibreOffice не сконвертировал «{src.name}» в .{ext}."
            + (f"\n{err}" if err else "")
        )
    if produced.resolve() != cached.resolve():
        if cached.is_file():
            cached.unlink()
        produced.replace(cached)
    return cached


def resolve_openpyxl_workbook_path(path: Path) -> Path:
    """Путь к таблице, которую может открыть openpyxl (.xlsx/.xlsm или кэш из .ods/.xls).

    Внутренний кэш для openpyxl. Пользовательская выгрузка — ``export_workbook_as_ods``.
    """
    p = Path(path).expanduser().resolve()
    if not p.is_file():
        return p
    suf = p.suffix.lower()
    if suf in OPENPYXL_EXTENSIONS:
        return p
    if suf in LIBREOFFICE_SPREADSHEET_EXTENSIONS:
        return _convert_via_libreoffice(p, "xlsx")
    return p


def export_workbook_as_ods(
    source: Path | str,
    dest: Path | str | None = None,
) -> Path:
    """Выгрузить книгу в ``.ods`` (AlterOffice / LibreOffice) — канон Win/Linux.

    ``source`` — обычно временный ``.xlsx`` после openpyxl. ``dest`` — итоговый ``.ods``;
    если не указан, рядом с source с суффиксом ``.ods``.
    """
    src = Path(source).expanduser().resolve()
    if not src.is_file():
        raise BundleOfficeConvertError(f"Файл для выгрузки ODS не найден:\n{src}")
    if dest is None:
        out = src.with_suffix(".ods")
    else:
        out = Path(dest).expanduser()
        if out.suffix.lower() != ".ods":
            out = out.with_suffix(".ods")
        out = out.resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    if src.suffix.lower() == ".ods":
        if src.resolve() != out:
            shutil.copy2(src, out)
        return out
    converted = _convert_via_libreoffice(src, "ods")
    if converted.resolve() != out:
        shutil.copy2(converted, out)
    return out


def export_odt_as_docx(
    source: Path | str,
    dest: Path | str | None = None,
) -> Path:
    """Конвертировать ``.odt`` в ``.docx`` через AlterOffice / LibreOffice.

    Содержание то же, что в ODT (одна сборка → два контейнера).
    ``dest`` по умолчанию рядом с source (``.docx``).
    """
    src = Path(source).expanduser().resolve()
    if not src.is_file():
        raise BundleOfficeConvertError(f"Файл ODT для DOCX не найден:\n{src}")
    if src.suffix.lower() != ".odt":
        raise BundleOfficeConvertError(
            f"Для DOCX нужен файл .odt, получено: {src.name}"
        )
    if dest is None:
        out = src.with_suffix(".docx")
    else:
        out = Path(dest).expanduser()
        if out.suffix.lower() != ".docx":
            out = out.with_suffix(".docx")
        out = out.resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    converted = _convert_via_libreoffice(src, "docx")
    if converted.resolve() != out:
        shutil.copy2(converted, out)
    return out


def export_odt_as_pdf(
    source: Path | str,
    dest: Path | str | None = None,
) -> Path:
    """Конвертировать ``.odt`` в ``.pdf`` через AlterOffice / LibreOffice (не Word COM).

    Windows и Linux — один путь. ``dest`` по умолчанию рядом с source (``.pdf``).
    """
    src = Path(source).expanduser().resolve()
    if not src.is_file():
        raise BundleOfficeConvertError(f"Файл ODT для PDF не найден:\n{src}")
    if src.suffix.lower() != ".odt":
        raise BundleOfficeConvertError(
            f"Для PDF нужен файл .odt, получено: {src.name}"
        )
    if dest is None:
        out = src.with_suffix(".pdf")
    else:
        out = Path(dest).expanduser()
        if out.suffix.lower() != ".pdf":
            out = out.with_suffix(".pdf")
        out = out.resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    converted = _convert_via_libreoffice(src, "pdf")
    if converted.resolve() != out:
        shutil.copy2(converted, out)
    return out


def resolve_docx_template_path(path: Path) -> Path:
    """Внутренний путь для python-docx (.docx или кэш из .odt).

    Пользовательские протоколы Qt сохраняются как ``.odt`` без этой конвертации.
    """
    p = Path(path).expanduser().resolve()
    if not p.is_file():
        return p
    suf = p.suffix.lower()
    if suf in WORD_TEMPLATE_EXTENSIONS:
        return p
    if suf == ".txt":
        return p
    if suf in LIBREOFFICE_WORD_EXTENSIONS:
        return _convert_via_libreoffice(p, "docx")
    return p


def bundle_protocol_template_path(*, technical: bool = False) -> Path:
    stem = "default_protocol_tehnicheskiy" if technical else "default_protocol"
    found = find_bundle_asset(stem, *WORD_TEMPLATE_EXTENSIONS, *LIBREOFFICE_WORD_EXTENSIONS)
    if found is not None:
        return resolve_docx_template_path(found)
    name = (
        "default_protocol_tehnicheskiy.docx"
        if technical
        else "default_protocol.docx"
    )
    return application_bundle_dir() / name


def bundle_spreadsheet_path(stem: str) -> Path | None:
    found = find_bundle_asset(stem, *OPENPYXL_EXTENSIONS, *LIBREOFFICE_SPREADSHEET_EXTENSIONS)
    if found is None:
        return None
    return resolve_openpyxl_workbook_path(found)


def bundle_mintrud_template_path() -> Path | None:
    for stem in (
        "Шаблон_Минтруд_XSD_УМН",
        "!! Шаблон_Минтруд_XSD_УМН _ общ+",
        "Шаблон_Минтруд_XSD_УМН _ общ+",
    ):
        found = find_bundle_asset(stem, *OPENPYXL_EXTENSIONS, *LIBREOFFICE_SPREADSHEET_EXTENSIONS)
        if found is not None:
            try:
                return resolve_openpyxl_workbook_path(found)
            except BundleOfficeConvertError:
                _logger.warning("Не удалось подготовить шаблон Минтруда %s", found, exc_info=True)
    return None
