# -*- coding: utf-8 -*-
"""Сборка релиза ProtocolOOT для Linux (PyInstaller Qt --onedir).

  python linux_port/release/build_release_linux.py --local
  python linux_port/release/build_release_linux.py --binary-only
  python linux_port/release/build_release_linux.py -o /path/to/out
  python linux_port/release/build_release_linux.py --local --legacy-tk   # старый onefile tk

Результат Qt: ProtocolOOT_qt + _internal/ + data/ (как Windows onedir).
"""

from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
from pathlib import Path

LINUX_PORT = Path(__file__).resolve().parents[1]
APP = LINUX_PORT / "app"
BUNDLE_DIR = APP / "bundle"
SPEC_QT = LINUX_PORT / "release" / "protocol_oot_linux_qt.spec"
SPEC_TK = LINUX_PORT / "release" / "protocol_oot_linux.spec"
BUILD_WORK_DIR = LINUX_PORT / "release" / "_build"
PYINSTALLER_DIST = LINUX_PORT / "dist"
DEFAULT_LOCAL_OUTPUT = LINUX_PORT / "release" / "out_linux"
BINARY_NAME_QT = "ProtocolOOT_qt"
BINARY_NAME_TK = "ProtocolOOT"
# Совместимость со старыми тестами / скриптами
BINARY_NAME = BINARY_NAME_QT
# ASCII в комплекте: unzip на Linux часто ломает кириллические имена из zip.
INSTRUCTION_SRC_CANDIDATES = (
    "INSTRUCTION_build_folder.txt",
    "ИНСТРУКЦИЯ_папки_сборки.txt",
)
INSTRUCTION_NAME = "ИНСТРУКЦИЯ_папки_сборки.txt"

_EMPLOYEES_XLSX = "Data_base.xlsx"
_PROGRAMS_XLSX = "Programs_base.xlsx"
BUNDLE_FILES = [
    "default_protocol.docx",
    "default_protocol_tehnicheskiy.docx",
    "ПОДРОБНАЯ_ИНСТРУКЦИЯ_для_пользователя.docx",
    "ИНСТРУКЦИЯ_оформление_протоколов_Минтруд.docx",
    "ЖУРНАЛ_ДОРАБОТОК.md",
    "ИНСТРУКЦИЯ_для_пользователя.md",
    "ПОДРОБНАЯ_ИНСТРУКЦИЯ_для_пользователя.md",
    "ИНСТРУКЦИЯ_оформление_протоколов_Минтруд.md",
    _EMPLOYEES_XLSX,
    _PROGRAMS_XLSX,
    "icon.ico",
    "icon.png",
    "Шаблон_Минтруд_XSD_УМН.xlsx",
    "!! Шаблон_Минтруд_XSD_УМН _ общ+.xlsx",
    "Шаблон_Минтруд_XSD_УМН _ общ+.xlsx",
]
BUNDLE_EXE_ROOT_XLSX = (_EMPLOYEES_XLSX, _PROGRAMS_XLSX)

DIST_README_QT = """Папка готовой сборки ProtocolOOT Qt (Linux onedir)

Запуск: ./ProtocolOOT_qt   (при необходимости: chmod +x ProtocolOOT_qt)

Значок:
  Фиолетовая «шестерёнка» у ProtocolOOT_qt — системный значок любого ELF
  (в Linux картинку в бинарник не вшить, в отличие от .exe).
  protocoloot.png + ProtocolOOT.desktop — ваша картинка.
  Запуск с иконкой: клик по ProtocolOOT.desktop или
    ./install_desktop_shortcut.sh
  (меню приложений + попытка сменить значок у ELF через gio).

Не трогайте:
  _internal/     — библиотеки Python/Qt

Справка и шаблоны:
  data/docs/       — FAQ, инструкции, журнал доработок
  data/forms_qt/   — формы ODS/ODT
  data/templates/  — шаблон Минтруда, иконка

Рабочие папки:
  Protokol/   — сохранённые протоколы
  Mintrud/    — выгрузки на портал
  protocols.db

Переносите комплект целиком: ProtocolOOT_qt + _internal + data.
Для PDF/ODT нужен LibreOffice (soffice) или AlterOffice.
Версия: «Справка» → «О программе…».
"""


def _bundle_src(name: str) -> Path:
    p = BUNDLE_DIR / name
    if p.is_file():
        return p
    return APP / name


def _resolve_instruction_src() -> Path:
    """Найти памятку в release/: сначала ASCII-имя (для zip), затем кириллическое."""
    release_dir = SPEC_QT.parent
    for name in INSTRUCTION_SRC_CANDIDATES:
        path = release_dir / name
        if path.is_file():
            return path
    for path in sorted(release_dir.glob("*.txt")):
        if path.name.upper().startswith("README"):
            continue
        return path
    raise FileNotFoundError(
        f"Нет инструкции в {release_dir}: ожидались {', '.join(INSTRUCTION_SRC_CANDIDATES)}"
    )


def _data_subdir_name() -> str:
    sys.path.insert(0, str(APP / "ProtocolOHT_next"))
    sys.path.insert(1, str(APP))
    from app_paths import application_resource_data_subdir_name  # noqa: E402

    return application_resource_data_subdir_name()


_REQUIRED_IMPORTS_QT = ("PyInstaller", "openpyxl", "docx", "PySide6")
_REQUIRED_IMPORTS_TK = ("PyInstaller", "openpyxl", "docx")


def _missing_required_imports(*, qt: bool) -> list[str]:
    missing: list[str] = []
    for name in _REQUIRED_IMPORTS_QT if qt else _REQUIRED_IMPORTS_TK:
        try:
            __import__(name)
        except ImportError:
            missing.append(name)
    return missing


def ensure_pyinstaller(*, offline: bool = False, qt: bool = True) -> None:
    """Проверить зависимости; pip только если чего-то нет (и не --offline)."""
    missing = _missing_required_imports(qt=qt)
    if not missing:
        return

    req = LINUX_PORT / "requirements-build.txt"
    hint = (
        f"Нет модулей: {', '.join(missing)}.\n"
        f"Нужен доступ к PyPI или заранее: pip install -r {req}\n"
        "Без сети: ./build.sh --offline (если пакеты уже в .venv-linux)."
    )
    if offline:
        raise SystemExit(hint)

    env = os.environ.copy()
    env.setdefault("PIP_DEFAULT_TIMEOUT", "15")
    env.setdefault("PIP_RETRIES", "1")
    try:
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install", "-r", str(req)],
            env=env,
        )
    except subprocess.CalledProcessError as exc:
        raise SystemExit(
            f"{hint}\n"
            f"pip завершился с кодом {exc.returncode} (часто нет DNS/доступа к pypi.org)."
        ) from exc

    still = _missing_required_imports(qt=qt)
    if still:
        raise SystemExit(f"После pip всё ещё нет: {', '.join(still)}.\n{hint}")


def _run_verify() -> int:
    script = LINUX_PORT / "verify_linux.py"
    if not script.is_file():
        return 0
    print("Проверка Linux-копии (verify_linux.py --no-launch)...")
    return subprocess.run(
        [sys.executable, str(script), "--no-launch"],
        cwd=str(LINUX_PORT),
    ).returncode


def _run_ruff() -> int:
    sys.path.insert(0, str(LINUX_PORT))
    from ruff_linux import run_ruff_on_app

    rc = run_ruff_on_app(linux_port=LINUX_PORT, app_dir=APP, cwd=LINUX_PORT)
    if rc != 0:
        print("Сборка остановлена: исправьте замечания ruff.", file=sys.stderr)
    return rc


def _sanitize_app_before_build() -> None:
    """Убрать ПДн и рабочие БД из app/ перед PyInstaller."""
    script = LINUX_PORT / "sanitize_pdn.py"
    if not script.is_file():
        return
    subprocess.run(
        [sys.executable, str(script), str(APP)],
        cwd=str(LINUX_PORT),
        check=False,
    )


def _write_empty_protocols_db(out_dir: Path) -> Path | None:
    sys.path.insert(0, str(APP / "ProtocolOHT_next"))
    sys.path.insert(1, str(APP))
    try:
        from protocol_db import init_protocols_db_file
    except ImportError:
        return None
    db_path = out_dir / "protocols.db"
    if db_path.exists():
        db_path.unlink()
    init_protocols_db_file(db_path)
    return db_path


def run_pyinstaller(*, qt: bool = True) -> Path:
    """Запуск PyInstaller. Qt: каталог onedir; legacy-tk: один бинарник."""
    _sanitize_app_before_build()
    if qt:
        if not (APP / "main_qt.py").is_file():
            raise FileNotFoundError(
                f"Нет {APP}/main_qt.py — выполните: python linux_port/prepare.py"
            )
        if not SPEC_QT.is_file():
            raise FileNotFoundError(f"Нет {SPEC_QT}")
        spec = SPEC_QT
        expected_dir = PYINSTALLER_DIST / BINARY_NAME_QT
    else:
        if not (APP / "main.py").is_file():
            raise FileNotFoundError(
                f"Нет {APP}/main.py — выполните: python linux_port/prepare.py"
            )
        if not SPEC_TK.is_file():
            raise FileNotFoundError(f"Нет {SPEC_TK}")
        spec = SPEC_TK
        expected_dir = PYINSTALLER_DIST / BINARY_NAME_TK

    BUILD_WORK_DIR.mkdir(parents=True, exist_ok=True)
    PYINSTALLER_DIST.mkdir(parents=True, exist_ok=True)
    subprocess.check_call(
        [
            sys.executable,
            "-m",
            "PyInstaller",
            "--noconfirm",
            "--clean",
            "--distpath",
            str(PYINSTALLER_DIST),
            "--workpath",
            str(BUILD_WORK_DIR / "work_linux"),
            str(spec),
        ],
        cwd=str(LINUX_PORT),
    )

    if qt:
        if expected_dir.is_dir() and (expected_dir / BINARY_NAME_QT).is_file():
            return expected_dir
        raise FileNotFoundError(
            f"Каталог onedir {expected_dir} не найден после сборки. "
            f"Проверьте {PYINSTALLER_DIST}."
        )

    binary = expected_dir if expected_dir.is_file() else PYINSTALLER_DIST / BINARY_NAME_TK
    if binary.is_file():
        return binary
    candidates = [p for p in PYINSTALLER_DIST.iterdir() if p.is_file()]
    if len(candidates) == 1:
        return candidates[0]
    raise FileNotFoundError(
        f"Бинарник {binary} не найден после сборки. Проверьте {PYINSTALLER_DIST}."
    )


def _format_size(path: Path) -> str:
    if path.is_dir():
        total = sum(f.stat().st_size for f in path.rglob("*") if f.is_file())
        return f"{total / 1024 / 1024:.1f} МБ (каталог)"
    size_mb = path.stat().st_size / 1024 / 1024
    return f"{size_mb:.1f} МБ"


def _flatten_onedir_into(out_dir: Path, staged_dir: Path) -> Path:
    """Перенести ``dist/ProtocolOOT_qt/`` → ``out_dir`` (бинарник + _internal)."""
    binary = staged_dir / BINARY_NAME_QT
    if not binary.is_file():
        raise FileNotFoundError(f"Не найден {binary}")
    if staged_dir.resolve() == out_dir.resolve():
        return binary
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
    return out_dir / BINARY_NAME_QT


def _copy_qt_forms_to_data(data_dir: Path) -> int:
    """Скопировать ui_pyside6/Формы/<версия>/ в data/forms_qt/<версия>/."""
    forms_root = APP / "ui_pyside6" / "Формы"
    if not forms_root.is_dir():
        return 0
    version_dirs = sorted(
        [p for p in forms_root.iterdir() if p.is_dir() and not p.name.startswith(".")],
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    src = version_dirs[0] if version_dirs else forms_root
    dest = data_dir / "forms_qt" / src.name
    if dest.exists():
        shutil.rmtree(dest)
    shutil.copytree(src, dest)
    return sum(1 for _ in dest.rglob("*") if _.is_file())


def assemble_release(
    output_dir: Path,
    *,
    binary_source: Path,
    qt: bool = True,
) -> dict[str, Path]:
    """Бинарник (или onedir), инструкция и каталог data/ в выбранном каталоге."""
    output_dir = output_dir.resolve()
    data_subdir = _data_subdir_name()
    binary_name = BINARY_NAME_QT if qt else BINARY_NAME_TK

    if output_dir.exists():
        for item in list(output_dir.iterdir()):
            if item.is_file() and item.name in {
                BINARY_NAME_QT,
                BINARY_NAME_TK,
                INSTRUCTION_NAME,
                *BUNDLE_EXE_ROOT_XLSX,
            }:
                item.unlink()
            elif item.is_dir() and item.name in {data_subdir, "_internal", BINARY_NAME_QT}:
                shutil.rmtree(item)
    output_dir.mkdir(parents=True, exist_ok=True)

    if qt and binary_source.is_dir():
        binary_dest = _flatten_onedir_into(output_dir, binary_source)
    else:
        binary_dest = output_dir / binary_name
        shutil.copy2(binary_source, binary_dest)
    binary_dest.chmod(binary_dest.stat().st_mode | 0o111)

    instruction_dest = output_dir / INSTRUCTION_NAME
    if qt:
        instruction_dest.write_text(DIST_README_QT, encoding="utf-8", newline="\n")
    else:
        instruction_src = _resolve_instruction_src()
        shutil.copy2(instruction_src, instruction_dest)

    data_dir = output_dir / data_subdir
    data_dir.mkdir(parents=True, exist_ok=True)
    fonts_dir = data_dir / "fonts"
    fonts_dir.mkdir(parents=True, exist_ok=True)

    copied = 0
    for name in BUNDLE_FILES:
        src = _bundle_src(name)
        if src.is_file():
            shutil.copy2(src, data_dir / name)
            copied += 1
            if name in BUNDLE_EXE_ROOT_XLSX:
                shutil.copy2(src, output_dir / name)

    faq_src = _bundle_src("FAQ.md")
    if faq_src.is_file():
        shutil.copy2(faq_src, data_dir / "FAQ.txt")
        copied += 1

    n_forms = 0
    if qt:
        n_forms = _copy_qt_forms_to_data(data_dir)
        # Data_base в data/forms_qt уже пустой после sanitize; protocols.db — пустая схема
        try:
            _write_empty_protocols_db(output_dir)
        except Exception as err:  # noqa: BLE001
            print(f"  Внимание: пустая protocols.db не создана: {err}", file=sys.stderr)
        # Не класть заполненный Data_base из bundle в корень out_linux
        for name in BUNDLE_EXE_ROOT_XLSX:
            root_xlsx = output_dir / name
            if root_xlsx.is_file() and name == _EMPLOYEES_XLSX:
                try:
                    sys.path.insert(0, str(APP))
                    from employees_io import write_template_data_base_workbook

                    write_template_data_base_workbook(root_xlsx)
                except Exception:
                    try:
                        root_xlsx.unlink()
                    except OSError:
                        pass

    if qt:
        readme = (
            "Каталог комплекта программы: шаблоны, справка, образцы.\n"
            "Data_base — пустой шаблон (без сотрудников); protocols.db — пустая схема.\n"
            f"forms_qt: {n_forms} файлов.\n"
        )
    else:
        readme = (
            "Каталог комплекта программы: шаблоны, справка, образцы Excel.\n"
            "protocols.db и рабочие папки создаются рядом с ProtocolOOT при работе.\n"
        )
    (data_dir / "README.txt").write_text(readme, encoding="utf-8")

    # Упорядочить docs/templates и создать Protokol/Mintrud с README
    try:
        sys.path.insert(0, str(APP))
        from dist_package_layout import finalize_release_root

        finalize_release_root(output_dir)
    except Exception as err:  # noqa: BLE001
        print(f"  Внимание: раскладка пакета: {err}", file=sys.stderr)

    if qt:
        try:
            sys.path.insert(0, str(APP))
            from icon_assets import install_linux_icon_files

            icons = install_linux_icon_files(
                output_dir,
                ico_candidates=[
                    _bundle_src("icon.png"),
                    _bundle_src("icon.ico"),
                    data_dir / "templates" / "icon.png",
                    data_dir / "templates" / "icon.ico",
                ],
                binary_name=BINARY_NAME_QT,
            )
            if icons:
                print(
                    "  значок Linux:",
                    ", ".join(f"{k}={v.name}" for k, v in icons.items()),
                )
            else:
                print("  Внимание: protocoloot.png / .desktop не созданы (нет icon.ico)")
            shortcut = Path(__file__).resolve().parent / "install_desktop_shortcut.sh"
            if shortcut.is_file():
                dest_sh = output_dir / "install_desktop_shortcut.sh"
                shutil.copy2(shortcut, dest_sh)
                dest_sh.chmod(dest_sh.stat().st_mode | 0o111)
        except Exception as err:  # noqa: BLE001
            print(f"  Внимание: значок Linux: {err}", file=sys.stderr)

    return {
        "binary": binary_dest,
        "instruction": instruction_dest,
        "data": data_dir,
    }


def build_release(
    output_dir: Path,
    *,
    skip_verify: bool = False,
    offline: bool = False,
    qt: bool = True,
) -> dict[str, Path]:
    ensure_pyinstaller(offline=offline, qt=qt)
    if not skip_verify:
        if _run_verify() != 0:
            raise SystemExit(1)
        if _run_ruff() != 0:
            raise SystemExit(1)
    binary = run_pyinstaller(qt=qt)
    return assemble_release(output_dir, binary_source=binary, qt=qt)


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Собрать ProtocolOOT для Linux (Qt onedir + data/)",
    )
    parser.add_argument("-o", "--output", type=Path, help="Папка для комплекта")
    parser.add_argument(
        "--local",
        action="store_true",
        help=f"Собрать комплект в {DEFAULT_LOCAL_OUTPUT.relative_to(LINUX_PORT.parent)}",
    )
    parser.add_argument(
        "--binary-only",
        action="store_true",
        help="Только PyInstaller → linux_port/dist/ (без комплекта data/)",
    )
    parser.add_argument(
        "--no-verify",
        action="store_true",
        help="Без verify_linux и ruff (CI)",
    )
    parser.add_argument(
        "--offline",
        action="store_true",
        help="Не вызывать pip (нужны уже установленные зависимости в venv)",
    )
    parser.add_argument(
        "--legacy-tk",
        action="store_true",
        help="Старая сборка tk onefile (protocol_oot_linux.spec)",
    )
    args = parser.parse_args()
    qt = not args.legacy_tk

    if args.binary_only:
        ensure_pyinstaller(offline=args.offline, qt=qt)
        if not args.no_verify:
            if _run_verify() != 0:
                return 1
            if _run_ruff() != 0:
                return 1
        binary = run_pyinstaller(qt=qt)
        print(f"Бинарник: {binary} ({_format_size(binary)})")
        return 0

    output = args.output or (DEFAULT_LOCAL_OUTPUT if args.local else None)
    if output is None:
        print("Укажите --output или --local.", file=sys.stderr)
        return 1

    result = build_release(
        output,
        skip_verify=args.no_verify,
        offline=args.offline,
        qt=qt,
    )
    print(f"Готово: {result['binary']} ({_format_size(result['binary'])})")
    print(f"Инструкция: {result['instruction']}")
    print(f"Data: {result['data']}")
    if qt:
        print(f"  onedir: {BINARY_NAME_QT} + _internal/ + data/")
    print(f"\nПереносите на другие ПК всю папку:\n  {output.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
