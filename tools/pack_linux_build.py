# -*- coding: utf-8 -*-
"""
Сформировать автономный комплект для сборки на Linux (без всего репозитория).

  python tools/pack_linux_build.py
  python tools/pack_linux_build.py --zip
  python tools/pack_linux_build.py -o D:/temp/ProtocolOOT_linux_build --zip

Результат: ProtocolOOT_linux_build/ и (с --zip) ProtocolOOT_linux_build_<версия>.zip
с POSIX-путями. На Linux: unzip … && cd … && chmod +x *.sh && ./check_env.sh && ./build.sh

Не упаковывать через Compress-Archive (PowerShell) — на Linux пути с '\\' ломают lib/ и app/.
"""

from __future__ import annotations

import argparse
import re
import shutil
import stat
import subprocess
import sys
import time
import zipfile
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
LINUX_PORT = ROOT / "linux_port"
DEFAULT_OUT = ROOT / "ProtocolOOT_linux_build"

if str(LINUX_PORT) not in sys.path:
    sys.path.insert(0, str(LINUX_PORT))

from sync_util import rmtree_resilient  # noqa: E402

SHELL_SCRIPTS = (
    "check_env.sh",
    "build.sh",
    "build_linux.sh",
    "install_deps.sh",
    "run.sh",
    "run_built.sh",
    "sync_workspace.sh",
)

COPY_FILES = (
    "build_linux.py",
    "verify_linux.py",
    "ruff_linux.py",
    "fix_crlf.py",
    "sanitize_pdn.py",
    "requirements.txt",
    "requirements-build.txt",
)

RELEASE_SKIP = {"_build", "out_linux", "out_linux.zip", "__pycache__"}


def _run_prepare() -> None:
    prepare = LINUX_PORT / "prepare.py"
    if not prepare.is_file():
        raise SystemExit(f"Нет {prepare}")
    rc = subprocess.run([sys.executable, str(prepare)], cwd=str(ROOT)).returncode
    if rc != 0:
        raise SystemExit(rc)


def _read_app_version(app_dir: Path) -> str:
    info = app_dir / "ProtocolOHT_next" / "protocol_app_info.py"
    if not info.is_file():
        return "unknown"
    text = info.read_text(encoding="utf-8")
    m = re.search(r'APP_VERSION\s*=\s*["\']([^"\']+)["\']', text)
    return m.group(1) if m else "unknown"


def _write_lf_text(src: Path, dst: Path) -> None:
    """Копировать текстовый файл с LF (важно для .sh на Linux)."""
    data = src.read_bytes()
    text = data.decode("utf-8").replace("\r\n", "\n").replace("\r", "\n")
    dst.parent.mkdir(parents=True, exist_ok=True)
    dst.write_text(text, encoding="utf-8", newline="\n")


def _copy_tree(src: Path, dst: Path, *, skip_names: set[str] | None = None) -> None:
    skip = skip_names or set()
    if not src.is_dir():
        return
    for item in src.rglob("*"):
        rel = item.relative_to(src)
        if any(part in skip for part in rel.parts):
            continue
        target = dst / rel
        if item.is_dir():
            target.mkdir(parents=True, exist_ok=True)
        else:
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(item, target)


def pack(output: Path, *, skip_prepare: bool = False) -> Path:
    if not skip_prepare:
        _run_prepare()
    else:
        # Даже без полного prepare — вычистить ПДн из уже собранного app/
        sanitize = LINUX_PORT / "sanitize_pdn.py"
        if sanitize.is_file() and (LINUX_PORT / "app").is_dir():
            subprocess.run(
                [sys.executable, str(sanitize), str(LINUX_PORT / "app")],
                cwd=str(LINUX_PORT),
                check=False,
            )

    app_src = LINUX_PORT / "app"
    release_src = LINUX_PORT / "release"
    if not (app_src / "main.py").is_file():
        raise SystemExit("Нет linux_port/app/main.py — prepare.py не выполнен.")
    if not (release_src / "build_release_linux.py").is_file():
        raise SystemExit("Нет linux_port/release/build_release_linux.py")

    if output.exists():
        rmtree_resilient(output)
    output.mkdir(parents=True)

    _copy_tree(app_src, output / "app")
    # Повторная очистка в выходном комплекте (на случай пропусков)
    sanitize_mod = LINUX_PORT / "sanitize_pdn.py"
    if sanitize_mod.is_file():
        subprocess.run(
            [sys.executable, str(sanitize_mod), str(output / "app")],
            cwd=str(LINUX_PORT),
            check=False,
        )
    _copy_tree(release_src, output / "release", skip_names=RELEASE_SKIP)

    lib_src = LINUX_PORT / "lib"
    if lib_src.is_dir():
        _copy_tree(lib_src, output / "lib")

    wheels_src = LINUX_PORT / "vendor" / "wheels"
    if wheels_src.is_dir() and any(wheels_src.iterdir()):
        _copy_tree(wheels_src, output / "vendor" / "wheels")

    for name in COPY_FILES:
        src = LINUX_PORT / name
        if src.is_file():
            shutil.copy2(src, output / name)

    for name in SHELL_SCRIPTS:
        src = LINUX_PORT / name
        if src.is_file():
            _write_lf_text(src, output / name)

    version = _read_app_version(app_src)
    stamp = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    (output / "VERSION.txt").write_text(
        f"ProtocolOOT build kit\nversion={version}\npacked_utc={stamp}\n",
        encoding="utf-8",
    )
    readme = release_src / "README_BUILD_LINUX.txt"
    if readme.is_file():
        shutil.copy2(readme, output / "README_BUILD_LINUX.txt")

    ruff_cfg = ROOT / "ruff.toml"
    if ruff_cfg.is_file():
        shutil.copy2(ruff_cfg, output / "ruff.toml")

    return output


def _zip_unix_mode(path: Path) -> int:
    """Режим файла для ZIP (Unix): .sh — 0755, остальное — 0644."""
    if path.suffix == ".sh" or path.name.endswith(".sh"):
        return 0o755
    return 0o644


def write_posix_zip(kit_dir: Path, zip_path: Path, *, archive_root: str | None = None) -> Path:
    """Zip с путями через '/' и Unix-битами (не Compress-Archive: иначе на Linux нет lib/ и app/)."""
    prefix = (archive_root or kit_dir.name).strip().strip("/")
    if zip_path.exists():
        zip_path.unlink()
    zip_path.parent.mkdir(parents=True, exist_ok=True)
    count = 0
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for path in sorted(kit_dir.rglob("*")):
            if not path.is_file():
                continue
            rel = path.relative_to(kit_dir).as_posix()
            arcname = f"{prefix}/{rel}"
            st = path.stat()
            zi = zipfile.ZipInfo(arcname, date_time=time.localtime(st.st_mtime)[:6])
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.create_system = 3  # Unix — unzip выставит права
            mode = _zip_unix_mode(path)
            zi.external_attr = (stat.S_IFREG | mode) << 16
            zf.writestr(zi, path.read_bytes())
            count += 1
    # Быстрая проверка: без обратных слэшей и с ключевыми файлами
    with zipfile.ZipFile(zip_path, "r") as zf:
        names = zf.namelist()
    if any("\\" in name for name in names):
        raise SystemExit(f"В zip попали пути с '\\': {zip_path}")
    need = (
        f"{prefix}/lib/sh_common.sh",
        f"{prefix}/app/main_qt.py",
        f"{prefix}/release/protocol_oot_linux_qt.spec",
    )
    missing = [n for n in need if n not in names]
    if missing:
        raise SystemExit(f"В zip нет обязательных файлов: {missing}")
    print(f"ZIP: {zip_path} ({count} файлов, POSIX-пути)")
    return zip_path


def main() -> int:
    parser = argparse.ArgumentParser(description="Комплект ProtocolOOT_linux_build для сборки на Linux")
    parser.add_argument("-o", "--output", type=Path, default=DEFAULT_OUT, help="Папка выхода")
    parser.add_argument(
        "--skip-prepare",
        action="store_true",
        help="Не запускать prepare.py (если app/ уже актуален)",
    )
    parser.add_argument(
        "--zip",
        nargs="?",
        const="",
        default=None,
        metavar="PATH",
        help="Создать zip с POSIX-путями (по умолчанию ProtocolOOT_linux_build_<версия>.zip в корне)",
    )
    args = parser.parse_args()

    out = pack(args.output.resolve(), skip_prepare=args.skip_prepare)
    print(f"Комплект сборки: {out}")
    print(f"  app/     — {sum(1 for _ in (out / 'app').rglob('*') if _.is_file())} файлов")
    print(f"  VERSION  — {(out / 'VERSION.txt').read_text(encoding='utf-8').strip()}")

    if args.zip is not None:
        ver_line = (out / "VERSION.txt").read_text(encoding="utf-8")
        m = re.search(r"version=([^\s]+)", ver_line)
        version = m.group(1) if m else _read_app_version(out / "app")
        zip_name = f"ProtocolOOT_linux_build_{version}.zip"
        zip_path = Path(args.zip) if args.zip else (ROOT / zip_name)
        if not zip_path.is_absolute():
            zip_path = (ROOT / zip_path).resolve()
        write_posix_zip(out, zip_path, archive_root=f"ProtocolOOT_linux_build_{version}")

    print()
    print("На Linux:")
    print("  unzip ProtocolOOT_linux_build_<версия>.zip")
    print("  cd ProtocolOOT_linux_build_<версия>")
    print("  chmod +x *.sh")
    print("  ./install_deps.sh")
    print("  ./check_env.sh")
    print("  ./build.sh")
    print()
    print("Не используйте Compress-Archive (PowerShell) — ломает пути на Linux.")
    print("Если ошибка bash\\r: python3 fix_crlf.py && chmod +x *.sh")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
