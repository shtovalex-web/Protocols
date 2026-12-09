# -*- coding: utf-8 -*-
"""Архивация / возврат tk UI: py -3 tools/tk_ui_archive.py [status|archive|restore].

archive  — переносит исходники в archive/tk_ui/modules/, на месте оставляет шимы.
restore  — возвращает файлы на live-пути, удаляет шимы.
status   — что где лежит.
"""

from __future__ import annotations

import argparse
import json
import shutil
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MANIFEST = ROOT / "archive" / "tk_ui" / "MANIFEST.json"
MODULES = ROOT / "archive" / "tk_ui" / "modules"
STATE = ROOT / "archive" / "tk_ui" / "STATE.json"

SHIM_TEMPLATE = '''# -*- coding: utf-8 -*-
"""Шим: реализация в archive/tk_ui/modules/{name}.py

Обращение к tk: ``py -3 main.py`` / ``запуск_tk.bat`` / ``PROTOCOL_UI=tk``.
Возврат файла: ``py -3 tools/tk_ui_archive.py restore``.
"""

from __future__ import annotations

from archive.tk_ui.loader import reexport

reexport("{name}", globals())
'''


def _load_manifest() -> list[dict[str, str]]:
    data = json.loads(MANIFEST.read_text(encoding="utf-8"))
    return list(data["entries"])


def _write_state(mode: str) -> None:
    STATE.write_text(
        json.dumps({"mode": mode, "modules_dir": str(MODULES.relative_to(ROOT))}, ensure_ascii=False, indent=2)
        + "\n",
        encoding="utf-8",
    )


def _is_shim(path: Path) -> bool:
    if not path.is_file():
        return False
    text = path.read_text(encoding="utf-8", errors="replace")
    return "from archive.tk_ui.loader import reexport" in text


def cmd_status() -> int:
    entries = _load_manifest()
    print(f"MANIFEST: {MANIFEST.relative_to(ROOT)}")
    if STATE.is_file():
        print(f"STATE:    {STATE.read_text(encoding='utf-8').strip()}")
    else:
        print("STATE:    (нет — считается live)")
    for e in entries:
        live = ROOT / e["live"]
        arch = ROOT / e["archived"]
        live_s = (
            "shim"
            if _is_shim(live)
            else ("live" if live.is_file() else "MISSING")
        )
        arch_s = "ok" if arch.is_file() else "MISSING"
        print(f"  {e['id']}: live={live_s}  archive={arch_s}")
    return 0


def cmd_archive() -> int:
    entries = _load_manifest()
    MODULES.mkdir(parents=True, exist_ok=True)
    moved = 0
    for e in entries:
        live = ROOT / e["live"]
        arch = ROOT / e["archived"]
        if _is_shim(live) and arch.is_file():
            print(f"skip {e['id']} (уже в архиве)")
            continue
        if not live.is_file():
            print(f"WARN: нет live-файла {e['live']}", file=sys.stderr)
            continue
        if arch.is_file() and not _is_shim(live):
            # уже есть архивная копия — не затираем без нужды
            print(f"WARN: архив уже есть, live не shim: {e['id']}", file=sys.stderr)
        arch.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(live, arch)
        live.write_text(SHIM_TEMPLATE.format(name=e["id"]), encoding="utf-8")
        moved += 1
        print(f"archived {e['id']}")
    _write_state("archived")
    print(f"Готово: перенесено/обновлено {moved}. Обращение: запуск_tk.bat / PROTOCOL_UI=tk")
    return 0


def cmd_restore() -> int:
    entries = _load_manifest()
    restored = 0
    for e in entries:
        live = ROOT / e["live"]
        arch = ROOT / e["archived"]
        if not arch.is_file():
            print(f"WARN: нет архива {e['archived']}", file=sys.stderr)
            continue
        live.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(arch, live)
        restored += 1
        print(f"restored {e['id']} → {e['live']}")
    _write_state("live")
    print(f"Готово: возвращено {restored}. Tk снова на live-путях.")
    return 0


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description="Архив / возврат tk UI")
    p.add_argument(
        "command",
        choices=("status", "archive", "restore"),
        help="status | archive | restore",
    )
    args = p.parse_args(argv)
    if args.command == "status":
        return cmd_status()
    if args.command == "archive":
        return cmd_archive()
    return cmd_restore()


if __name__ == "__main__":
    raise SystemExit(main())
