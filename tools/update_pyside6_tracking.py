# -*- coding: utf-8 -*-
"""Обновить статусы ui_pyside6/docs/TRACKING.md после успешной проверки.

  python tools/update_pyside6_tracking.py           # как после verify
  python tools/update_pyside6_tracking.py --dry-run # показать изменения без записи
  python tools/update_pyside6_tracking.py --force-scan  # то же, что без флагов
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from ui_pyside6.tracking_update import apply_tracking_update  # noqa: E402


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Автообновление TRACKING.md (PySide6)")
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Не писать файл, только показать изменения",
    )
    parser.add_argument(
        "--unverified",
        action="store_true",
        help="Не требовать флаг проверки (не рекомендуется)",
    )
    args = parser.parse_args(argv)

    result = apply_tracking_update(
        ROOT,
        verified=not args.unverified,
        dry_run=args.dry_run,
    )
    if result.skipped_reason:
        print(f"TRACKING: {result.skipped_reason}")
        return 0
    if not result.changed:
        print("TRACKING: изменений нет")
        return 0
    for item_id, (old, new) in sorted(result.updates.items()):
        print(f"TRACKING: {item_id} {old} → {new}")
    if args.dry_run:
        print(f"TRACKING: dry-run, файл не записан ({result.path})")
    else:
        print(f"TRACKING: обновлён {result.path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
