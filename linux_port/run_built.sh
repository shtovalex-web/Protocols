#!/usr/bin/env bash
# Запуск собранного onedir из release/out_linux/
set -euo pipefail

KIT_ROOT="$(cd "$(dirname "$0")" && pwd)"
OUT="$KIT_ROOT/release/out_linux"
BIN="$OUT/ProtocolOOT_qt"

if [[ ! -x "$BIN" && -f "$BIN" ]]; then
  chmod +x "$BIN"
fi
if [[ ! -f "$BIN" ]]; then
  echo "Нет $BIN — сначала ./build.sh" >&2
  exit 1
fi
if [[ ! -d "$OUT/_internal" ]]; then
  echo "Нет $OUT/_internal — ожидался Qt onedir. Пересоберите ./build.sh" >&2
  exit 1
fi

cd "$OUT"
# Диагностика: при падении Qt смотрите qt_launch_error.log рядом с бинарником
exec "$BIN" "$@"
