#!/usr/bin/env bash
# Запуск приложения из app/ (исходники, не бинарник).
set -euo pipefail

KIT_ROOT="$(cd "$(dirname "$0")" && pwd)"
APP="$KIT_ROOT/app"
# shellcheck source=lib/sh_common.sh
source "$KIT_ROOT/lib/sh_common.sh"

BUILD_PYTHON="$(resolve_build_python || true)"
VENV_PY="$KIT_ROOT/.venv-linux/bin/python"

ENTRY="main_qt.py"
if [[ ! -f "$APP/$ENTRY" ]]; then
  ENTRY="main.py"
fi
if [[ ! -f "$APP/$ENTRY" ]]; then
  echo "Нет $APP/main_qt.py (и нет main.py)" >&2
  exit 1
fi

if [[ "$ENTRY" == "main_qt.py" ]]; then
  if [[ ! -x "$VENV_PY" ]]; then
    echo "Нет .venv-linux с PySide6. Сначала:" >&2
    echo "  bash install_deps.sh" >&2
    echo "затем снова: bash run.sh" >&2
    exit 1
  fi
  ensure_venv "$KIT_ROOT" "$BUILD_PYTHON"
  if ! "$VENV_PY" -c "import PySide6" 2>/dev/null; then
    echo "В .venv-linux нет PySide6. Выполните: bash install_deps.sh" >&2
    exit 1
  fi
  RUN_PY="$VENV_PY"
else
  if ! "$BUILD_PYTHON" -c "import tkinter" 2>/dev/null; then
    if is_altlinux; then
      echo "Нужен tkinter: sudo apt install python3-modules-tkinter python3.11" >&2
    else
      echo "Нужен tkinter: sudo apt install python3-tk" >&2
    fi
    exit 1
  fi
  if [[ -x "$VENV_PY" ]]; then
    ensure_venv "$KIT_ROOT" "$BUILD_PYTHON"
    RUN_PY="$VENV_PY"
  else
    RUN_PY="$BUILD_PYTHON"
  fi
fi

cd "$APP"
exec "$RUN_PY" "$ENTRY"
