#!/usr/bin/env bash
# Установка зависимостей для сборки/запуска (системные пакеты + .venv-linux).
set -euo pipefail

KIT_ROOT="$(cd "$(dirname "$0")" && pwd)"
cd "$KIT_ROOT"
# shellcheck source=lib/sh_common.sh
source "$KIT_ROOT/lib/sh_common.sh"

for arg in "$@"; do
  if [[ "$arg" == "--skip-system" ]]; then
    export SKIP_SYSTEM_PACKAGES=1
  fi
done

BUILD_PYTHON="$(resolve_build_python || true)"
if ! "$BUILD_PYTHON" -c 'import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)' 2>/dev/null; then
  echo "Нужен Python 3.10+ (для ALT: sudo apt install python3.11 python3.11-tools python3.11-dev libpython3.11)." >&2
  exit 1
fi
echo "Python для сборки: $BUILD_PYTHON ($("$BUILD_PYTHON" --version 2>&1))"

install_system_packages

if [[ ! -f "$KIT_ROOT/app/main_qt.py" && ! -f "$KIT_ROOT/app/main.py" ]]; then
  echo "Нет app/main_qt.py (и нет main.py) в комплекте." >&2
  exit 1
fi

ensure_venv "$KIT_ROOT" "$BUILD_PYTHON"

WHEELS_DIR="$KIT_ROOT/vendor/wheels"
export PIP_DEFAULT_TIMEOUT="${PIP_DEFAULT_TIMEOUT:-30}"
export PIP_RETRIES="${PIP_RETRIES:-2}"

if [[ -d "$WHEELS_DIR" ]] && compgen -G "$WHEELS_DIR/*" >/dev/null; then
  if compgen -G "$WHEELS_DIR"/[Pp]y[Ss]ide6*.whl >/dev/null \
     || compgen -G "$WHEELS_DIR"/[Ss]hiboken6*.whl >/dev/null; then
    echo "Офлайн-установка из vendor/wheels (включая PySide6-Essentials) ..."
    python -m pip install --no-index --find-links="$WHEELS_DIR" -r "$KIT_ROOT/requirements-build.txt"
  else
    # Старый комплект без Qt-колёс: локальные + недостающее с PyPI
    echo "vendor/wheels без PySide6 — find-links + PyPI для недостающих пакетов ..."
    python -m pip install --upgrade pip
    python -m pip install --find-links="$WHEELS_DIR" -r "$KIT_ROOT/requirements-build.txt"
  fi
else
  echo "vendor/wheels нет — установка из PyPI ..."
  python -m pip install --upgrade pip
  python -m pip install -r "$KIT_ROOT/requirements-build.txt"
fi

echo
echo "Готово. Дальше:"
echo "  ./check_env.sh"
echo "  ./build.sh"
