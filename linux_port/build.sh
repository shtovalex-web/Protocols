#!/usr/bin/env bash
# Сборка ProtocolOOT: проверка окружения → venv → PyInstaller → release/out_linux/
set -euo pipefail

KIT_ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$KIT_ROOT"
# shellcheck source=lib/sh_common.sh
source "$KIT_ROOT/lib/sh_common.sh"

VENV_DIR="$KIT_ROOT/.venv-linux"
RELEASE_SCRIPT="$KIT_ROOT/release/build_release_linux.py"
BUILD_PYTHON="$(resolve_build_python || true)"

SKIP_CHECK=0
NO_VERIFY=0
OFFLINE=0
BUILD_ARGS=()
for arg in "$@"; do
  if [[ "$arg" == "--skip-check" ]]; then
    SKIP_CHECK=1
  elif [[ "$arg" == "--no-verify" ]]; then
    NO_VERIFY=1
  elif [[ "$arg" == "--offline" ]]; then
    OFFLINE=1
  else
    BUILD_ARGS+=("$arg")
  fi
done

if [[ "$SKIP_CHECK" -eq 0 ]]; then
  bash "$KIT_ROOT/check_env.sh"
fi

if [[ ! -f "$RELEASE_SCRIPT" ]]; then
  echo "Не найден $RELEASE_SCRIPT" >&2
  exit 1
fi

if ! "$BUILD_PYTHON" -c 'import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)' 2>/dev/null; then
  echo "Нужен Python 3.10+. На ALT: sudo apt install python3.11 python3.11-tools python3.11-dev libpython3.11" >&2
  exit 1
fi

ensure_venv "$KIT_ROOT" "$BUILD_PYTHON"

deps_ok=0
# Qt onedir: нужен PySide6 (или PySide6_Essentials)
if python -c "import PyInstaller, openpyxl, docx, PySide6" 2>/dev/null; then
  deps_ok=1
fi

WHEELS_DIR="$KIT_ROOT/vendor/wheels"
if [[ "$deps_ok" -eq 1 ]]; then
  echo "Зависимости уже установлены — pip пропущен."
elif [[ -d "$WHEELS_DIR" ]] && compgen -G "$WHEELS_DIR/*" >/dev/null; then
  echo "Установка зависимостей из vendor/wheels (без PyPI)..."
  python -m pip install -q --no-index --find-links="$WHEELS_DIR" -r "$KIT_ROOT/requirements-build.txt"
elif [[ "$OFFLINE" -eq 1 ]]; then
  echo "Режим --offline: нет пакетов в venv и нет vendor/wheels." >&2
  echo "На Windows: py -3 tools/download_linux_wheels.py && python tools/pack_linux_build.py --zip" >&2
  exit 1
else
  export PIP_DEFAULT_TIMEOUT="${PIP_DEFAULT_TIMEOUT:-15}"
  export PIP_RETRIES="${PIP_RETRIES:-1}"
  python -m pip install -q --upgrade pip
  python -m pip install -q -r "$KIT_ROOT/requirements-build.txt"
fi

RELEASE_ARGS=(--local)
if [[ "$NO_VERIFY" -eq 1 ]]; then
  RELEASE_ARGS+=(--no-verify)
fi
if [[ "$OFFLINE" -eq 1 ]]; then
  RELEASE_ARGS+=(--offline)
fi
RELEASE_ARGS+=("${BUILD_ARGS[@]}")
python "$RELEASE_SCRIPT" "${RELEASE_ARGS[@]}"
