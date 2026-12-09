# Сборка ProtocolOOT Qt (Linux onedir)

## Автономный комплект (без всего репозитория)

На Windows (перед переносом на Linux):

```text
python linux_port/prepare.py
python tools/pack_linux_build.py --zip
```

Получите `ProtocolOOT_linux_build_<версия>.zip` (POSIX-пути) — перенесите на Linux-ПК.

**Не используйте** PowerShell `Compress-Archive`: в архиве будут пути с `\`, и на Linux не появятся каталоги `lib/`, `app/`, `release/`.

## На Linux-ПК (сборка Qt onedir)

```bash
unzip ProtocolOOT_linux_build_1.6.0.zip
cd ProtocolOOT_linux_build_1.6.0
chmod +x *.sh
./install_deps.sh              # системные пакеты + venv + PySide6
./check_env.sh                 # диагностика
./build.sh                     # → release/out_linux/ProtocolOOT_qt + _internal/ + data/
```

Без доступа к PyPI:

```bash
# Нет DNS — пропуск apt + wheels из комплекта (если vendor/wheels есть):
./install_deps.sh --skip-system
./build.sh --skip-check

# Если зависимости уже в .venv-linux:
./build.sh --offline --skip-check
```

Подготовка колёс на Windows (нужен интернет один раз):

```text
py -3 tools/download_linux_wheels.py
python tools/pack_linux_build.py --zip
```

Нужен Python **3.10+** (рекомендуется **3.11–3.12**).

Если комплект лежит на `/mnt/c/...` (WSL + общая папка Windows):

```bash
./sync_workspace.sh            # копия в ~/ProtocolOOT_linux_build
cd ~/ProtocolOOT_linux_build
./check_env.sh && ./build.sh
```

Сборку выполняйте в локальном каталоге гостя (`~/…`), не на `vboxsf` / `/mnt/...`.

## Результат

```text
release/out_linux/
  ProtocolOOT_qt     ← запуск (chmod +x)
  _internal/         ← Python/Qt (не удалять)
  data/              ← FAQ, инструкции, forms_qt/<версия>/
  ИНСТРУКЦИЯ_папки_сборки.txt
```

Переносите на другой ПК **всю папку** целиком.

Только бинарник (без докладки data/):

```bash
source .venv-linux/bin/activate
python release/build_release_linux.py --binary-only --no-verify
```

Старая tk onefile (не рекомендуется):

```bash
python release/build_release_linux.py --local --legacy-tk --no-verify
```

## Требования

- Python **3.10+** (лучше 3.11–3.12)
- `binutils` (objdump), `python3-dev` (libpython)
- PySide6 (ставит `./install_deps.sh`)
- LibreOffice — для PDF/ODT на целевом ПК пользователя

Debian/Ubuntu:

```bash
sudo apt-get update
sudo apt-get install -y python3 python3-venv python3-dev binutils
```

ALT Linux 10:

```bash
sudo apt-get update
sudo apt-get install -y python3.11 python3.11-tools python3.11-dev libpython3.11 \
  python3-module-pip binutils
```

## Структура комплекта

```text
ProtocolOOT_linux_build/
  app/                 — исходники + ui_pyside6 + main_qt.py
  release/             — build_release_linux.py, protocol_oot_linux_qt.spec
  lib/                 — sh_common.sh
  vendor/wheels/       — опционально офлайн-колёса
  *.sh                 — install_deps, check_env, build, run
  requirements*.txt
```
