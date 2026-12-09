#!/usr/bin/env bash
# Установить значок ProtocolOOT в меню и (по возможности) в файловом менеджере.
#
# Фиолетовый «ромб с шестерёнками» у файла ProtocolOOT_qt — стандартный значок
# Linux для ELF: в бинарник картинку не вшить (в отличие от .exe Windows).
# Рабочие варианты: ProtocolOOT.desktop + metadata::custom-icon (Nautilus/Caja/…).
set -euo pipefail
ROOT="$(cd "$(dirname "$0")" && pwd)"
OUT="${1:-$ROOT/out_linux}"
if [[ ! -x "$OUT/ProtocolOOT_qt" && -x "$ROOT/ProtocolOOT_qt" ]]; then
  OUT="$ROOT"
fi
if [[ ! -x "$OUT/ProtocolOOT_qt" ]]; then
  echo "Нет $OUT/ProtocolOOT_qt — укажите папку готовой сборки:" >&2
  echo "  $0 /path/to/release/out_linux" >&2
  exit 1
fi

BIN="$OUT/ProtocolOOT_qt"
ICON="$OUT/protocoloot.png"
[[ -f "$ICON" ]] || ICON="$OUT/data/templates/icon.png"
if [[ ! -f "$ICON" ]]; then
  echo "Нет protocoloot.png рядом с программой. Пересоберите комплект." >&2
  exit 1
fi

ICON_ABS="$(readlink -f "$ICON" 2>/dev/null || realpath "$ICON" 2>/dev/null || echo "$ICON")"
BIN_ABS="$(readlink -f "$BIN" 2>/dev/null || realpath "$BIN" 2>/dev/null || echo "$BIN")"
OUT_ABS="$(readlink -f "$OUT" 2>/dev/null || realpath "$OUT" 2>/dev/null || echo "$OUT")"
ICON_URI="file://$ICON_ABS"

write_desktop() {
  local dest="$1"
  local mode="$2"
  cat >"$dest" <<EOF
[Desktop Entry]
Version=1.0
Type=Application
Name=ProtocolOOT
Comment=Формирование протоколов охраны труда
Exec=$BIN_ABS
Icon=protocoloot
Path=$OUT_ABS
Terminal=false
Categories=Office;Education;
StartupNotify=true
EOF
  chmod "$mode" "$dest"
}

# --- 1) Иконка в теме пользователя ---
HICOLOR="${XDG_DATA_HOME:-$HOME/.local/share}/icons/hicolor/256x256/apps"
mkdir -p "$HICOLOR"
cp -f "$ICON_ABS" "$HICOLOR/protocoloot.png"
if command -v gtk-update-icon-cache >/dev/null 2>&1; then
  gtk-update-icon-cache -f "${XDG_DATA_HOME:-$HOME/.local/share}/icons/hicolor" >/dev/null 2>&1 || true
fi

# --- 2) Ярлык в меню + в папке сборки (с картинкой) ---
APP_DIR="${XDG_DATA_HOME:-$HOME/.local/share}/applications"
mkdir -p "$APP_DIR"
write_desktop "$APP_DIR/ProtocolOOT.desktop" 644
write_desktop "$OUT/ProtocolOOT.desktop" 755
if command -v update-desktop-database >/dev/null 2>&1; then
  update-desktop-database "$APP_DIR" >/dev/null 2>&1 || true
fi

# --- 3) Свой значок на самом ProtocolOOT_qt (где поддерживается) ---
if command -v gio >/dev/null 2>&1; then
  gio set "$BIN_ABS" metadata::custom-icon "$ICON_URI" 2>/dev/null \
    || gio set -t string "$BIN_ABS" metadata::custom-icon "$ICON_URI" 2>/dev/null \
    || true
  echo "Попытка сменить значок у ELF: metadata::custom-icon"
  echo "  Обновите папку (F5). Если осталась «шестерёнка» — это ограничение ФМ."
fi

echo
echo "Готово."
echo "  Меню:     $APP_DIR/ProtocolOOT.desktop"
echo "  В папке:  $OUT/ProtocolOOT.desktop  ← кликайте этот файл (будет ваша картинка)"
echo "  Иконка:   $ICON_ABS"
echo "  Бинарник ProtocolOOT_qt часто остаётся с системной шестерёнкой — так устроен Linux."
