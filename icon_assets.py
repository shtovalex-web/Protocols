# -*- coding: utf-8 -*-
"""Значок приложения: извлечение PNG из icon.ico (без Pillow).

В Linux ELF иконка не вшивается как у .exe — нужен PNG + файл .desktop.
"""

from __future__ import annotations

import struct
from pathlib import Path

ICON_PNG_NAME = "protocoloot.png"
DESKTOP_FILENAME = "ProtocolOOT.desktop"


def extract_png_from_ico(ico_path: Path | str, png_path: Path | str) -> Path:
    """
    Вынуть PNG-кадр из .ico (современные ICO часто хранят PNG целиком).
    Берётся самый крупный кадр с сигнатурой PNG.
    """
    src = Path(ico_path)
    dest = Path(png_path)
    data = src.read_bytes()
    if len(data) < 6:
        raise ValueError(f"Слишком короткий ICO: {src}")
    reserved, ico_type, count = struct.unpack_from("<HHH", data, 0)
    if reserved != 0 or ico_type != 1 or count < 1:
        raise ValueError(f"Неверный заголовок ICO: {src}")
    best: tuple[int, bytes] | None = None
    off = 6
    for _ in range(count):
        _w, _h, _colors, _res, _planes, _bpp, size, offset = struct.unpack_from(
            "<BBBBHHII", data, off
        )
        off += 16
        chunk = data[offset : offset + size]
        if len(chunk) >= 8 and chunk[:8] == b"\x89PNG\r\n\x1a\n":
            area_proxy = size  # крупнее буфер ≈ крупнее кадр
            if best is None or area_proxy > best[0]:
                best = (area_proxy, chunk)
    if best is None:
        raise ValueError(
            f"В {src} нет PNG-кадра. Положите protocoloot.png рядом вручную."
        )
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_bytes(best[1])
    return dest.resolve()


def ensure_png_beside_ico(ico_path: Path | str) -> Path | None:
    """Рядом с icon.ico создать icon.png / вернуть существующий."""
    ico = Path(ico_path)
    if not ico.is_file():
        return None
    png = ico.with_name("icon.png")
    if png.is_file() and png.stat().st_size > 32:
        return png.resolve()
    try:
        return extract_png_from_ico(ico, png)
    except (OSError, ValueError):
        return None


def write_linux_desktop_entry(
    out_dir: Path | str,
    *,
    binary_name: str = "ProtocolOOT_qt",
    icon_filename: str = ICON_PNG_NAME,
    app_name: str = "ProtocolOOT",
    comment: str = "Формирование протоколов охраны труда",
) -> Path:
    """
    Ярлык .desktop с абсолютными путями (для меню Linux / панели).
    Иконка — PNG рядом с бинарником (или data/templates/).
    """
    root = Path(out_dir).resolve()
    binary = root / binary_name
    icon = root / icon_filename
    if not icon.is_file():
        for cand in (
            root / "data" / "templates" / icon_filename,
            root / "data" / "templates" / "icon.png",
            root / "data" / icon_filename,
            root / "data" / "icon.png",
        ):
            if cand.is_file():
                icon = cand
                break
    exec_path = str(binary)
    # Абсолютный путь к PNG — файловый менеджер рисует картинку у .desktop
    icon_path = str(icon.resolve()) if icon.is_file() else "protocoloot"
    text = (
        "[Desktop Entry]\n"
        "Version=1.0\n"
        "Type=Application\n"
        f"Name={app_name}\n"
        f"Comment={comment}\n"
        f"Exec={exec_path}\n"
        f"Icon={icon_path}\n"
        f"Path={root}\n"
        "Terminal=false\n"
        "Categories=Office;Education;\n"
        "StartupNotify=true\n"
    )
    desktop = root / DESKTOP_FILENAME
    desktop.write_text(text, encoding="utf-8", newline="\n")
    try:
        desktop.chmod(desktop.stat().st_mode | 0o111)
    except OSError:
        pass
    return desktop


def install_linux_icon_files(
    out_dir: Path | str,
    *,
    ico_candidates: list[Path] | None = None,
    binary_name: str = "ProtocolOOT_qt",
) -> dict[str, Path]:
    """
    В комплект: protocoloot.png рядом с бинарником + ProtocolOOT.desktop.
    """
    root = Path(out_dir).resolve()
    result: dict[str, Path] = {}
    candidates = list(ico_candidates or [])
    candidates.extend(
        [
            root / "data" / "templates" / "icon.ico",
            root / "data" / "icon.ico",
            root / "icon.ico",
            root / "data" / "templates" / "icon.png",
            root / "data" / "icon.png",
        ]
    )
    png_dest = root / ICON_PNG_NAME
    source_png: Path | None = None
    source_ico: Path | None = None
    for c in candidates:
        if not c.is_file():
            continue
        if c.suffix.lower() == ".png":
            source_png = c
            break
        if c.suffix.lower() == ".ico" and source_ico is None:
            source_ico = c
    if source_png is not None:
        png_dest.write_bytes(source_png.read_bytes())
    elif source_ico is not None:
        extract_png_from_ico(source_ico, png_dest)
    else:
        return result
    result["png"] = png_dest
    # копия в templates для единообразия раскладки
    templates = root / "data" / "templates"
    if templates.is_dir():
        shutil_copy = templates / "icon.png"
        shutil_copy.write_bytes(png_dest.read_bytes())
        result["templates_png"] = shutil_copy
    desktop = write_linux_desktop_entry(
        root, binary_name=binary_name, icon_filename=ICON_PNG_NAME
    )
    result["desktop"] = desktop
    return result
