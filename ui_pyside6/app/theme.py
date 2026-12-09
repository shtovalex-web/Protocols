# -*- coding: utf-8 -*-
"""QSS-темы ProtocolOOT Qt: палитры схем (как в tk ui_theme)."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtWidgets import QApplication

STYLES_DIR = Path(__file__).resolve().parent / "styles"
DEFAULT_THEME = "theme_nordic.qss"
DEFAULT_SCHEME_ID = "nordic"

# id → файл (для совместимости / ручного правления). Контент берётся из палитры.
_SCHEME_TO_QSS: dict[str, str] = {
    "nordic": "theme_nordic.qss",
    "grafik": "theme_grafik.qss",
    "green": "theme_green.qss",
    "forest": "theme_green.qss",
    "slate": "theme_slate.qss",
    "warm": "theme_warm.qss",
}

SCHEME_CHOICES: tuple[tuple[str, str], ...] = (
    ("nordic", "Nordic"),
    ("grafik", "Классическая (синяя)"),
    ("green", "Зелёная"),
    ("slate", "Серая"),
    ("warm", "Тёплая"),
)


def _palette(
    *,
    window_bg: str,
    surface: str,
    text: str,
    text_hint: str,
    border: str,
    field_bg: str,
    field_date: str,
    accent: str,
    accent_hover: str,
    select_bg: str,
    menu_bg: str,
    button_bg: str,
    button_hover: str,
    button_pressed: str,
    primary_bg: str,
    primary_hover: str,
    primary_text: str = "#FFFFFF",
    danger_bg: str = "#C62828",
    danger_hover: str = "#B71C1C",
    danger_text: str = "#FFFFFF",
    button_disabled_bg: str = "#E0E0E0",
    button_disabled_text: str = "#9E9E9E",
) -> dict[str, str]:
    return {
        "window_bg": window_bg,
        "surface": surface,
        "text": text,
        "text_hint": text_hint,
        "border": border,
        "field_bg": field_bg,
        "field_date": field_date,
        "accent": accent,
        "accent_hover": accent_hover,
        "select_bg": select_bg,
        "menu_bg": menu_bg,
        "button_bg": button_bg,
        "button_hover": button_hover,
        "button_pressed": button_pressed,
        "primary_bg": primary_bg,
        "primary_hover": primary_hover,
        "primary_text": primary_text,
        "danger_bg": danger_bg,
        "danger_hover": danger_hover,
        "danger_text": danger_text,
        "button_disabled_bg": button_disabled_bg,
        "button_disabled_text": button_disabled_text,
    }


_PALETTES: dict[str, dict[str, str]] = {
    "nordic": _palette(
        window_bg="#ECEFF4",
        surface="#FFFFFF",
        text="#1A237E",
        text_hint="#5C6BC0",
        border="#DDE3EA",
        field_bg="#F5FAFF",
        field_date="#FFFBF0",
        accent="#1A237E",
        accent_hover="#283593",
        select_bg="#BBDEFB",
        menu_bg="#F5F7FA",
        button_bg="#FFFFFF",
        button_hover="#F3F6FA",
        button_pressed="#D6E4F0",
        primary_bg="#1A237E",
        primary_hover="#283593",
    ),
    "grafik": _palette(
        window_bg="#E8EEF5",
        surface="#FFFFFF",
        text="#0D47A1",
        text_hint="#1565C0",
        border="#90CAF9",
        field_bg="#E3F2FD",
        field_date="#FFF8E1",
        accent="#1565C0",
        accent_hover="#0D47A1",
        select_bg="#90CAF9",
        menu_bg="#E3F2FD",
        button_bg="#BBDEFB",
        button_hover="#90CAF9",
        button_pressed="#64B5F6",
        primary_bg="#1565C0",
        primary_hover="#0D47A1",
    ),
    "green": _palette(
        window_bg="#E8F5E9",
        surface="#F1F8E9",
        text="#1B5E20",
        text_hint="#388E3C",
        border="#A5D6A7",
        field_bg="#F1F8E9",
        field_date="#FFFDE7",
        accent="#2E7D32",
        accent_hover="#1B5E20",
        select_bg="#A5D6A7",
        menu_bg="#C8E6C9",
        button_bg="#C8E6C9",
        button_hover="#A5D6A7",
        button_pressed="#81C784",
        primary_bg="#2E7D32",
        primary_hover="#1B5E20",
    ),
    "slate": _palette(
        window_bg="#ECEFF1",
        surface="#E0E4E8",
        text="#263238",
        text_hint="#546E7A",
        border="#B0BEC5",
        field_bg="#F5F7F8",
        field_date="#FFF8E1",
        accent="#455A64",
        accent_hover="#37474F",
        select_bg="#B0BEC5",
        menu_bg="#CFD8DC",
        button_bg="#CFD8DC",
        button_hover="#B0BEC5",
        button_pressed="#90A4AE",
        primary_bg="#455A64",
        primary_hover="#37474F",
    ),
    "warm": _palette(
        window_bg="#FFF8F0",
        surface="#FFF3E0",
        text="#BF360C",
        text_hint="#E65100",
        border="#FFCC80",
        field_bg="#FFF8F0",
        field_date="#FFFDE7",
        accent="#E65100",
        accent_hover="#BF360C",
        select_bg="#FFCC80",
        menu_bg="#FFE0B2",
        button_bg="#FFE0B2",
        button_hover="#FFCC80",
        button_pressed="#FFB74D",
        primary_bg="#E65100",
        primary_hover="#BF360C",
    ),
}
_PALETTES["forest"] = _PALETTES["green"]

_QSS_TEMPLATE = """\
QMainWindow, QDialog {{
    background-color: {window_bg};
    color: {text};
    font-size: 13px;
}}

QMenuBar {{
    background-color: {menu_bg};
    color: {text};
    padding: 4px;
    border-bottom: 1px solid {border};
}}

QMenuBar::item:selected {{
    background-color: {select_bg};
}}

QMenu {{
    background-color: {surface};
    border: 1px solid {border};
}}

QMenu::item:selected {{
    background-color: {select_bg};
}}

QGroupBox {{
    background-color: {surface};
    border: 1px solid {border};
    border-radius: 8px;
    /* Title рисуется в margin; дети — ниже (см. make_section + spacer) */
    margin-top: 14px;
    padding: 8px 10px 10px 10px;
    font-weight: 600;
}}

QGroupBox::title {{
    subcontrol-origin: margin;
    subcontrol-position: top left;
    left: 12px;
    padding: 0 6px;
    color: {accent};
}}

QWidget#groupBoxTopSpacer {{
    background: transparent;
    border: none;
    min-height: 14px;
    max-height: 20px;
}}

QLineEdit, QPlainTextEdit, QTextEdit, QSpinBox, QComboBox {{
    background-color: {field_bg};
    border: 1px solid {border};
    border-radius: 6px;
    padding: 8px 10px;
    min-height: 28px;
    selection-background-color: {select_bg};
    color: #212121;
}}

QLineEdit[role="date"] {{
    background-color: {field_date};
}}

QComboBox {{
    padding-right: 24px;
}}

QComboBox::drop-down {{
    width: 22px;
    border: none;
}}

QListWidget {{
    background-color: {surface};
    border: 1px solid {border};
    border-radius: 8px;
    padding: 4px;
    outline: none;
}}

QListWidget::item {{
    padding: 6px 8px;
    border-radius: 4px;
}}

QListWidget::item:selected {{
    background-color: {select_bg};
    color: {accent};
}}

QListWidget::item:hover {{
    background-color: {button_hover};
}}

QCheckBox {{
    spacing: 8px;
    color: {text};
    padding: 2px 0;
}}

QPushButton {{
    background-color: {button_bg};
    border: 1px solid {border};
    border-radius: 8px;
    padding: 8px 18px;
    color: {text};
    min-height: 34px;
    font-size: 13px;
}}

QDialog QPushButton,
QMessageBox QPushButton,
QDialogButtonBox QPushButton {{
    padding: 4px 12px;
    min-height: 26px;
    font-size: 12px;
    border-radius: 6px;
}}

QPushButton:hover {{
    background-color: {button_hover};
    border-color: {accent_hover};
}}

QPushButton:pressed {{
    background-color: {button_pressed};
}}

QPushButton:disabled {{
    background-color: {button_disabled_bg};
    color: {button_disabled_text};
    border-color: {border};
}}

QPushButton#primaryButton {{
    background-color: {primary_bg};
    color: {primary_text};
    border: 1px solid {primary_bg};
    font-weight: 600;
}}

QPushButton#primaryButton:hover {{
    background-color: {primary_hover};
    border-color: {primary_hover};
}}

QPushButton#primaryButton:disabled {{
    background-color: {button_disabled_bg};
    color: {button_disabled_text};
    border-color: {border};
    font-weight: 600;
}}

QPushButton#dangerButton {{
    background-color: {danger_bg};
    color: {danger_text};
    border: 1px solid {danger_bg};
    font-weight: 600;
}}

QPushButton#dangerButton:hover {{
    background-color: {danger_hover};
    border-color: {danger_hover};
}}

QPushButton#dangerButton:disabled {{
    background-color: {button_disabled_bg};
    color: {button_disabled_text};
    border-color: {border};
}}

QLabel#hintLabel {{
    color: {text_hint};
    font-weight: 400;
    font-size: 12px;
}}

QTabWidget::pane {{
    border: 1px solid {border};
    border-radius: 8px;
    background: {surface};
    top: -1px;
}}

QTabBar::tab {{
    background: {menu_bg};
    color: {text};
    border: 1px solid {border};
    border-bottom: none;
    border-top-left-radius: 6px;
    border-top-right-radius: 6px;
    padding: 8px 14px;
    margin-right: 2px;
}}

QTabBar::tab:selected {{
    background: {surface};
    font-weight: 600;
}}

QTabBar::tab:hover {{
    background: {button_hover};
}}

QStatusBar {{
    background: {menu_bg};
    color: {text_hint};
}}

QScrollArea {{
    border: none;
    background: transparent;
}}
"""


def qss_name_for_scheme(scheme_id: str) -> str:
    """Имя файла QSS для id цветовой схемы."""
    sid = (scheme_id or "").strip() or DEFAULT_SCHEME_ID
    return _SCHEME_TO_QSS.get(sid, DEFAULT_THEME)


def stylesheet_for_scheme(scheme_id: str) -> str:
    """Готовый QSS для схемы (разные палитры)."""
    sid = (scheme_id or "").strip() or DEFAULT_SCHEME_ID
    if sid == "forest":
        sid = "green"
    pal = _PALETTES.get(sid) or _PALETTES[DEFAULT_SCHEME_ID]
    body = _QSS_TEMPLATE.format(**pal)
    return f"/* ProtocolOOT Qt — схема {sid} */\n" + body


def theme_qss_path(name: str = DEFAULT_THEME) -> Path:
    """Путь к файлу темы (может отсутствовать, если стиль только из палитры)."""
    return STYLES_DIR / name


def apply_theme(app: QApplication, name: str = DEFAULT_THEME) -> Path:
    """Применить QSS-файл. Возвращает путь."""
    path = theme_qss_path(name)
    if path.is_file():
        app.setStyleSheet(path.read_text(encoding="utf-8"))
        return path
    # файл ещё не выгружен — собрать из палитры по имени
    sid = DEFAULT_SCHEME_ID
    for key, fname in _SCHEME_TO_QSS.items():
        if fname == name:
            sid = key
            break
    app.setStyleSheet(stylesheet_for_scheme(sid))
    return path


def apply_theme_for_scheme(app: QApplication, scheme_id: str) -> Path:
    """Применить тему по id схемы из app_settings (видимая смена палитры)."""
    css = stylesheet_for_scheme(scheme_id)
    app.setStyleSheet(css)
    # синхронизируем theme_nordic.qss и остальные файлы при наличии каталога
    path = theme_qss_path(qss_name_for_scheme(scheme_id))
    try:
        STYLES_DIR.mkdir(parents=True, exist_ok=True)
        path.write_text(css, encoding="utf-8")
    except OSError:
        pass
    return path
