"""Темы оформления в стиле Apple / macOS (светлая и тёмная) для графического интерфейса."""

from __future__ import annotations

from dataclasses import dataclass

from PySide6.QtGui import QColor

THEME_LIGHT = "light"
THEME_DARK = "dark"
THEMES = (THEME_LIGHT, THEME_DARK)


@dataclass(frozen=True, slots=True)
class ThemePalette:
    name: str
    canvas_bg: str
    card_bg: str
    subcard_bg: str
    card_border: str
    input_bg: str
    input_border: str
    input_ro_bg: str
    text: str
    text_muted: str
    accent: str
    accent_hover: str
    accent_pressed: str
    btn_bg: str
    btn_hover: str
    btn_border: str
    danger_text: str
    danger_hover: str
    pill_bg: str
    pill_border: str
    seg_bg: str
    seg_active_bg: str
    table_bg: str
    table_alt_bg: str
    table_header_bg: str
    table_sel_bg: str
    table_sel_text: str
    list_hover_bg: str
    divider: str
    scrollbar_handle: str
    status_pill_bg: str
    status_pill_text: str
    ok_bg: str
    ok_fg: str
    warn_bg: str
    warn_fg: str
    alert_bg: str
    alert_fg: str


PALETTES: dict[str, ThemePalette] = {
    THEME_LIGHT: ThemePalette(
        name=THEME_LIGHT,
        canvas_bg="#F5F5F7",
        card_bg="#FFFFFF",
        subcard_bg="#F9F9FB",
        card_border="#E5E5EA",
        input_bg="#FFFFFF",
        input_border="#D2D2D7",
        input_ro_bg="#F2F2F7",
        text="#1D1D1F",
        text_muted="#6E6E73",
        accent="#0071E3",
        accent_hover="#0077ED",
        accent_pressed="#005BBF",
        btn_bg="#FFFFFF",
        btn_hover="#F2F2F7",
        btn_border="#D2D2D7",
        danger_text="#D70015",
        danger_hover="#FFECEB",
        pill_bg="#EFEFF4",
        pill_border="#E5E5EA",
        seg_bg="#E5E5EA",
        seg_active_bg="#FFFFFF",
        table_bg="#FFFFFF",
        table_alt_bg="#FAFAFC",
        table_header_bg="#F5F5F7",
        table_sel_bg="#E4F0FF",
        table_sel_text="#1D1D1F",
        list_hover_bg="#F2F2F7",
        divider="#E5E5EA",
        scrollbar_handle="#C7C7CC",
        status_pill_bg="#EAF4FF",
        status_pill_text="#005BBF",
        ok_bg="#EBF9F0",
        ok_fg="#166534",
        warn_bg="#FFF8E6",
        warn_fg="#92400E",
        alert_bg="#FFECEB",
        alert_fg="#991B1B",
    ),
    THEME_DARK: ThemePalette(
        name=THEME_DARK,
        canvas_bg="#1C1C1E",
        card_bg="#2C2C2E",
        subcard_bg="#242426",
        card_border="#3A3A3C",
        input_bg="#1C1C1E",
        input_border="#48484A",
        input_ro_bg="#242426",
        text="#F5F5F7",
        text_muted="#A1A1A6",
        accent="#0A84FF",
        accent_hover="#409CFF",
        accent_pressed="#0066CC",
        btn_bg="#3A3A3C",
        btn_hover="#48484A",
        btn_border="#48484A",
        danger_text="#FF6961",
        danger_hover="#3B181B",
        pill_bg="#3A3A3C",
        pill_border="#48484A",
        seg_bg="#2C2C2E",
        seg_active_bg="#48484A",
        table_bg="#2C2C2E",
        table_alt_bg="#262628",
        table_header_bg="#222224",
        table_sel_bg="#163A63",
        table_sel_text="#FFFFFF",
        list_hover_bg="#3A3A3C",
        divider="#3A3A3C",
        scrollbar_handle="#5C5C60",
        status_pill_bg="#143252",
        status_pill_text="#7CC0FF",
        ok_bg="#143321",
        ok_fg="#6EE7B7",
        warn_bg="#382B11",
        warn_fg="#FCD34D",
        alert_bg="#3B181B",
        alert_fg="#FCA5A5",
    ),
}


def normalize_theme(theme: str | None) -> str:
    return THEME_DARK if (theme or "").strip().lower() == THEME_DARK else THEME_LIGHT


def get_palette(theme: str | None) -> ThemePalette:
    return PALETTES[normalize_theme(theme)]


def status_colors(theme: str | None) -> dict[str, tuple[QColor, QColor]]:
    p = get_palette(theme)
    return {
        "ok": (QColor(p.ok_bg), QColor(p.ok_fg)),
        "warn": (QColor(p.warn_bg), QColor(p.warn_fg)),
        "alert": (QColor(p.alert_bg), QColor(p.alert_fg)),
        "neutral": (QColor(p.table_bg), QColor(p.text)),
    }


def build_stylesheet(theme: str | None) -> str:
    """Собрать QSS-таблицу стилей в духе macOS / Apple HIG."""
    p = get_palette(theme)
    return f"""
    QMainWindow, QDialog {{
        background-color: {p.canvas_bg};
        color: {p.text};
        font-family: "Segoe UI", "SF Pro Text", Arial, sans-serif;
        font-size: 13px;
    }}
    QWidget {{
        color: {p.text};
        font-family: "Segoe UI", "SF Pro Text", Arial, sans-serif;
        font-size: 13px;
    }}

    QFrame#card {{
        background-color: {p.card_bg};
        border: 1px solid {p.card_border};
        border-radius: 12px;
    }}
    QFrame#subCard {{
        background-color: {p.subcard_bg};
        border: 1px solid {p.card_border};
        border-radius: 10px;
    }}

    QLabel {{
        background: transparent;
        border: none;
    }}
    QLabel#appTitle {{
        font-size: 16px;
        font-weight: 600;
        color: {p.text};
    }}
    QLabel#sectionTitle {{
        font-size: 13px;
        font-weight: 600;
        color: {p.text};
    }}
    QLabel#mutedLabel {{
        font-size: 12px;
        color: {p.text_muted};
    }}
    QLabel#statusPill, QLabel#summaryPill {{
        background-color: {p.status_pill_bg};
        color: {p.status_pill_text};
        border-radius: 11px;
        padding: 4px 12px;
        font-size: 12px;
        font-weight: 600;
    }}

    QLineEdit, QComboBox {{
        background-color: {p.input_bg};
        color: {p.text};
        border: 1px solid {p.input_border};
        border-radius: 8px;
        padding: 5px 9px;
        min-height: 20px;
    }}
    QSpinBox {{
        background-color: {p.input_bg};
        color: {p.text};
        border: 1px solid {p.input_border};
        border-radius: 8px;
        padding: 3px 8px;
        min-height: 24px;
    }}
    QLineEdit:focus, QSpinBox:focus, QComboBox:focus {{
        border: 1.5px solid {p.accent};
    }}
    QLineEdit:read-only {{
        background-color: {p.input_ro_bg};
        color: {p.text_muted};
    }}

    QComboBox::drop-down {{
        subcontrol-origin: padding;
        subcontrol-position: top right;
        width: 24px;
        border: none;
        border-top-right-radius: 8px;
        border-bottom-right-radius: 8px;
    }}
    QComboBox QAbstractItemView {{
        background-color: {p.card_bg};
        color: {p.text};
        border: 1px solid {p.card_border};
        border-radius: 8px;
        selection-background-color: {p.table_sel_bg};
        selection-color: {p.table_sel_text};
        outline: 0;
        padding: 3px;
    }}

    QPushButton {{
        background-color: {p.btn_bg};
        color: {p.text};
        border: 1px solid {p.btn_border};
        border-radius: 8px;
        padding: 6px 13px;
        font-weight: 500;
    }}
    QPushButton:hover {{
        background-color: {p.btn_hover};
    }}
    QPushButton:pressed {{
        background-color: {p.divider};
    }}

    QPushButton[role="primary"] {{
        background-color: {p.accent};
        color: #FFFFFF;
        border: 1px solid {p.accent};
        font-weight: 600;
    }}
    QPushButton[role="primary"]:hover {{
        background-color: {p.accent_hover};
        border-color: {p.accent_hover};
    }}
    QPushButton[role="primary"]:pressed {{
        background-color: {p.accent_pressed};
        border-color: {p.accent_pressed};
    }}

    QPushButton[role="danger"] {{
        background-color: {p.btn_bg};
        color: {p.danger_text};
        border: 1px solid {p.btn_border};
    }}
    QPushButton[role="danger"]:hover {{
        background-color: {p.danger_hover};
    }}

    QPushButton[role="pill"] {{
        background-color: {p.pill_bg};
        color: {p.text};
        border: 1px solid {p.pill_border};
        border-radius: 13px;
        padding: 4px 6px;
        font-size: 12px;
        font-weight: 500;
    }}
    QPushButton[role="pill"]:hover {{
        background-color: {p.btn_hover};
    }}
    QPushButton[role="pill"]:checked {{
        background-color: {p.accent};
        color: #FFFFFF;
        border-color: {p.accent};
        font-weight: 600;
    }}

    QPushButton[role="compact"] {{
        padding: 5px 8px;
        min-width: 28px;
    }}

    QPushButton[role="link"] {{
        background: transparent;
        border: none;
        color: {p.accent};
        padding: 3px 8px;
        font-weight: 600;
    }}
    QPushButton[role="link"]:hover {{
        background-color: {p.table_sel_bg};
        border-radius: 6px;
    }}

    QCheckBox {{
        spacing: 7px;
        background: transparent;
    }}

    QTabWidget::pane {{
        border: none;
        background: transparent;
        margin-top: 8px;
    }}
    QTabBar {{
        background-color: {p.seg_bg};
        border-radius: 10px;
    }}
    QTabBar::tab {{
        background: transparent;
        color: {p.text_muted};
        border: none;
        border-radius: 8px;
        padding: 6px 18px;
        margin: 3px;
        font-weight: 500;
    }}
    QTabBar::tab:selected {{
        background-color: {p.seg_active_bg};
        color: {p.text};
        font-weight: 600;
    }}
    QTabBar::tab:hover:!selected {{
        color: {p.text};
    }}

    QListWidget {{
        background-color: {p.table_bg};
        color: {p.text};
        border: 1px solid {p.card_border};
        border-radius: 10px;
        padding: 4px;
        outline: 0;
    }}
    QListWidget::item {{
        border-radius: 8px;
        padding: 7px 10px;
        margin: 1px 0px;
    }}
    QListWidget::item:hover {{
        background-color: {p.list_hover_bg};
    }}
    QListWidget::item:selected {{
        background-color: {p.table_sel_bg};
        color: {p.table_sel_text};
    }}

    QTableWidget {{
        background-color: {p.table_bg};
        alternate-background-color: {p.table_alt_bg};
        color: {p.text};
        border: 1px solid {p.card_border};
        border-radius: 10px;
        gridline-color: {p.divider};
        selection-background-color: {p.table_sel_bg};
        selection-color: {p.table_sel_text};
        outline: 0;
    }}
    QTableWidget::item {{
        padding: 4px 8px;
    }}
    QHeaderView::section {{
        background-color: {p.table_header_bg};
        color: {p.text_muted};
        border: none;
        border-bottom: 1px solid {p.divider};
        border-right: 1px solid {p.divider};
        padding: 6px 8px;
        font-size: 12px;
        font-weight: 600;
    }}
    QTableCornerButton::section {{
        background-color: {p.table_header_bg};
        border: none;
        border-bottom: 1px solid {p.divider};
    }}

    QSplitter::handle {{
        background: transparent;
        width: 8px;
    }}

    QScrollBar:vertical {{
        background: transparent;
        width: 10px;
        margin: 2px;
    }}
    QScrollBar::handle:vertical {{
        background-color: {p.scrollbar_handle};
        border-radius: 4px;
        min-height: 28px;
    }}
    QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical,
    QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{
        height: 0px;
        background: none;
    }}
    QScrollBar:horizontal {{
        background: transparent;
        height: 10px;
        margin: 2px;
    }}
    QScrollBar::handle:horizontal {{
        background-color: {p.scrollbar_handle};
        border-radius: 4px;
        min-width: 28px;
    }}
    QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal,
    QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal {{
        width: 0px;
        background: none;
    }}
    """
