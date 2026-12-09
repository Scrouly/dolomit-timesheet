"""Этап 7: однооконный интерфейс генератора табелей и ведомостей на Qt 6 (PySide6).

Компоновка:
* сверху — панель базы ``tabeli.db``, папок DBF/графиков, года/месяца и пакетных команд;
* слева — список профилей книг (создание, импорт .xlsx, удаление, сборка и обновление);
* справа — вкладка «Состав и назначения книги» (массовое назначение графика, статусы)
  и вкладка «Подбор людей из DBF» (фильтры + отметка галочками).
"""

from __future__ import annotations

import argparse
import os
import sys
from collections.abc import Mapping, Sequence
from datetime import date
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QSplitter,
    QTabWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from tabeli.assignments import (
    BOOK_KIND_TITLES,
    BOOK_KINDS,
    BOOK_TAB,
    AppSettings,
    BookProfile,
    ProfileMember,
    ProfileStore,
    build_book_from_profile,
    effective_graphs,
    from_portable_path,
    generate_all_profiles,
    resolve_member_schedule,
    sort_profile_members,
    to_portable_path,
)
from tabeli.dbf_reader import (
    CONTRACT_DEPARTMENT,
    Norm,
    Person,
    department_title,
    is_leader_person,
    person_sort_key,
    read_departments,
    read_norms,
    read_people,
    read_positions,
    worked_in_period,
)
from tabeli.graph_model import Graph
from tabeli.graph_parser import load_graphs
from tabeli.graph_sheet import LabelEntry, graph_label_table
from tabeli.gui.theme import (
    THEME_DARK,
    THEME_LIGHT,
    build_stylesheet,
    normalize_theme,
    status_colors,
)
from tabeli.suggest import Suggestion, suggest_all
from tabeli.tab_sheet import DEFAULT_HEAD_TITLE
from tabeli.workbook_updater import (
    UpdatePlan,
    apply_workbook_update,
    inspect_workbook_for_update,
    rollover_profiles_to_year,
)
from tabeli.xlsx_importer import import_book_profile, import_books_folder


class UpdateBookDialog(QDialog):
    """Диалог подтверждения изменений перед безопасным обновлением существующей книги."""

    def __init__(
        self,
        plan: UpdatePlan,
        positions: Mapping[int, str],
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.plan = plan
        self.setWindowTitle(f"Обновление книги: {plan.xlsx_path.name}")
        self.resize(720, 520)

        layout = QVBoxLayout(self)
        preserved_text = ", ".join(plan.preserved_sheets) if plan.preserved_sheets else "нет"
        info = QLabel(
            f"<b>Файл:</b> {plan.xlsx_path}<br>"
            f"<b>Обновляемый мастер-лист:</b> «{plan.master_sheet_name}» "
            f"({BOOK_KIND_TITLES.get(plan.kind, plan.kind)})<br>"
            f"<b>Нетронутые вкладки:</b> {preserved_text}"
        )
        info.setWordWrap(True)
        layout.addWidget(info)

        self.backup_chk = QCheckBox("Создать резервную копию (*_backup_...) перед сохранением")
        self.backup_chk.setChecked(True)
        layout.addWidget(self.backup_chk)

        self.sync_edits_chk = QCheckBox(
            f"Перенести ручные правки из Excel в профиль (обнаружено: {len(plan.excel_edits)})"
        )
        self.sync_edits_chk.setChecked(True)
        layout.addWidget(self.sync_edits_chk)

        self.add_list = self._make_people_list(
            "Новые сотрудники подразделения в DBF (отметьте для добавления):",
            plan.newly_hired,
            positions,
            checked_by_default=True,
        )
        self.dismissed_list = self._make_people_list(
            "Уволенные в DBF (отметьте, чтобы убрать с мастер-листа):",
            plan.dismissed,
            positions,
            checked_by_default=True,
        )
        self.transferred_list = self._make_people_list(
            "Переведённые в другой цех/участок в DBF (молча не удаляются — отметьте, если нужно убрать):",
            plan.transferred,
            positions,
            checked_by_default=False,
        )
        for caption, widget in (
            ("Принятые / новые в цехе:", self.add_list),
            ("Уволенные:", self.dismissed_list),
            ("Переведённые в другой цех:", self.transferred_list),
        ):
            layout.addWidget(QLabel(caption))
            layout.addWidget(widget)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    @staticmethod
    def _make_people_list(
        tooltip: str,
        people: tuple[Person, ...],
        positions: Mapping[int, str],
        *,
        checked_by_default: bool,
    ) -> QListWidget:
        lw = QListWidget()
        lw.setToolTip(tooltip)
        lw.setMaximumHeight(110)
        for p in people:
            pos = positions.get(p.position_code, "") if p.position_code else ""
            item = QListWidgetItem(f"{p.tn} — {p.fio} (цех {p.no}/{p.uch}, {pos})")
            item.setData(Qt.ItemDataRole.UserRole, p.tn)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(
                Qt.CheckState.Checked if checked_by_default else Qt.CheckState.Unchecked
            )
            lw.addItem(item)
        return lw

    @staticmethod
    def _checked_tns(lw: QListWidget) -> list[int]:
        out: list[int] = []
        for idx in range(lw.count()):
            item = lw.item(idx)
            if item.checkState() == Qt.CheckState.Checked:
                out.append(int(item.data(Qt.ItemDataRole.UserRole)))
        return out

    def selected_add_tns(self) -> list[int]:
        return self._checked_tns(self.add_list)

    def selected_remove_tns(self) -> list[int]:
        return self._checked_tns(self.dismissed_list) + self._checked_tns(self.transferred_list)


def _short_fio(fio: str) -> str:
    """Преобразовать «Фамилия Имя Отчество» в формат подписей «И.О.Фамилия»."""
    parts = [p for p in fio.strip().split() if p]
    if len(parts) >= 3:
        return f"{parts[1][0]}.{parts[2][0]}.{parts[0]}"
    if len(parts) == 2:
        if "." in parts[1]:
            return f"{parts[1]}{parts[0]}"
        return f"{parts[1][0]}.{parts[0]}"
    return fio.strip()


_DEFAULT_HEAD_TITLES = (
    DEFAULT_HEAD_TITLE,
    "Главный механик",
    "Главный бухгалтер",
    "Главный конструктор",
    "Главный энергетик",
    "Начальник службы",
    "Начальник службы охраны",
    "Начальник сбыта",
    'Начальник карьера "Гралево" по добыче доломита',
    'Генеральный директор ОАО "Доломит"',
    "Заместитель главного инженера по производству",
)


def _format_extra_signers(signers: Sequence[tuple[str, str]]) -> str:
    parts: list[str] = []
    for role, name in signers:
        r, n = role.strip(), name.strip()
        if r and n:
            parts.append(f"{r}: {n}")
        elif r or n:
            parts.append(r or n)
    return "; ".join(parts)


def _parse_extra_signers(text: str) -> tuple[tuple[str, str], ...]:
    out: list[tuple[str, str]] = []
    for chunk in text.split(";"):
        raw = chunk.strip()
        if not raw:
            continue
        if ":" in raw:
            role, name = raw.split(":", 1)
            out.append((role.strip(), name.strip()))
        elif "—" in raw:
            role, name = raw.split("—", 1)
            out.append((role.strip(), name.strip()))
        else:
            out.append((raw, ""))
    return tuple(out)


class CodeComboBox(QComboBox):
    """Выпадающий список кодов («07 — Цех №7») с интерфейсом .text()/.setText()/.clear()."""

    def __init__(
        self,
        *,
        empty_label: str,
        editable: bool = False,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._empty_label = empty_label
        self.setEditable(editable)
        self.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.setMinimumContentsLength(10)
        if editable:
            self.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
            if self.lineEdit() is not None:
                self.lineEdit().setPlaceholderText(empty_label)
            self.currentIndexChanged.connect(self._clear_line_on_empty)
        self.addItem(empty_label, "")
        if editable:
            self._clear_line_on_empty(0)

    def _clear_line_on_empty(self, index: int) -> None:
        if self.isEditable() and index == 0 and self.lineEdit() is not None:
            le = self.lineEdit()
            was = le.blockSignals(True)
            le.clear()
            le.blockSignals(was)

    def text(self) -> str:
        if not self.isEditable():
            return str(self.currentData() or "")
        raw = self.currentText().strip()
        if not raw or raw == self._empty_label:
            return ""
        idx = self.currentIndex()
        if idx > 0 and raw == self.itemText(idx):
            return str(self.itemData(idx) or "")
        prefix = raw.split("—", 1)[0].strip()
        if self.findData(prefix) >= 0:
            return prefix
        if prefix.isdigit() and len(prefix) == 1 and self.findData(prefix.zfill(2)) >= 0:
            return prefix.zfill(2)
        return prefix

    def setText(self, value: str) -> None:
        code = (value or "").strip()
        if not code:
            self.setCurrentIndex(0)
            self._clear_line_on_empty(0)
            return
        idx = self.findData(code)
        if idx < 0 and code.isdigit() and len(code) == 1:
            idx = self.findData(code.zfill(2))
        if idx >= 0:
            self.setCurrentIndex(idx)
            return
        if self.isEditable():
            self.setCurrentIndex(-1)
            self.setEditText(code)
        else:
            self.setCurrentIndex(0)

    def clear(self) -> None:  # type: ignore[override]
        self.setText("")

    def set_options(
        self,
        options: Sequence[tuple[str, str]],
        *,
        preserve_value: str | None = None,
    ) -> None:
        wanted = self.text() if preserve_value is None else preserve_value.strip()
        was = self.blockSignals(True)
        try:
            super().clear()
            self.addItem(self._empty_label, "")
            for code, title in options:
                label = f"{code} — {title}" if title else code
                self.addItem(label, code)
            self.setText(wanted)
        finally:
            self.blockSignals(was)


class TextComboBox(QComboBox):
    """Редактируемый выпадающий список текстовых подсказок с .text()/.setText()/.clear()."""

    def __init__(self, *, placeholder: str = "", parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setEditable(True)
        self.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.setMinimumContentsLength(12)
        if placeholder and self.lineEdit() is not None:
            self.lineEdit().setPlaceholderText(placeholder)

    def text(self) -> str:
        return self.currentText()

    def setText(self, value: str) -> None:
        text = value or ""
        idx = self.findText(text)
        if idx >= 0:
            self.setCurrentIndex(idx)
        else:
            self.setCurrentIndex(-1)
            self.setEditText(text)

    def clear(self) -> None:  # type: ignore[override]
        self.setText("")

    def set_options(self, items: Sequence[str], *, preserve_text: str | None = None) -> None:
        wanted = self.currentText() if preserve_text is None else preserve_text
        was = self.blockSignals(True)
        try:
            super().clear()
            seen: set[str] = set()
            for raw in items:
                s = raw.strip()
                if s and s not in seen:
                    seen.add(s)
                    self.addItem(s)
            self.setText(wanted)
        finally:
            self.blockSignals(was)


class MainWindow(QMainWindow):
    """Главное однооконное рабочее место специалиста ОТиЗ."""

    def __init__(self, db_path: str | Path | None = None) -> None:
        super().__init__()
        initial_db = Path(db_path) if db_path else Path.cwd() / "tabeli.db"
        self.store = ProfileStore(initial_db)
        self.people: list[Person] = []
        self.people_by_tn: dict[int, Person] = {}
        self.positions: dict[int, str] = {}
        self.departments: dict[tuple[str, str], str] = {}
        self.norms: dict[str, dict[int, Norm]] = {}
        self.graphs: list[Graph] = []
        self.suggestions: dict[str, Suggestion] = {}
        self.entries: list[LabelEntry] = []

        self._profiles: list[BookProfile] = []
        self._current_profile: BookProfile | None = None
        self._loading_form = False
        self._syncing_card = False
        self._last_auto_dept = ""
        self._theme = THEME_LIGHT
        self._kind_filter = ""

        self.setWindowTitle("Табели и ведомости — ОАО «Доломит»")
        self.resize(1440, 880)
        self._build_ui()
        self._apply_settings(self.store.load_settings())
        self.refresh_profile_list()

    # ------------------------------------------------------------------ тема и построение интерфейса

    def apply_theme(self, theme: str, *, persist: bool = False) -> None:
        self._theme = normalize_theme(theme)
        self.setStyleSheet(build_stylesheet(self._theme))
        if hasattr(self, "btn_theme_toggle"):
            self.btn_theme_toggle.setText("☀ Светлая" if self._theme == THEME_DARK else "☾ Тёмная")
        self._refresh_member_statuses()
        if persist:
            self._save_current_settings()

    def toggle_theme(self) -> None:
        self.apply_theme(
            THEME_LIGHT if self._theme == THEME_DARK else THEME_DARK,
            persist=True,
        )

    def _set_sources_visible(self, visible: bool) -> None:
        self.sources_drawer.setVisible(visible)
        self.btn_toggle_sources.blockSignals(True)
        self.btn_toggle_sources.setChecked(visible)
        self.btn_toggle_sources.blockSignals(False)

    def toggle_book_card(self, visible: bool | None = None) -> None:
        target = self.book_card_body.isHidden() if visible is None else visible
        self.book_card_body.setVisible(target)
        self.btn_toggle_card.setText("▾ Свернуть" if target else "▸ Развернуть")

    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(14, 12, 14, 12)
        root.setSpacing(10)

        root.addWidget(self._build_top_panel())

        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.setHandleWidth(8)
        splitter.setChildrenCollapsible(False)
        splitter.addWidget(self._build_left_panel())
        splitter.addWidget(self._build_right_panel())
        splitter.setStretchFactor(0, 1)
        splitter.setStretchFactor(1, 3)
        splitter.setSizes([395, 1045])
        root.addWidget(splitter, stretch=1)

    def _build_top_panel(self) -> QFrame:
        card = QFrame()
        card.setObjectName("card")
        outer = QVBoxLayout(card)
        outer.setContentsMargins(14, 10, 14, 10)
        outer.setSpacing(10)

        self.db_edit = QLineEdit(str(self.store.db_path))
        self.db_edit.setReadOnly(True)
        btn_db = QPushButton("Открыть/создать БД…")
        btn_db.clicked.connect(self._choose_db_file)

        self.dbf_edit = QLineEdit()
        btn_dbf = QPushButton("Обзор…")
        btn_dbf.clicked.connect(lambda: self._browse_dir(self.dbf_edit, "Выберите папку с DBF"))

        self.graphs_edit = QLineEdit()
        self.graphs_edit.setPlaceholderText("Один или несколько путей через «;»")
        btn_add_graph = QPushButton("+ Папка графиков…")
        btn_add_graph.clicked.connect(self._add_graph_dir)

        self.output_root_edit = QLineEdit()
        btn_out = QPushButton("Обзор…")
        btn_out.clicked.connect(
            lambda: self._browse_dir(self.output_root_edit, "Корневая папка для готовых книг")
        )

        self.year_spin = QSpinBox()
        self.year_spin.setRange(2020, 2040)
        self.year_spin.setValue(2026)
        self.year_spin.valueChanged.connect(self._on_year_changed)

        self.month_spin = QSpinBox()
        self.month_spin.setRange(1, 12)
        self.month_spin.setValue(1)

        self.data_status_lbl = QLabel("DBF и графики не загружены")
        self.data_status_lbl.setObjectName("statusPill")

        self.btn_load_data = QPushButton("Загрузить DBF и графики")
        self.btn_load_data.setProperty("role", "primary")
        self.btn_load_data.clicked.connect(self.load_sources)
        self.btn_import_folder = QPushButton("Импорт папки…")
        self.btn_import_folder.clicked.connect(self.import_folder_dialog)
        self.btn_rollover = QPushButton("Перенос года…")
        self.btn_rollover.clicked.connect(self.rollover_dialog)
        self.btn_generate_all = QPushButton("Сформировать все")
        self.btn_generate_all.clicked.connect(self.generate_all_dialog)

        self.btn_toggle_sources = QPushButton("⚙ Пути и источники")
        self.btn_toggle_sources.setCheckable(True)
        self.btn_toggle_sources.setProperty("role", "pill")
        self.btn_toggle_sources.toggled.connect(self._set_sources_visible)

        self.btn_theme_toggle = QPushButton("☾ Тёмная")
        self.btn_theme_toggle.setProperty("role", "pill")
        self.btn_theme_toggle.clicked.connect(self.toggle_theme)

        bar = QHBoxLayout()
        bar.setSpacing(8)
        title_lbl = QLabel("Табели и ведомости")
        title_lbl.setObjectName("appTitle")
        bar.addWidget(title_lbl)
        bar.addWidget(self.data_status_lbl)
        bar.addStretch(1)
        bar.addWidget(QLabel("Год:"))
        bar.addWidget(self.year_spin)
        bar.addWidget(QLabel("Месяц:"))
        bar.addWidget(self.month_spin)
        for b in (
            self.btn_load_data,
            self.btn_import_folder,
            self.btn_rollover,
            self.btn_generate_all,
            self.btn_toggle_sources,
            self.btn_theme_toggle,
        ):
            bar.addWidget(b)
        outer.addLayout(bar)

        self.sources_drawer = QFrame()
        self.sources_drawer.setObjectName("subCard")
        grid = QGridLayout(self.sources_drawer)
        grid.setContentsMargins(12, 10, 12, 10)
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(8)
        grid.addWidget(QLabel("База (tabeli.db):"), 0, 0)
        grid.addWidget(self.db_edit, 0, 1)
        grid.addWidget(btn_db, 0, 2)
        grid.addWidget(QLabel("Папка DBF:"), 0, 3)
        grid.addWidget(self.dbf_edit, 0, 4)
        grid.addWidget(btn_dbf, 0, 5)
        grid.addWidget(QLabel("Папки графиков:"), 1, 0)
        grid.addWidget(self.graphs_edit, 1, 1)
        grid.addWidget(btn_add_graph, 1, 2)
        grid.addWidget(QLabel("Папка книг:"), 1, 3)
        grid.addWidget(self.output_root_edit, 1, 4)
        grid.addWidget(btn_out, 1, 5)
        outer.addWidget(self.sources_drawer)
        return card

    def _build_left_panel(self) -> QFrame:
        box = QFrame()
        box.setObjectName("card")
        box.setMinimumWidth(390)
        layout = QVBoxLayout(box)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(8)

        hdr_lbl = QLabel("Книги и профили")
        hdr_lbl.setObjectName("sectionTitle")
        layout.addWidget(hdr_lbl)

        self.profile_search_edit = QLineEdit()
        self.profile_search_edit.setPlaceholderText("Поиск по названию, цеху или пути…")
        self.profile_search_edit.setClearButtonEnabled(True)
        self.profile_search_edit.textChanged.connect(self._filter_profile_list)
        layout.addWidget(self.profile_search_edit)

        pills = QHBoxLayout()
        pills.setSpacing(4)
        self.filter_all_btn = QPushButton("Все (0)")
        self.filter_tab_btn = QPushButton("Табели (0)")
        self.filter_ved_btn = QPushButton("Ведомости (0)")
        for btn, kind_key in (
            (self.filter_all_btn, ""),
            (self.filter_tab_btn, "tab"),
            (self.filter_ved_btn, "ved"),
        ):
            btn.setCheckable(True)
            btn.setProperty("role", "pill")
            btn.clicked.connect(lambda _chk=False, k=kind_key: self._set_kind_filter(k))
            pills.addWidget(btn)
        self.filter_all_btn.setChecked(True)
        pills.addStretch(1)
        layout.addLayout(pills)

        self.profile_list = QListWidget()
        self.profile_list.setWordWrap(True)
        self.profile_list.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.profile_list.setSpacing(2)
        self.profile_list.currentRowChanged.connect(self._on_profile_selected)
        layout.addWidget(self.profile_list, stretch=1)

        btn_grid = QGridLayout()
        btn_grid.setSpacing(6)
        self.btn_new_profile = QPushButton("+ Новая")
        self.btn_new_profile.setToolTip("Создать новый профиль книги")
        self.btn_new_profile.clicked.connect(self.new_profile)
        self.btn_import_one = QPushButton("Импорт .xlsx…")
        self.btn_import_one.clicked.connect(self.import_one_dialog)
        self.btn_delete_profile = QPushButton("Удалить профиль")
        self.btn_delete_profile.setProperty("role", "danger")
        self.btn_delete_profile.clicked.connect(self.delete_current_profile)
        self.btn_build_one = QPushButton("Сформировать .xlsx…")
        self.btn_build_one.setProperty("role", "primary")
        self.btn_build_one.clicked.connect(self.build_current_book)
        self.btn_update_one = QPushButton("Обновить .xlsx…")
        self.btn_update_one.setToolTip("Безопасно обновить существующую книгу с сохранением месячных листов")
        self.btn_update_one.clicked.connect(self.update_existing_book)

        btn_grid.addWidget(self.btn_new_profile, 0, 0)
        btn_grid.addWidget(self.btn_import_one, 0, 1)
        btn_grid.addWidget(self.btn_build_one, 1, 0, 1, 2)
        btn_grid.addWidget(self.btn_update_one, 2, 0, 1, 2)
        btn_grid.addWidget(self.btn_delete_profile, 3, 0, 1, 2)
        layout.addLayout(btn_grid)
        return box

    def _build_right_panel(self) -> QTabWidget:
        self.tabs = QTabWidget()
        self.tabs.addTab(self._build_book_tab(), "Состав и назначения книги")
        self.tabs.addTab(self._build_dbf_picker_tab(), "Подбор людей из DBF")
        return self.tabs

    def _build_book_tab(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(10)

        meta = QFrame()
        meta.setObjectName("card")
        meta_outer = QVBoxLayout(meta)
        meta_outer.setContentsMargins(14, 10, 14, 10)
        meta_outer.setSpacing(8)

        card_hdr = QHBoxLayout()
        card_title = QLabel("Карточка книги")
        card_title.setObjectName("sectionTitle")
        self.card_summary_lbl = QLabel("")
        self.card_summary_lbl.setObjectName("mutedLabel")
        self.btn_toggle_card = QPushButton("▾ Свернуть")
        self.btn_toggle_card.setProperty("role", "link")
        self.btn_toggle_card.clicked.connect(lambda: self.toggle_book_card())
        card_hdr.addWidget(card_title)
        card_hdr.addWidget(self.card_summary_lbl, stretch=1)
        card_hdr.addWidget(self.btn_toggle_card)
        meta_outer.addLayout(card_hdr)

        self.book_card_body = QWidget()
        form = QGridLayout(self.book_card_body)
        form.setContentsMargins(0, 2, 0, 0)
        form.setHorizontalSpacing(12)
        form.setVerticalSpacing(8)
        meta_outer.addWidget(self.book_card_body)
        self.p_name_edit = QLineEdit()
        self.p_kind_combo = QComboBox()
        for k in BOOK_KINDS:
            self.p_kind_combo.addItem(BOOK_KIND_TITLES[k], k)
        self.p_path_edit = QLineEdit()
        self.btn_pick_path = QPushButton("…")
        self.btn_pick_path.setProperty("role", "compact")
        self.btn_pick_path.setFixedWidth(36)
        self.btn_pick_path.setToolTip("Выбрать путь сохранения файла .xlsx")
        self.btn_pick_path.clicked.connect(self._pick_output_path_dialog)
        self.p_dept_edit = TextComboBox(placeholder="Название подразделения в шапке")
        self.p_no_edit = CodeComboBox(empty_label="— не задан —", editable=True)
        self.p_no_edit.currentIndexChanged.connect(self._on_book_no_changed)
        self.p_no_edit.editTextChanged.connect(self._on_book_no_changed)
        self.p_uch_edit = CodeComboBox(empty_label="— все участки —", editable=True)
        self.p_uch_edit.currentIndexChanged.connect(self._on_book_uch_changed)
        self.p_uch_edit.editTextChanged.connect(self._on_book_uch_changed)
        self.p_master_edit = TextComboBox(placeholder="Должность И.О.Фамилия")
        self.p_head_title_edit = TextComboBox(placeholder=DEFAULT_HEAD_TITLE)
        self.p_head_edit = TextComboBox(placeholder="И.О.Фамилия")
        self.p_author_edit = TextComboBox(placeholder="И.О.Фамилия")
        self.p_extra_signers_edit = QLineEdit()
        self.p_extra_signers_edit.setPlaceholderText("Должность: И.О.Фамилия; …")
        self.btn_pick_signers = QPushButton("Настроить…")
        self.btn_pick_signers.clicked.connect(self._pick_extra_signers_dialog)
        self.p_extra_edit = QLineEdit()
        self.p_extra_edit.setPlaceholderText("через запятую, напр.: ОЖ, 2")
        self.btn_pick_extra = QPushButton("Выбрать…")
        self.btn_pick_extra.clicked.connect(self._pick_extra_graphs_dialog)
        self.p_ozh_chk = QCheckBox("Включить встроенный график «ОЖ»")
        self.p_ozh_chk.setChecked(True)
        self.p_ozh_chk.toggled.connect(self._repopulate_member_combos)

        form.addWidget(QLabel("Название:"), 0, 0)
        form.addWidget(self.p_name_edit, 0, 1)
        form.addWidget(QLabel("Шаблон:"), 0, 2)
        form.addWidget(self.p_kind_combo, 0, 3)

        form.addWidget(QLabel("Относит. путь (.xlsx):"), 1, 0)
        path_row = QHBoxLayout()
        path_row.addWidget(self.p_path_edit, stretch=1)
        path_row.addWidget(self.btn_pick_path)
        form.addLayout(path_row, 1, 1)
        form.addWidget(QLabel("Подразделение (шапка):"), 1, 2)
        form.addWidget(self.p_dept_edit, 1, 3)

        form.addWidget(QLabel("Цех (NO):"), 2, 0)
        no_uch = QHBoxLayout()
        no_uch.addWidget(self.p_no_edit, stretch=1)
        no_uch.addWidget(QLabel("Участок (UCH):"))
        no_uch.addWidget(self.p_uch_edit, stretch=1)
        form.addLayout(no_uch, 2, 1)
        form.addWidget(QLabel("Мастер / нач. (Вед):"), 2, 2)
        form.addWidget(self.p_master_edit, 2, 3)

        form.addWidget(QLabel("Руководитель:"), 3, 0)
        head_row = QHBoxLayout()
        head_row.addWidget(self.p_head_title_edit, stretch=1)
        head_row.addWidget(self.p_head_edit, stretch=1)
        form.addLayout(head_row, 3, 1)
        form.addWidget(QLabel("Составил (Таб/Вед):"), 3, 2)
        form.addWidget(self.p_author_edit, 3, 3)

        form.addWidget(QLabel("Доп. подписи (Таб):"), 4, 0)
        signers_row = QHBoxLayout()
        signers_row.addWidget(self.p_extra_signers_edit, stretch=1)
        signers_row.addWidget(self.btn_pick_signers)
        form.addLayout(signers_row, 4, 1)
        form.addWidget(QLabel("Доп. графики в книге:"), 4, 2)
        extra_row = QHBoxLayout()
        extra_row.addWidget(self.p_extra_edit, stretch=1)
        extra_row.addWidget(self.btn_pick_extra)
        form.addLayout(extra_row, 4, 3)
        form.addWidget(self.p_ozh_chk, 5, 2, 1, 2)
        layout.addWidget(meta)

        self.members_table = QTableWidget(0, 9)
        self.members_table.setHorizontalHeaderLabels(
            [
                "ТН",
                "ФИО",
                "Цех/Уч.",
                "Должность",
                "Разряд/класс",
                "PR_DN",
                "График / бригада",
                "Ч/дн",
                "Статус",
            ]
        )
        self.members_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.members_table.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.members_table.setAlternatingRowColors(True)
        self.members_table.setShowGrid(False)
        self.members_table.verticalHeader().setVisible(False)
        self.members_table.verticalHeader().setDefaultSectionSize(34)
        hdr = self.members_table.horizontalHeader()
        hdr.setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        hdr.setSectionResizeMode(6, QHeaderView.ResizeMode.Interactive)
        self.members_table.setColumnWidth(6, 210)
        layout.addWidget(self.members_table, stretch=1)

        actions_card = QFrame()
        actions_card.setObjectName("card")
        actions = QHBoxLayout(actions_card)
        actions.setContentsMargins(12, 8, 12, 8)
        actions.setSpacing(8)
        self.bulk_graph_combo = QComboBox()
        self.bulk_graph_combo.setMinimumWidth(190)
        self.btn_assign_selected = QPushButton("Назначить выделенным")
        self.btn_assign_selected.clicked.connect(self.assign_graph_to_selected)
        self.btn_move_up = QPushButton("▲")
        self.btn_move_up.setProperty("role", "compact")
        self.btn_move_up.setToolTip("Переместить строку выше")
        self.btn_move_up.clicked.connect(lambda: self._move_selected(-1))
        self.btn_move_down = QPushButton("▼")
        self.btn_move_down.setProperty("role", "compact")
        self.btn_move_down.setToolTip("Переместить строку ниже")
        self.btn_move_down.clicked.connect(lambda: self._move_selected(1))
        self.btn_remove_members = QPushButton("Удалить")
        self.btn_remove_members.setProperty("role", "danger")
        self.btn_remove_members.clicked.connect(self.remove_selected_members)
        self.members_summary_lbl = QLabel("Людей в книге: 0 • Назначено графиков: 0/0")
        self.members_summary_lbl.setObjectName("summaryPill")
        self.btn_save_profile = QPushButton("Сохранить профиль")
        self.btn_save_profile.setProperty("role", "primary")
        self.btn_save_profile.clicked.connect(self.save_current_profile)

        for w in (
            QLabel("Массовое назначение:"),
            self.bulk_graph_combo,
            self.btn_assign_selected,
            self.btn_move_up,
            self.btn_move_down,
            self.btn_remove_members,
        ):
            actions.addWidget(w)
        actions.addStretch(1)
        actions.addWidget(self.members_summary_lbl)
        actions.addWidget(self.btn_save_profile)
        layout.addWidget(actions_card)
        return page

    def _build_dbf_picker_tab(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(10)

        flt_card = QFrame()
        flt_card.setObjectName("card")
        flt = QHBoxLayout(flt_card)
        flt.setContentsMargins(12, 8, 12, 8)
        flt.setSpacing(8)
        self.dbf_no_combo = QComboBox()
        self.dbf_no_combo.setMinimumWidth(180)
        self.dbf_no_combo.setSizeAdjustPolicy(
            QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon
        )
        self.dbf_no_combo.setMinimumContentsLength(12)
        self.dbf_no_combo.currentIndexChanged.connect(self._on_dbf_no_changed)
        self.dbf_uch_edit = CodeComboBox(empty_label="Все участки", editable=False)
        self.dbf_uch_edit.setMinimumWidth(160)
        self.dbf_uch_edit.currentIndexChanged.connect(self._refresh_dbf_table)
        self.dbf_cat_combo = QComboBox()
        self.dbf_cat_combo.addItem("Все категории", "")
        self.dbf_cat_combo.addItem("Руководители (Р)", "Р")
        self.dbf_cat_combo.addItem("Специалисты / служащие (С)", "С")
        self.dbf_cat_combo.addItem("Рабочие", "РАБ")
        self.dbf_cat_combo.currentIndexChanged.connect(self._refresh_dbf_table)
        self.dbf_search_edit = QLineEdit()
        self.dbf_search_edit.setPlaceholderText("Поиск по ТН, ФИО или должности…")
        self.dbf_search_edit.setClearButtonEnabled(True)
        self.dbf_search_edit.textChanged.connect(self._refresh_dbf_table)
        self.dbf_hide_contracts_chk = QCheckBox("Скрывать ГПХ (NO=40)")
        self.dbf_hide_contracts_chk.setChecked(True)
        self.dbf_hide_contracts_chk.toggled.connect(self._refresh_dbf_table)
        self.dbf_active_only_chk = QCheckBox("Работавшие в выбранном году")
        self.dbf_active_only_chk.setChecked(True)
        self.dbf_active_only_chk.toggled.connect(self._refresh_dbf_table)

        for w in (
            QLabel("Цех:"),
            self.dbf_no_combo,
            QLabel("Участок:"),
            self.dbf_uch_edit,
            self.dbf_cat_combo,
            self.dbf_search_edit,
            self.dbf_hide_contracts_chk,
            self.dbf_active_only_chk,
        ):
            flt.addWidget(w)
        layout.addWidget(flt_card)

        self.dbf_table = QTableWidget(0, 8)
        self.dbf_table.setHorizontalHeaderLabels(
            ["Выбор", "ТН", "ФИО", "Цех", "Уч.", "Кат.", "Должность", "PR_DN"]
        )
        self.dbf_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.dbf_table.setAlternatingRowColors(True)
        self.dbf_table.setShowGrid(False)
        self.dbf_table.verticalHeader().setVisible(False)
        self.dbf_table.verticalHeader().setDefaultSectionSize(32)
        hdr = self.dbf_table.horizontalHeader()
        hdr.setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        layout.addWidget(self.dbf_table, stretch=1)

        bottom_card = QFrame()
        bottom_card.setObjectName("card")
        bottom = QHBoxLayout(bottom_card)
        bottom.setContentsMargins(12, 8, 12, 8)
        bottom.setSpacing(8)
        btn_check_all = QPushButton("Отметить всех видимых")
        btn_check_all.clicked.connect(lambda: self._set_dbf_checks(True))
        btn_uncheck_all = QPushButton("Снять отметки")
        btn_uncheck_all.clicked.connect(lambda: self._set_dbf_checks(False))
        self.btn_add_checked = QPushButton("Добавить отмеченных в книгу")
        self.btn_add_checked.setProperty("role", "primary")
        self.btn_add_checked.clicked.connect(self.add_checked_from_dbf)
        bottom.addWidget(btn_check_all)
        bottom.addWidget(btn_uncheck_all)
        bottom.addStretch(1)
        bottom.addWidget(self.btn_add_checked)
        layout.addWidget(bottom_card)
        return page

    # ------------------------------------------------------------------ настройки и загрузка источников

    def _apply_settings(self, settings: AppSettings) -> None:
        self.dbf_edit.setText(settings.dbf_dir)
        self.graphs_edit.setText("; ".join(settings.graph_dirs))
        self.output_root_edit.setText(settings.output_root or str(self.store.base_dir))
        self.year_spin.blockSignals(True)
        self.year_spin.setValue(settings.year)
        self.year_spin.blockSignals(False)
        self.month_spin.setValue(settings.month)
        self.apply_theme(settings.theme, persist=False)
        needs_paths = not (settings.dbf_dir and settings.graph_dirs)
        self._set_sources_visible(needs_paths)

    def _save_current_settings(self) -> None:
        graph_dirs = tuple(p.strip() for p in self.graphs_edit.text().split(";") if p.strip())
        self.store.save_settings(
            AppSettings(
                dbf_dir=self.dbf_edit.text().strip(),
                graph_dirs=graph_dirs,
                output_root=self.output_root_edit.text().strip(),
                year=self.year_spin.value(),
                month=self.month_spin.value(),
                theme=self._theme,
            )
        )

    def _choose_db_file(self) -> None:
        path, _ = QFileDialog.getSaveFileName(
            self,
            "Открыть или создать базу данных tabeli.db",
            str(self.store.db_path),
            "SQLite DB (*.db);;Все файлы (*)",
            options=QFileDialog.Option.DontConfirmOverwrite,
        )
        if path:
            self.store = ProfileStore(path)
            self.db_edit.setText(str(self.store.db_path))
            self._apply_settings(self.store.load_settings())
            self.refresh_profile_list()

    def _browse_dir(self, target: QLineEdit, caption: str) -> None:
        chosen = QFileDialog.getExistingDirectory(self, caption, target.text() or str(self.store.base_dir))
        if chosen:
            target.setText(chosen)

    def _add_graph_dir(self) -> None:
        chosen = QFileDialog.getExistingDirectory(
            self, "Добавить папку с xlsx-графиками", str(self.store.base_dir)
        )
        if chosen:
            parts = [p.strip() for p in self.graphs_edit.text().split(";") if p.strip()]
            if chosen not in parts:
                parts.append(chosen)
            self.graphs_edit.setText("; ".join(parts))

    def _on_year_changed(self) -> None:
        self.refresh_profile_list()

    def _current_graph_dirs(self) -> list[str]:
        return [p.strip() for p in self.graphs_edit.text().split(";") if p.strip()]

    def load_sources(self) -> bool:
        """Загрузить DBF и xlsx-графики для выбранного года."""
        dbf_dir = self.dbf_edit.text().strip()
        graph_dirs = self._current_graph_dirs()
        year = self.year_spin.value()
        if not dbf_dir or not Path(dbf_dir).is_dir():
            QMessageBox.warning(self, "Нет папки DBF", "Укажите существующую папку с DBF-файлами.")
            return False
        if not graph_dirs:
            QMessageBox.warning(self, "Нет графиков", "Укажите хотя бы одну папку с xlsx-графиками.")
            return False

        try:
            self.people = read_people(dbf_dir)
            self.people_by_tn = {p.tn: p for p in self.people}
            self.positions = read_positions(dbf_dir)
            self.departments = read_departments(dbf_dir)
            self.norms = read_norms(dbf_dir, year)
            self.graphs = load_graphs(graph_dirs, year=year)
            self._rebuild_suggestions()
        except Exception as exc:
            QMessageBox.critical(self, "Ошибка загрузки данных", str(exc))
            return False

        self._save_current_settings()
        self._populate_dbf_no_filter()
        self._refresh_dbf_table()
        self._repopulate_member_combos()
        self._populate_book_card_combos()
        self.data_status_lbl.setText(
            f"DBF: {len(self.people)} чел. • Графиков: {len(self.graphs)} ({len(self.entries)})"
        )
        self._set_sources_visible(False)
        return True

    def _active_entries(self) -> list[LabelEntry]:
        with_ozh = self.p_ozh_chk.isChecked() if hasattr(self, "p_ozh_chk") else True
        used = effective_graphs(self.graphs, year=self.year_spin.value(), with_ozh=with_ozh)
        return graph_label_table(used)

    def _rebuild_suggestions(self) -> None:
        year = self.year_spin.value()
        used = effective_graphs(self.graphs, year=year, with_ozh=True)
        self.entries = graph_label_table(used)
        self.suggestions = suggest_all(self.norms, used)

    # ------------------------------------------------------------------ список профилей

    def refresh_profile_list(self, select_id: int | None = None) -> None:
        self._profiles = self.store.list_profiles(self.year_spin.value())
        self._filter_profile_list(select_id=select_id)
        if not self._loading_form:
            self._populate_book_card_combos()

    def _set_kind_filter(self, kind_key: str) -> None:
        self._kind_filter = kind_key
        for btn, key in (
            (self.filter_all_btn, ""),
            (self.filter_tab_btn, "tab"),
            (self.filter_ved_btn, "ved"),
        ):
            was = btn.blockSignals(True)
            btn.setChecked(key == kind_key)
            btn.blockSignals(was)
        self._filter_profile_list()

    def _filter_profile_list(self, _text: str = "", *, select_id: int | None = None) -> None:
        tab_cnt = sum(1 for p in self._profiles if p.kind == BOOK_TAB)
        ved_cnt = len(self._profiles) - tab_cnt
        self.filter_all_btn.setText(f"Все ({len(self._profiles)})")
        self.filter_tab_btn.setText(f"Табели ({tab_cnt})")
        self.filter_ved_btn.setText(f"Ведомости ({ved_cnt})")

        needle = self.profile_search_edit.text().strip().lower()
        target_id = select_id if select_id is not None else (
            self._current_profile.profile_id if self._current_profile else None
        )
        self.profile_list.blockSignals(True)
        self.profile_list.clear()
        chosen_row = -1
        for prof in self._profiles:
            if self._kind_filter == "tab" and prof.kind != BOOK_TAB:
                continue
            if self._kind_filter == "ved" and prof.kind == BOOK_TAB:
                continue
            hay = f"{prof.name} {prof.output_path} {prof.department}".lower()
            if needle and needle not in hay:
                continue
            badge = "ТАБ" if prof.kind == BOOK_TAB else "ВЕД"
            item = QListWidgetItem(
                f"[{badge}]  {prof.name}\n{len(prof.members)} чел. • {prof.output_path}"
            )
            item.setData(Qt.ItemDataRole.UserRole, prof.profile_id)
            self.profile_list.addItem(item)
            if target_id is not None and prof.profile_id == target_id:
                chosen_row = self.profile_list.count() - 1
        self.profile_list.blockSignals(False)
        if chosen_row >= 0:
            self.profile_list.setCurrentRow(chosen_row)
        elif self.profile_list.count() > 0:
            self.profile_list.setCurrentRow(0)
        else:
            self._load_profile_into_form(None)

    def _on_profile_selected(self, row: int) -> None:
        if row < 0:
            self._load_profile_into_form(None)
            return
        pid = self.profile_list.item(row).data(Qt.ItemDataRole.UserRole)
        prof = self.store.get_profile(int(pid))
        self._load_profile_into_form(prof)

    def _load_profile_into_form(self, prof: BookProfile | None) -> None:
        self._current_profile = prof
        self._loading_form = True
        try:
            if prof is None:
                for edit in (
                    self.p_name_edit,
                    self.p_path_edit,
                    self.p_dept_edit,
                    self.p_no_edit,
                    self.p_uch_edit,
                    self.p_master_edit,
                    self.p_head_title_edit,
                    self.p_head_edit,
                    self.p_author_edit,
                    self.p_extra_signers_edit,
                    self.p_extra_edit,
                ):
                    edit.clear()
                self._last_auto_dept = ""
                self.card_summary_lbl.setText("Книга не выбрана")
                self._populate_book_card_combos()
                self.members_table.setRowCount(0)
                self._update_members_summary()
                return

            self.p_name_edit.setText(prof.name)
            idx = self.p_kind_combo.findData(prof.kind)
            self.p_kind_combo.setCurrentIndex(max(idx, 0))
            self.p_path_edit.setText(prof.output_path)
            self.p_extra_signers_edit.setText(_format_extra_signers(prof.extra_signers))
            self.p_extra_edit.setText(", ".join(prof.extra_graphs))
            self.p_ozh_chk.setChecked(prof.with_ozh)

            self.p_no_edit.set_options(self._department_options(), preserve_value=prof.no_filter)
            self.p_uch_edit.set_options(
                self._section_options(self.p_no_edit.text().strip()),
                preserve_value=prof.uch_filter,
            )
            self._sync_book_card_suggestions(update_dept=False)
            self.p_dept_edit.setText(prof.department)
            self.p_master_edit.setText(prof.master_line)
            self.p_head_title_edit.setText(prof.head_title)
            self.p_head_edit.setText(prof.head_name)
            self.p_author_edit.setText(prof.author_name)
            self._last_auto_dept = self._auto_department_title(
                prof.no_filter.strip(), prof.uch_filter.strip()
            )
            sub_info = prof.department or prof.output_path
            self.card_summary_lbl.setText(f"{prof.name} • {sub_info}" if sub_info else prof.name)
            self._render_members_table(prof.members)
        finally:
            self._loading_form = False

    def _department_options(self) -> list[tuple[str, str]]:
        nos = sorted({p.no for p in self.people if p.no} | {no for no, _ in self.departments if no})
        out: list[tuple[str, str]] = []
        for no in nos:
            title = (
                self.departments.get((no, ""))
                or self.departments.get((no, "00"))
                or f"цех {no}"
            )
            out.append((no, title))
        return out

    def _section_options(self, no_filter: str) -> list[tuple[str, str]]:
        no_flt = no_filter.strip()
        uchs: set[str] = set()
        for p in self.people:
            if p.uch and (not no_flt or p.no == no_flt):
                uchs.add(p.uch)
        for no, uch in self.departments:
            if uch and uch != "00" and (not no_flt or no == no_flt):
                uchs.add(uch)
        out: list[tuple[str, str]] = []
        for uch in sorted(uchs):
            if no_flt:
                title = self.departments.get((no_flt, uch), "")
            else:
                title = next(
                    (
                        self.departments[(n, u)]
                        for (n, u) in sorted(self.departments)
                        if u == uch and self.departments[(n, u)]
                    ),
                    "",
                )
            out.append((uch, title))
        return out

    def _auto_department_title(self, no: str, uch: str) -> str:
        if not no or not self.departments:
            return ""
        return department_title(dict(self.departments), no, uch or None)

    def _populate_book_card_combos(self) -> None:
        self.p_no_edit.set_options(self._department_options())
        self.p_uch_edit.set_options(self._section_options(self.p_no_edit.text().strip()))
        self._sync_book_card_suggestions(update_dept=False)

    def _sync_book_card_suggestions(self, *, update_dept: bool) -> None:
        no = self.p_no_edit.text().strip()
        uch = self.p_uch_edit.text().strip()

        dept_items: list[str] = []
        auto_title = self._auto_department_title(no, uch)
        if auto_title:
            dept_items.append(auto_title)
        for (d_no, _d_uch), title in sorted(self.departments.items()):
            if title and (not no or d_no == no):
                dept_items.append(title)
        for (_, _), title in sorted(self.departments.items()):
            if title:
                dept_items.append(title)
        for prof in self._profiles:
            if prof.department:
                dept_items.append(prof.department)
        dept_items.append("Выбранный список работников")

        if update_dept:
            cur_dept = self.p_dept_edit.text().strip()
            target_dept = auto_title if (not cur_dept or cur_dept == self._last_auto_dept) else cur_dept
            self.p_dept_edit.set_options(dept_items, preserve_text=target_dept)
            self._last_auto_dept = auto_title
        else:
            self.p_dept_edit.set_options(dept_items)

        # Подсказки руководителей, должностей в подписи, мастеров и составителей
        head_title_items = [p.head_title for p in self._profiles if p.head_title]
        head_title_items.extend(_DEFAULT_HEAD_TITLES)
        head_items = [p.head_name for p in self._profiles if p.head_name]
        master_items = [p.master_line for p in self._profiles if p.master_line]
        author_items = [p.author_name for p in self._profiles if p.author_name]

        pos_map = self.positions
        active_people = [p for p in self.people if p.dismissed is None and p.no != CONTRACT_DEPARTMENT]
        if no:
            primary = [p for p in active_people if p.no == no and (not uch or p.uch == uch)]
            secondary = [p for p in active_people if p.no == no and p not in primary]
            pool = primary + secondary
        else:
            pool = active_people
        sorted_pool = sorted(
            pool,
            key=lambda p: person_sort_key(
                p, pos_map.get(p.position_code, "") if p.position_code else ""
            ),
        )
        for p in sorted_pool:
            pos_name = pos_map.get(p.position_code, "") if p.position_code else ""
            short = _short_fio(p.fio)
            if is_leader_person(p, pos_name) or p.category == "С":
                head_items.append(short)
                author_items.append(short)
            if is_leader_person(p, pos_name):
                if pos_name:
                    head_title_items.append(pos_name)
                master_items.append(f"{pos_name} {short}".strip() if pos_name else short)
                master_items.append(short)

        self.p_head_title_edit.set_options(head_title_items)
        self.p_head_edit.set_options(head_items)
        self.p_master_edit.set_options(master_items)
        self.p_author_edit.set_options(author_items)

    def _on_book_no_changed(self) -> None:
        if self._loading_form or self._syncing_card:
            return
        self._syncing_card = True
        try:
            self.p_uch_edit.set_options(self._section_options(self.p_no_edit.text().strip()))
            self._sync_book_card_suggestions(update_dept=True)
            self._refresh_member_statuses()
        finally:
            self._syncing_card = False

    def _on_book_uch_changed(self) -> None:
        if self._loading_form or self._syncing_card:
            return
        self._syncing_card = True
        try:
            self._sync_book_card_suggestions(update_dept=True)
            self._refresh_member_statuses()
        finally:
            self._syncing_card = False

    def _style_member_row(self, row_idx: int, status_text: str, status_key: str) -> None:
        bg_color, fg_color = status_colors(self._theme)[status_key]
        st_item = self.members_table.item(row_idx, 8)
        if st_item is not None:
            st_item.setText(status_text)
        for c_idx in (0, 1, 2, 3, 4, 5, 7, 8):
            cell = self.members_table.item(row_idx, c_idx)
            if cell is not None:
                cell.setBackground(bg_color)
                cell.setForeground(fg_color)

    def _update_members_summary(self) -> None:
        total = self.members_table.rowCount()
        assigned = 0
        for r in range(total):
            combo = self.members_table.cellWidget(r, 6)
            if isinstance(combo, QComboBox) and str(combo.currentData() or ""):
                assigned += 1
        self.members_summary_lbl.setText(f"Людей в книге: {total} • Назначено графиков: {assigned}/{total}")

    def _on_row_graph_changed(self) -> None:
        self._refresh_member_statuses()
        self._update_members_summary()

    def _refresh_member_statuses(self) -> None:
        if self.members_table.rowCount() == 0:
            return
        year = self.year_spin.value()
        entries = self._active_entries()
        assignments = self.store.get_assignments(year)
        no_flt = self.p_no_edit.text().strip()
        uch_flt = self.p_uch_edit.text().strip()
        for r in range(self.members_table.rowCount()):
            tn_item = self.members_table.item(r, 0)
            if tn_item is None:
                continue
            orig: ProfileMember = tn_item.data(Qt.ItemDataRole.UserRole)
            combo = self.members_table.cellWidget(r, 6)
            lbl = str(combo.currentData() or "") if isinstance(combo, QComboBox) else orig.graph_label
            probe = ProfileMember(tn=orig.tn, graph_label=lbl)
            person = self.people_by_tn.get(orig.tn)
            _, sched_status = resolve_member_schedule(
                probe, person, assignments, self.suggestions, entries
            )
            status_text, status_key = self._status_appearance(person, sched_status, no_flt, uch_flt)
            self._style_member_row(r, status_text, status_key)

    def _pick_output_path_dialog(self) -> None:
        base_dir = Path(self.output_root_edit.text().strip() or self.store.base_dir)
        fallback_name = self.p_name_edit.text().strip() or "book"
        if not fallback_name.lower().endswith(".xlsx"):
            fallback_name = f"{fallback_name}.xlsx"
        current_rel = self.p_path_edit.text().strip() or fallback_name
        start_path = from_portable_path(current_rel, base_dir)
        chosen, _ = QFileDialog.getSaveFileName(
            self,
            "Куда сохранять книгу .xlsx",
            str(start_path),
            "Excel (*.xlsx)",
            options=QFileDialog.Option.DontConfirmOverwrite,
        )
        if chosen:
            self.p_path_edit.setText(to_portable_path(chosen, base_dir))

    def _repopulate_member_combos(self) -> None:
        if self._loading_form:
            return
        labels = [e.label for e in self._active_entries()]
        self.bulk_graph_combo.clear()
        self.bulk_graph_combo.addItem("(не выбран)", "")
        for lbl in labels:
            self.bulk_graph_combo.addItem(lbl, lbl)
        if self._current_profile is not None:
            current_members = self._collect_members_from_table()
            self._render_members_table(current_members)

    def _render_members_table(self, members: tuple[ProfileMember, ...] | list[ProfileMember]) -> None:
        year = self.year_spin.value()
        entries = self._active_entries()
        labels = [e.label for e in entries]
        assignments = self.store.get_assignments(year)
        no_flt = self.p_no_edit.text().strip()
        uch_flt = self.p_uch_edit.text().strip()

        self.members_table.setRowCount(len(members))
        for row_idx, m in enumerate(members):
            person = self.people_by_tn.get(m.tn)
            fio = person.fio if person else "(нет в DBF)"
            ceh = f"{person.no}/{person.uch}" if person else "—"
            pos = (
                self.positions.get(person.position_code, "")
                if (person and person.position_code)
                else ""
            )
            grade_val = m.grade_override or (str(person.grade) if (person and person.grade) else "")
            pr_dn = person.schedule_code if person else ""

            resolved_lbl, sched_status = resolve_member_schedule(
                m, person, assignments, self.suggestions, entries
            )
            chosen_lbl = m.graph_label or resolved_lbl

            status_text, status_key = self._status_appearance(person, sched_status, no_flt, uch_flt)

            ro_items = [
                QTableWidgetItem(str(m.tn)),
                QTableWidgetItem(fio),
                QTableWidgetItem(ceh),
                QTableWidgetItem(pos),
                QTableWidgetItem(grade_val),
                QTableWidgetItem(pr_dn),
            ]
            for c_idx, item in enumerate(ro_items):
                if c_idx != 4:  # Разряд/класс можно править вручную
                    item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
                self.members_table.setItem(row_idx, c_idx, item)
            self.members_table.item(row_idx, 0).setData(Qt.ItemDataRole.UserRole, m)

            combo = QComboBox()
            combo.addItem("(не выбран)", "")
            for lbl in labels:
                combo.addItem(lbl, lbl)
            if chosen_lbl:
                if combo.findData(chosen_lbl) < 0:
                    combo.addItem(chosen_lbl, chosen_lbl)
                combo.setCurrentIndex(combo.findData(chosen_lbl))
            combo.currentIndexChanged.connect(self._on_row_graph_changed)
            self.members_table.setCellWidget(row_idx, 6, combo)

            hpd_item = QTableWidgetItem(f"{m.hours_per_day:g}")
            self.members_table.setItem(row_idx, 7, hpd_item)

            st_item = QTableWidgetItem(status_text)
            st_item.setFlags(st_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.members_table.setItem(row_idx, 8, st_item)
            self._style_member_row(row_idx, status_text, status_key)

        self._update_members_summary()

    @staticmethod
    def _status_appearance(
        person: Person | None, sched_status: str, no_flt: str, uch_flt: str
    ) -> tuple[str, str]:
        if person is not None and person.dismissed is not None:
            return f"Уволен ({person.dismissed})", "alert"
        if person is not None and no_flt and (
            person.no != no_flt or (uch_flt and person.uch != uch_flt)
        ):
            return f"Переведён ({person.no}/{person.uch})", "alert"
        if sched_status == "assigned":
            return "Назначен", "ok"
        if sched_status == "unique":
            return "Авто (точно)", "ok"
        if sched_status == "probable":
            return "Подсказка (вероятно)", "warn"
        return "График не выбран", "warn"

    def _collect_members_from_table(self) -> list[ProfileMember]:
        out: list[ProfileMember] = []
        for r in range(self.members_table.rowCount()):
            tn_item = self.members_table.item(r, 0)
            if tn_item is None:
                continue
            orig: ProfileMember = tn_item.data(Qt.ItemDataRole.UserRole)
            tn = int(tn_item.text())
            person = self.people_by_tn.get(tn)
            grade_text = self.members_table.item(r, 4).text().strip()
            dbf_grade = str(person.grade) if (person and person.grade) else ""
            grade_override = grade_text if grade_text != dbf_grade else ""

            combo = self.members_table.cellWidget(r, 6)
            lbl = str(combo.currentData() or "") if isinstance(combo, QComboBox) else ""

            hpd_text = self.members_table.item(r, 7).text().strip().replace(",", ".")
            try:
                hpd = float(hpd_text)
                if not (0 < hpd <= 24):
                    hpd = 8.0
            except ValueError:
                hpd = 8.0

            out.append(
                ProfileMember(
                    tn=tn,
                    position_order=len(out),
                    graph_label=lbl,
                    hours_per_day=hpd,
                    grade_override=grade_override,
                    work_description=orig.work_description if orig else "",
                    tariff=orig.tariff if orig else None,
                )
            )
        return out

    # ------------------------------------------------------------------ действия над профилем книги

    def new_profile(self) -> None:
        year = self.year_spin.value()
        title, ok = QInputDialog.getText(self, "Новая книга", "Название книги (например: 26Табель 7):")
        if not ok or not title.strip():
            return
        name = title.strip()
        filename = name if name.lower().endswith(".xlsx") else f"{name}.xlsx"
        prof = BookProfile(
            year=year,
            name=name.removesuffix(".xlsx"),
            kind=BOOK_TAB,
            output_path=filename,
            with_ozh=True,
        )
        saved = self.store.upsert_profile(prof)
        self.refresh_profile_list(select_id=saved.profile_id)

    def _pick_extra_signers_dialog(self) -> None:
        current = list(_parse_extra_signers(self.p_extra_signers_edit.text()))
        role_hints = [
            self.p_head_title_edit.itemText(i) for i in range(self.p_head_title_edit.count())
        ]
        name_hints = [self.p_head_edit.itemText(i) for i in range(self.p_head_edit.count())]

        dlg = QDialog(self)
        dlg.setWindowTitle("Дополнительные строки подписей в табеле")
        dlg.resize(580, 320)
        vbox = QVBoxLayout(dlg)
        vbox.addWidget(
            QLabel("Добавьте согласующих или заместителей (порядок как в печатной форме):")
        )

        tbl = QTableWidget(0, 2)
        tbl.setHorizontalHeaderLabels(["Должность", "И.О.Фамилия"])
        hdr = tbl.horizontalHeader()
        hdr.setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        vbox.addWidget(tbl, stretch=1)

        def _append_row(role: str = "", name: str = "") -> None:
            r = tbl.rowCount()
            tbl.insertRow(r)
            rc = TextComboBox(placeholder="Например: Заместитель начальника…")
            rc.set_options(role_hints, preserve_text=role)
            nc = TextComboBox(placeholder="И.О.Фамилия")
            nc.set_options(name_hints, preserve_text=name)
            tbl.setCellWidget(r, 0, rc)
            tbl.setCellWidget(r, 1, nc)

        for role, name in current:
            _append_row(role, name)

        row_btns = QHBoxLayout()
        btn_add = QPushButton("+ Добавить подпись")
        btn_add.clicked.connect(lambda: _append_row())
        btn_del = QPushButton("Удалить выбранную")
        btn_del.clicked.connect(
            lambda: tbl.removeRow(tbl.currentRow()) if tbl.currentRow() >= 0 else None
        )
        row_btns.addWidget(btn_add)
        row_btns.addWidget(btn_del)
        row_btns.addStretch(1)
        vbox.addLayout(row_btns)

        btns = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        vbox.addWidget(btns)

        if dlg.exec() == QDialog.DialogCode.Accepted:
            collected: list[tuple[str, str]] = []
            for r in range(tbl.rowCount()):
                rw = tbl.cellWidget(r, 0)
                nw = tbl.cellWidget(r, 1)
                role = rw.text().strip() if isinstance(rw, TextComboBox) else ""
                name = nw.text().strip() if isinstance(nw, TextComboBox) else ""
                if role or name:
                    collected.append((role, name))
            self.p_extra_signers_edit.setText(_format_extra_signers(collected))

    def _pick_extra_graphs_dialog(self) -> None:
        names: list[str] = []
        seen: set[str] = set()
        for e in self._active_entries():
            key = e.graph.name.lower()
            if key not in seen:
                seen.add(key)
                names.append(e.graph.name)
        if not names:
            QMessageBox.information(self, "Нет графиков", "Сначала загрузите DBF и графики.")
            return
        current = {x.strip().lower() for x in self.p_extra_edit.text().split(",") if x.strip()}
        dlg = QDialog(self)
        dlg.setWindowTitle("Дополнительные вкладки графиков в книге")
        dlg.resize(360, 420)
        vbox = QVBoxLayout(dlg)
        vbox.addWidget(QLabel("Отметьте графики, которые нужно включить в этот файл:"))
        lw = QListWidget()
        for name in names:
            item = QListWidgetItem(name)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(
                Qt.CheckState.Checked if name.lower() in current else Qt.CheckState.Unchecked
            )
            lw.addItem(item)
        vbox.addWidget(lw, stretch=1)
        btns = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        vbox.addWidget(btns)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            chosen = [
                lw.item(i).text()
                for i in range(lw.count())
                if lw.item(i).checkState() == Qt.CheckState.Checked
            ]
            self.p_extra_edit.setText(", ".join(chosen))

    def save_current_profile(self) -> BookProfile | None:
        name = self.p_name_edit.text().strip()
        out_path = self.p_path_edit.text().strip()
        if not name or not out_path:
            QMessageBox.warning(self, "Не заполнено", "Укажите название книги и относительный путь файла.")
            return None
        members = tuple(self._collect_members_from_table())
        extra_graphs = tuple(x.strip() for x in self.p_extra_edit.text().split(",") if x.strip())
        raw_head_title = self.p_head_title_edit.text().strip()
        head_title = "" if raw_head_title == DEFAULT_HEAD_TITLE else raw_head_title
        extra_signers = _parse_extra_signers(self.p_extra_signers_edit.text())
        prof = BookProfile(
            profile_id=self._current_profile.profile_id if self._current_profile else None,
            year=self.year_spin.value(),
            name=name,
            kind=str(self.p_kind_combo.currentData()),
            output_path=out_path,
            department=self.p_dept_edit.text().strip(),
            no_filter=self.p_no_edit.text().strip(),
            uch_filter=self.p_uch_edit.text().strip(),
            master_line=self.p_master_edit.text().strip(),
            head_title=head_title,
            head_name=self.p_head_edit.text().strip(),
            author_name=self.p_author_edit.text().strip(),
            extra_signers=extra_signers,
            with_ozh=self.p_ozh_chk.isChecked(),
            extra_graphs=extra_graphs,
            members=members,
        )
        saved = self.store.upsert_profile(prof)
        self.refresh_profile_list(select_id=saved.profile_id)
        return saved

    def delete_current_profile(self) -> None:
        if self._current_profile is None or self._current_profile.profile_id is None:
            return
        self.store.delete_profile(self._current_profile.profile_id)
        self._current_profile = None
        self.refresh_profile_list()

    def assign_graph_to_selected(self) -> None:
        lbl = str(self.bulk_graph_combo.currentData() or "")
        rows = sorted({idx.row() for idx in self.members_table.selectionModel().selectedRows()})
        if not rows:
            return
        for r in rows:
            combo = self.members_table.cellWidget(r, 6)
            if isinstance(combo, QComboBox):
                idx = combo.findData(lbl)
                if idx >= 0:
                    combo.setCurrentIndex(idx)
        # перекрасим таблицу
        self._render_members_table(self._collect_members_from_table())

    def _move_selected(self, delta: int) -> None:
        rows = sorted({idx.row() for idx in self.members_table.selectionModel().selectedRows()})
        if len(rows) != 1:
            return
        r = rows[0]
        target = r + delta
        members = self._collect_members_from_table()
        if not (0 <= target < len(members)):
            return
        members[r], members[target] = members[target], members[r]
        self._render_members_table(members)
        self.members_table.selectRow(target)

    def remove_selected_members(self) -> None:
        rows = {idx.row() for idx in self.members_table.selectionModel().selectedRows()}
        if not rows:
            return
        members = [m for idx, m in enumerate(self._collect_members_from_table()) if idx not in rows]
        self._render_members_table(members)

    # ------------------------------------------------------------------ подбор людей из DBF

    def _populate_dbf_no_filter(self) -> None:
        prev_no = str(self.dbf_no_combo.currentData() or "")
        self.dbf_no_combo.blockSignals(True)
        self.dbf_no_combo.clear()
        self.dbf_no_combo.addItem("Все цеха", "")
        for no, title in self._department_options():
            self.dbf_no_combo.addItem(f"{no} — {title}", no)
        if prev_no and self.dbf_no_combo.findData(prev_no) >= 0:
            self.dbf_no_combo.setCurrentIndex(self.dbf_no_combo.findData(prev_no))
        self.dbf_no_combo.blockSignals(False)
        self._populate_dbf_uch_filter()

    def _populate_dbf_uch_filter(self) -> None:
        no_flt = str(self.dbf_no_combo.currentData() or "")
        self.dbf_uch_edit.set_options(self._section_options(no_flt))

    def _on_dbf_no_changed(self) -> None:
        self._populate_dbf_uch_filter()
        self._refresh_dbf_table()

    def _refresh_dbf_table(self) -> None:
        if not self.people:
            self.dbf_table.setRowCount(0)
            return
        no_flt = str(self.dbf_no_combo.currentData() or "")
        uch_flt = self.dbf_uch_edit.text().strip()
        cat_flt = str(self.dbf_cat_combo.currentData() or "")
        needle = self.dbf_search_edit.text().strip().lower()
        hide_gph = self.dbf_hide_contracts_chk.isChecked()
        active_only = self.dbf_active_only_chk.isChecked()
        year = self.year_spin.value()
        start, end = date(year, 1, 1), date(year, 12, 31)

        matched: list[Person] = []
        for p in sorted(self.people, key=lambda x: x.tn):
            if hide_gph and p.no == CONTRACT_DEPARTMENT:
                continue
            if active_only and not worked_in_period(p, start, end):
                continue
            if no_flt and p.no != no_flt:
                continue
            if uch_flt and p.uch != uch_flt:
                continue
            if cat_flt == "РАБ":
                if p.category != "":
                    continue
            elif cat_flt and p.category != cat_flt:
                continue
            pos = self.positions.get(p.position_code, "") if p.position_code else ""
            if needle and needle not in f"{p.tn} {p.fio} {pos}".lower():
                continue
            matched.append(p)

        self.dbf_table.setRowCount(len(matched))
        for r, p in enumerate(matched):
            chk = QTableWidgetItem()
            chk.setFlags(chk.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            chk.setCheckState(Qt.CheckState.Unchecked)
            chk.setData(Qt.ItemDataRole.UserRole, p.tn)
            self.dbf_table.setItem(r, 0, chk)
            pos = self.positions.get(p.position_code, "") if p.position_code else ""
            for col, text in enumerate(
                (str(p.tn), p.fio, p.no, p.uch, p.category, pos, p.schedule_code), start=1
            ):
                it = QTableWidgetItem(text)
                it.setFlags(it.flags() & ~Qt.ItemFlag.ItemIsEditable)
                self.dbf_table.setItem(r, col, it)

    def _set_dbf_checks(self, checked: bool) -> None:
        state = Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
        for r in range(self.dbf_table.rowCount()):
            self.dbf_table.item(r, 0).setCheckState(state)

    def add_checked_from_dbf(self) -> None:
        if self._current_profile is None:
            self.new_profile()
            if self._current_profile is None:
                return
        members = self._collect_members_from_table()
        existing = {m.tn for m in members}
        assignments = self.store.get_assignments(self.year_spin.value())

        added = 0
        for r in range(self.dbf_table.rowCount()):
            it = self.dbf_table.item(r, 0)
            if it.checkState() != Qt.CheckState.Checked:
                continue
            tn = int(it.data(Qt.ItemDataRole.UserRole))
            if tn in existing:
                continue
            existing.add(tn)
            known_assign = assignments.get(tn)
            members.append(
                ProfileMember(
                    tn=tn,
                    position_order=len(members),
                    graph_label=known_assign.graph_label if known_assign else "",
                    hours_per_day=known_assign.hours_per_day if known_assign else 8.0,
                    grade_override=known_assign.grade_override if known_assign else "",
                )
            )
            added += 1
        if added:
            members = sort_profile_members(members, self.people_by_tn, self.positions)
            self._render_members_table(members)
            self.tabs.setCurrentIndex(0)

    # ------------------------------------------------------------------ импорт, генерация, обновление

    def import_one_dialog(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, "Импортировать готовую книгу .xlsx", self.output_root_edit.text(), "Excel (*.xlsx)"
        )
        if not path:
            return
        try:
            base = self.output_root_edit.text().strip() or self.store.base_dir
            prof = import_book_profile(
                path,
                year=self.year_spin.value(),
                graphs=self.graphs,
                base_dir=base,
                dbf_people=self.people_by_tn or None,
            )
            saved = self.store.upsert_profile(prof)
            self.refresh_profile_list(select_id=saved.profile_id)
        except Exception as exc:
            QMessageBox.critical(self, "Ошибка импорта", str(exc))

    def import_folder_dialog(self) -> None:
        folder = QFileDialog.getExistingDirectory(
            self, "Выберите папку с книгами .xlsx (импорт с подпапками)", self.output_root_edit.text()
        )
        if not folder:
            return
        try:
            dbf_dir = self.dbf_edit.text().strip() or None
            imported, skipped = import_books_folder(
                folder,
                store=self.store,
                year=self.year_spin.value(),
                graphs=self.graphs,
                dbf_folder=dbf_dir,
            )
            if not self.output_root_edit.text().strip():
                self.output_root_edit.setText(folder)
            self.refresh_profile_list()
            QMessageBox.information(
                self,
                "Пакетный импорт завершён",
                f"Импортировано профилей книг: {len(imported)}\nПропущено файлов: {len(skipped)}",
            )
        except Exception as exc:
            QMessageBox.critical(self, "Ошибка пакетного импорта", str(exc))

    def build_current_book(self) -> None:
        prof = self.save_current_profile()
        if prof is None:
            return
        if not self.people_by_tn and not self.load_sources():
            return
        out_root = Path(self.output_root_edit.text().strip() or self.store.base_dir)
        suggested = out_root / prof.output_path
        target, _ = QFileDialog.getSaveFileName(
            self, "Сохранить готовую книгу", str(suggested), "Excel (*.xlsx)"
        )
        if not target:
            return
        try:
            wb = build_book_from_profile(
                prof,
                dbf_folder=self.dbf_edit.text().strip(),
                graphs=self.graphs,
                store=self.store,
                month=self.month_spin.value(),
                people_by_tn=self.people_by_tn,
                positions=self.positions,
                departments=self.departments,
                norms=self.norms,
            )
            Path(target).parent.mkdir(parents=True, exist_ok=True)
            wb.save(target)
            self.p_path_edit.setText(to_portable_path(target, out_root))
            self.save_current_profile()
            QMessageBox.information(self, "Готово", f"Книга сохранена:\n{target}")
        except Exception as exc:
            QMessageBox.critical(self, "Ошибка сборки книги", str(exc))

    def generate_all_dialog(self) -> None:
        if not self.people_by_tn and not self.load_sources():
            return
        out_root = QFileDialog.getExistingDirectory(
            self, "Выберите папку для сохранения всех книг", self.output_root_edit.text()
        )
        if not out_root:
            return
        try:
            written = generate_all_profiles(
                self.store,
                year=self.year_spin.value(),
                output_root=out_root,
                dbf_folder=self.dbf_edit.text().strip(),
                graphs=self.graphs,
                month=self.month_spin.value(),
            )
            QMessageBox.information(
                self, "Пакетная генерация", f"Сформировано книг: {len(written)}\nПапка: {out_root}"
            )
        except Exception as exc:
            QMessageBox.critical(self, "Ошибка пакетной генерации", str(exc))

    def update_existing_book(self) -> None:
        if not self.people_by_tn and not self.load_sources():
            return
        start_dir = self.output_root_edit.text().strip() or str(self.store.base_dir)
        path, _ = QFileDialog.getOpenFileName(
            self, "Выберите существующий файл для безопасного обновления", start_dir, "Excel (*.xlsx)"
        )
        if not path:
            return
        try:
            plan = inspect_workbook_for_update(
                path,
                year=self.year_spin.value(),
                dbf_folder=self.dbf_edit.text().strip(),
                graphs=self.graphs,
                profile=self._current_profile,
                store=self.store,
                people_by_tn=self.people_by_tn,
            )
        except Exception as exc:
            QMessageBox.critical(self, "Ошибка анализа файла", str(exc))
            return

        dlg = UpdateBookDialog(plan, self.positions, self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        try:
            backup = apply_workbook_update(
                plan,
                dbf_folder=self.dbf_edit.text().strip(),
                graphs=self.graphs,
                store=self.store,
                add_tns=dlg.selected_add_tns(),
                remove_tns=dlg.selected_remove_tns(),
                sync_excel_edits=dlg.sync_edits_chk.isChecked(),
                create_backup=dlg.backup_chk.isChecked(),
            )
            self.refresh_profile_list()
            msg = f"Обновлён лист «{plan.master_sheet_name}» в файле:\n{path}"
            if backup is not None:
                msg += f"\n\nРезервная копия:\n{backup}"
            QMessageBox.information(self, "Обновление выполнено", msg)
        except Exception as exc:
            QMessageBox.critical(self, "Ошибка обновления", str(exc))

    def rollover_dialog(self) -> None:
        from_year = self.year_spin.value()
        to_year, ok = QInputDialog.getInt(
            self,
            "Перенос профилей на новый год",
            f"Перенести все профили с {from_year} года на год:",
            from_year + 1,
            2020,
            2040,
        )
        if not ok or to_year == from_year:
            return
        dbf_dir = self.dbf_edit.text().strip()
        if not dbf_dir or not Path(dbf_dir).is_dir():
            QMessageBox.warning(self, "Нет папки DBF", "Сначала выберите папку DBF.")
            return
        graph_dirs = self._current_graph_dirs()
        if not graph_dirs:
            QMessageBox.warning(self, "Нет графиков", "Сначала выберите папку с графиками нового года.")
            return
        try:
            new_graphs = load_graphs(graph_dirs, year=to_year)
            report = rollover_profiles_to_year(
                self.store,
                from_year=from_year,
                to_year=to_year,
                dbf_folder=dbf_dir,
                new_graphs=new_graphs,
            )
            self.year_spin.setValue(to_year)
            self.load_sources()
            self.refresh_profile_list()
            QMessageBox.information(
                self,
                "Перенос года завершён",
                f"Перенесено профилей: {report.profiles_copied}\n"
                f"Работников оставлено: {report.members_kept} (уволено до {to_year} г.: {report.members_dismissed})\n"
                f"Графиков сохранено: {report.schedules_kept}, автоподсказано: {report.schedules_reassigned}, "
                f"требуют выбора: {report.schedules_unassigned}",
            )
        except Exception as exc:
            QMessageBox.critical(self, "Ошибка переноса года", str(exc))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Окно генератора табелей и ведомостей ОАО «Доломит»")
    parser.add_argument("--db", default=None, help="путь к файлу базы tabeli.db")
    args, qt_args = parser.parse_known_args(argv)

    app = QApplication.instance() or QApplication([sys.argv[0], *qt_args])
    window = MainWindow(db_path=args.db)
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
