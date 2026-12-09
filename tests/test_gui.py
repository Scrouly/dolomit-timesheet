"""Headless-тесты этапа 7: главное окно PySide6 (QT_QPA_PLATFORM=offscreen)."""

from __future__ import annotations

import os

import pytest
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QApplication, QComboBox

from dbf_factory import (
    DOLGN_FIELDS,
    KALEND_FIELDS,
    LSCHET_FIELDS,
    OTDEL_FIELDS,
    person_row,
    write_dbf,
)
from tabeli.assignments import BOOK_VED_STANDARD, BookProfile, ProfileMember, build_book_from_profile
from tabeli.gui.app import MainWindow, UpdateBookDialog
from tabeli.workbook_updater import UpdatePlan
from test_suggest import YEAR_A


@pytest.fixture(scope="module")
def qapp():
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    app = QApplication.instance() or QApplication([])
    yield app


@pytest.fixture
def gui_env(tmp_path, save_graph):
    dbf = tmp_path / "dbf"
    dbf.mkdir()
    write_dbf(
        dbf / "LSCHET.DBF",
        LSCHET_FIELDS,
        [
            person_row(101, "Первый Тест", no="07", uch="01", code="41", KATEG=3),
            person_row(102, "Второй Тест", no="07", uch="30", code="90", KATEG=2),
            person_row(103, "Договор Подряда", no="40", uch="01", code="41", KATEG=3),
        ],
    )
    write_dbf(
        dbf / "OTDEL.DBF",
        OTDEL_FIELDS,
        [{"NO": "07", "UCH": "", "ONAMED": "Цех №7"}],
    )
    write_dbf(dbf / "DOLGN.DBF", DOLGN_FIELDS, [{"DSHIFR": 83, "DNAME": "Слесарь"}])
    write_dbf(
        dbf / "KALEND.DBF",
        KALEND_FIELDS,
        [{"GOD": 2026, "MES": m, "PR_DN": "41", "FOND_CH": h, "KOL_RD": 1}
         for m, h in enumerate(YEAR_A, start=1)],  # fmt: skip
    )
    gdir = tmp_path / "graphs"
    gdir.mkdir()
    save_graph(
        {m: [[h, "В"]] for m, h in enumerate(YEAR_A, start=1)},
        name="graphs/2_1.xlsx",
        title="ГРАФИК работы №2.1 на 2026 год",
    )
    # save_graph сохраняет в tmp_path / name
    return tmp_path, dbf, gdir


def test_mainwindow_load_pick_assign_and_save(qapp, gui_env):
    tmp_path, dbf, gdir = gui_env
    win = MainWindow(db_path=tmp_path / "tabeli.db")
    try:
        win.dbf_edit.setText(str(dbf))
        win.graphs_edit.setText(str(gdir))
        win.output_root_edit.setText(str(tmp_path / "out"))
        win.year_spin.setValue(2026)

        assert win.load_sources() is True
        assert len(win.people) == 3
        assert len(win.graphs) == 1
        # по умолчанию ГПХ (103, NO=40) скрыт в таблице подбора DBF
        assert win.dbf_table.rowCount() == 2

        # создаём новый профиль книги вручную через поля и вкладку DBF
        seed = win.store.upsert_profile(
            BookProfile(
                year=2026,
                name="26Ведомость цех7",
                kind=BOOK_VED_STANDARD,
                output_path="Цех 7/26Ведомость цех7.xlsx",
                department="Цех №7",
                no_filter="07",
            )
        )
        win.refresh_profile_list(select_id=seed.profile_id)

        # отмечаем всех видимых работников DBF (101 и 102) и добавляем в книгу
        win._set_dbf_checks(True)
        win.add_checked_from_dbf()
        assert win.members_table.rowCount() == 2

        # массовое назначение графика выделенным строкам
        win.members_table.selectRow(0)
        win.members_table.selectRow(1)
        idx = win.bulk_graph_combo.findData("2.1")
        assert idx > 0
        win.bulk_graph_combo.setCurrentIndex(idx)
        win.assign_graph_to_selected()

        saved = win.save_current_profile()
        assert saved is not None
        assert [(m.tn, m.graph_label) for m in saved.members] == [(101, "2.1"), (102, "2.1")]

        # книга по сохранённому профилю собирается корректно
        wb = build_book_from_profile(saved, dbf_folder=dbf, graphs=win.graphs, store=win.store)
        assert wb["Вед"]["A15"].value == 101 and wb["Вед"]["A18"].value == 102
    finally:
        win.close()


def test_update_book_dialog_defaults(qapp, tmp_path):
    plan = UpdatePlan(
        xlsx_path=tmp_path / "test.xlsx",
        master_sheet_name="Таб",
        kind="tab",
        profile=BookProfile(year=2026, name="test", kind="tab", output_path="test.xlsx"),
        excel_edits=(),
        newly_hired=(person_row_obj(201, "Новый", "07", "30"),),
        dismissed=(person_row_obj(101, "Уволенный", "07", "30"),),
        transferred=(person_row_obj(102, "Переведённый", "18", "30"),),
        preserved_sheets=("01", "02", "вр"),
    )
    dlg = UpdateBookDialog(plan, {83: "Инженер"})
    try:
        # по умолчанию новые добавляются, уволенные убираются, а переведённые НЕ удаляются молча
        assert dlg.selected_add_tns() == [201]
        assert dlg.selected_remove_tns() == [101]
        dlg.transferred_list.item(0).setCheckState(Qt.CheckState.Checked)
        assert dlg.selected_remove_tns() == [101, 102]
    finally:
        dlg.close()


def person_row_obj(tn: int, fio: str, no: str, uch: str):
    from tabeli.dbf_reader import Person

    return Person(tn, fio, no, uch, 83, 4, "01", None, None, 2)


def test_dropdowns_for_section_and_book_card(qapp, tmp_path, save_graph):
    dbf = tmp_path / "dbf_dd"
    dbf.mkdir()
    write_dbf(
        dbf / "LSCHET.DBF",
        LSCHET_FIELDS,
        [
            person_row(101, "Иванов Пётр Иванович", no="07", uch="01", code="41", KATEG=3, SHDOLGN=5),
            person_row(102, "Сидорова Анна Сергеевна", no="07", uch="30", code="90", KATEG=2, SHDOLGN=83),
            person_row(103, "Петров Олег Викторович", no="04", uch="05", code="41", KATEG=13, SHDOLGN=5),
            person_row(104, "Рабочий Тест Олегович", no="07", uch="01", code="41", KATEG=1, SHDOLGN=84),
        ],
    )
    write_dbf(
        dbf / "OTDEL.DBF",
        OTDEL_FIELDS,
        [
            {"NO": "04", "UCH": "", "ONAMED": "Участок АСУТП"},
            {"NO": "07", "UCH": "", "ONAMED": "Цех №7"},
            {"NO": "07", "UCH": "01", "ONAMED": "Смена 1 Цех 7"},
            {"NO": "07", "UCH": "30", "ONAMED": "ИТР Цех №7"},
        ],
    )
    write_dbf(
        dbf / "DOLGN.DBF",
        DOLGN_FIELDS,
        [
            {"DSHIFR": 5, "DNAME": "Мастер"},
            {"DSHIFR": 83, "DNAME": "Инженер"},
            {"DSHIFR": 84, "DNAME": "Слесарь"},
        ],
    )
    write_dbf(dbf / "KALEND.DBF", KALEND_FIELDS, [])
    gdir = tmp_path / "graphs_dd"
    gdir.mkdir()
    save_graph(
        {m: [[h, "В"]] for m, h in enumerate(YEAR_A, start=1)},
        name="graphs_dd/1.xlsx",
        title="ГРАФИК работы №1 на 2026 год",
    )

    win = MainWindow(db_path=tmp_path / "dd.db")
    try:
        win.dbf_edit.setText(str(dbf))
        win.graphs_edit.setText(str(gdir))
        win.output_root_edit.setText(str(tmp_path / "out_dd"))
        win.year_spin.setValue(2026)
        assert win.load_sources() is True

        # Все целевые поля — выпадающие списки QComboBox
        for widget in (
            win.dbf_uch_edit,
            win.p_no_edit,
            win.p_uch_edit,
            win.p_dept_edit,
            win.p_master_edit,
            win.p_head_title_edit,
            win.p_head_edit,
            win.p_author_edit,
        ):
            assert isinstance(widget, QComboBox)

        # 1. Фильтр участков на вкладке DBF зависит от цеха и фильтрует таблицу
        idx_07 = win.dbf_no_combo.findData("07")
        assert idx_07 > 0
        win.dbf_no_combo.setCurrentIndex(idx_07)
        uch_codes = [win.dbf_uch_edit.itemData(i) for i in range(win.dbf_uch_edit.count())]
        assert uch_codes == ["", "01", "30"]
        assert win.dbf_table.rowCount() == 3

        win.dbf_uch_edit.setCurrentIndex(win.dbf_uch_edit.findData("30"))
        assert win.dbf_table.rowCount() == 1
        assert win.dbf_table.item(0, 1).text() == "102"

        win.dbf_uch_edit.setCurrentIndex(0)
        win.dbf_cat_combo.setCurrentIndex(win.dbf_cat_combo.findData("РАБ"))
        assert win.dbf_table.rowCount() == 1
        assert win.dbf_table.item(0, 1).text() == "104"

        # 2. Карточка книги: цех -> участки + шапка + подсказки ФИО
        seed = win.store.upsert_profile(
            BookProfile(
                year=2026,
                name="26Табель тест",
                kind="tab",
                output_path="26Табель тест.xlsx",
            )
        )
        win.refresh_profile_list(select_id=seed.profile_id)

        win.p_no_edit.setCurrentIndex(win.p_no_edit.findData("07"))
        card_uchs = [win.p_uch_edit.itemData(i) for i in range(win.p_uch_edit.count())]
        assert card_uchs == ["", "01", "30"]
        assert win.p_dept_edit.text() == "Цех №7"

        win.p_uch_edit.setCurrentIndex(win.p_uch_edit.findData("30"))
        assert win.p_dept_edit.text() == "ИТР Цех №7"

        head_items = [win.p_head_edit.itemText(i) for i in range(win.p_head_edit.count())]
        master_items = [win.p_master_edit.itemText(i) for i in range(win.p_master_edit.count())]
        assert "П.И.Иванов" in head_items and "А.С.Сидорова" in head_items
        assert "Мастер П.И.Иванов" in master_items

        win.p_head_title_edit.setText("Главный механик")
        win.p_head_edit.setCurrentIndex(win.p_head_edit.findText("П.И.Иванов"))
        win.p_author_edit.setText("А.С.Сидорова")
        win.p_extra_signers_edit.setText("Заместитель: О.В.Петров")
        saved = win.save_current_profile()
        assert saved is not None
        assert (
            saved.no_filter,
            saved.uch_filter,
            saved.department,
            saved.head_title,
            saved.head_name,
            saved.author_name,
            saved.extra_signers,
        ) == (
            "07",
            "30",
            "ИТР Цех №7",
            "Главный механик",
            "П.И.Иванов",
            "А.С.Сидорова",
            (("Заместитель", "О.В.Петров"),),
        )

        # Проверка сборки табеля с сохранёнными подписями
        built_tab = build_book_from_profile(
            saved, dbf_folder=dbf, graphs=win.graphs, store=win.store
        )["Таб"]
        sign_cells = [
            (built_tab.cell(r, 3).value, built_tab.cell(r, 26).value)
            for r in range(7, built_tab.max_row + 1)
            if built_tab.cell(r, 13).value == "_" * 36
        ]
        assert sign_cells == [
            ("Главный механик", "/ П.И.Иванов /"),
            ("Заместитель", "/ О.В.Петров /"),
            ("Табель составил", "/ А.С.Сидорова /"),
        ]

        # Ручной ввод «4» при наличии «04» в списке преобразуется в «04»
        win.p_no_edit.setEditText("4")
        assert win.p_no_edit.text() == "04"
    finally:
        win.close()


def test_apple_ui_theme_filters_and_collapsible_panels(qapp, gui_env):
    tmp_path, dbf, gdir = gui_env
    db_path = tmp_path / "apple_ui.db"
    win = MainWindow(db_path=db_path)
    try:
        # Изначально пути не заполнены -> панель источников раскрыта и включена светлая тема
        assert not win.sources_drawer.isHidden()
        assert win._theme == "light"
        assert "#F5F5F7" in win.styleSheet()

        win.dbf_edit.setText(str(dbf))
        win.graphs_edit.setText(str(gdir))
        win.output_root_edit.setText(str(tmp_path / "out"))
        assert win.load_sources() is True
        # После успешной загрузки панель путей автоматически сворачивается
        assert win.sources_drawer.isHidden()
        win.btn_toggle_sources.click()
        assert not win.sources_drawer.isHidden()

        # Переключение в тёмную тему сохраняется в настройках SQLite
        win.toggle_theme()
        assert win._theme == "dark"
        assert "#1C1C1E" in win.styleSheet()
        assert win.store.load_settings().theme == "dark"
        win.toggle_theme()
        assert win._theme == "light"

        # Фильтры «Все / Табели / Ведомости» со счётчиками
        win.store.upsert_profile(
            BookProfile(
                year=2026,
                name="26Табель цех7",
                kind="tab",
                output_path="26Табель цех7.xlsx",
                members=(ProfileMember(101, 0, "2.1"), ProfileMember(102, 1, "2.1")),
            )
        )
        win.store.upsert_profile(
            BookProfile(
                year=2026,
                name="26Ведомость цех7",
                kind=BOOK_VED_STANDARD,
                output_path="26Ведомость цех7.xlsx",
                members=(ProfileMember(101, 0, "2.1"),),
            )
        )
        win.refresh_profile_list()
        assert win.filter_all_btn.text() == "Все (2)"
        assert win.filter_tab_btn.text() == "Табели (1)"
        assert win.filter_ved_btn.text() == "Ведомости (1)"
        assert win.profile_list.count() == 2

        win.filter_tab_btn.click()
        assert win.profile_list.count() == 1
        assert "Людей в книге: 2 • Назначено графиков: 2/2" == win.members_summary_lbl.text()

        win.filter_ved_btn.click()
        assert win.profile_list.count() == 1
        assert "Людей в книге: 1 • Назначено графиков: 1/1" == win.members_summary_lbl.text()

        win.filter_all_btn.click()
        assert win.profile_list.count() == 2

        # Сворачивание карточки книги
        assert not win.book_card_body.isHidden()
        win.toggle_book_card()
        assert win.book_card_body.isHidden()
        win.toggle_book_card()
        assert not win.book_card_body.isHidden()
    finally:
        win.close()
