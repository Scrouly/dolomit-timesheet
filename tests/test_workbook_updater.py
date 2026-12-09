"""Тесты этапа 6: безопасное обновление существующих книг и перенос на новый год."""

from __future__ import annotations

from datetime import date

import pytest
from openpyxl import load_workbook

from dbf_factory import (
    DOLGN_FIELDS,
    KALEND_FIELDS,
    LSCHET_FIELDS,
    OTDEL_FIELDS,
    person_row,
    write_dbf,
)
from tabeli.assignments import BOOK_TAB, BOOK_VED_PIECEWORK, BookProfile, ProfileMember, ProfileStore
from tabeli.workbook_builder import TabPerson, build_tab_workbook
from tabeli.workbook_updater import (
    apply_workbook_update,
    inspect_workbook_for_update,
    rollover_profiles_to_year,
)
from test_tab_book import SHIFT_1, SHIFT_2, five_day, make_graph


@pytest.fixture
def graphs():
    return [
        make_graph("5д", {1: five_day}),
        make_graph("2.1", {1: SHIFT_1, 2: SHIFT_2}),
    ]


def _write_dbf(folder, rows):
    folder.mkdir(exist_ok=True)
    write_dbf(folder / "LSCHET.DBF", LSCHET_FIELDS, rows)
    write_dbf(folder / "OTDEL.DBF", OTDEL_FIELDS, [{"NO": "07", "UCH": "30", "ONAMED": "ИТР Цех 7"}])
    write_dbf(folder / "DOLGN.DBF", DOLGN_FIELDS, [{"DSHIFR": 83, "DNAME": "Инженер"}])
    write_dbf(folder / "KALEND.DBF", KALEND_FIELDS, [])


def test_update_preserves_month_and_vr_sheets_and_detects_all_changes(tmp_path, graphs):
    dbf = tmp_path / "dbf"
    book_path = tmp_path / "26Табель ИТР.xlsx"
    store = ProfileStore(tmp_path / "tabeli.db")

    # Первоначальная книга с тремя работниками
    wb = build_tab_workbook(
        graphs,
        [
            TabPerson(101, "Первый", "инженер", "5д", hours_per_day=7.5),
            TabPerson(102, "Второй", "мастер", "2.1 / бригада 1"),
            TabPerson(103, "Третий", "мастер", "2.1 / бригада 2"),
        ],
        department="ИТР Цех 7",
        year=2026,
        month=3,
        head_name="А.Б.Вовов",
    )
    # Имитируем скопированные месячные вкладки '01', '02' и лист вредности 'вр'
    ws_jan = wb.copy_worksheet(wb["Таб"])
    ws_jan.title = "01"
    ws_jan["G7"] = "ОТ"  # ручная правка табельщика в январе
    ws_vr = wb.create_sheet("вр")
    ws_vr["A1"] = "Табель вредности — не трогать"
    wb["Таб"].title = "Мастер_Таб"
    # Имитируем ручную смену графика у 102 (строка 9) прямо в Excel с 2.1_1 на 2.1_2
    wb["Мастер_Таб"]["G9"] = wb["Мастер_Таб"]["G9"].value.replace("2.1_1", "2.1_2")
    wb.save(book_path)

    # Сохраняем исходный профиль в базу
    store.upsert_profile(
        BookProfile(
            year=2026,
            name="26Табель ИТР",
            kind=BOOK_TAB,
            output_path=book_path.name,
            department="ИТР Цех 7",
            no_filter="07",
            uch_filter="30",
            head_name="А.Б.Вовов",
            members=(
                ProfileMember(101, 0, "5д", hours_per_day=7.5),
                ProfileMember(102, 1, "2.1 / бригада 1"),
                ProfileMember(103, 2, "2.1 / бригада 2"),
            ),
        )
    )

    # В DBF произошли изменения: 101 уволен, 103 переведён в цех 18, принят 104
    _write_dbf(
        dbf,
        [
            person_row(101, "Первый", no="07", uch="30", DATA_UVL=date(2026, 3, 20)),
            person_row(102, "Второй", no="07", uch="30"),
            person_row(103, "Третий", no="18", uch="30"),
            person_row(104, "Четвёртый Новый", no="07", uch="30", DNRAB=date(2026, 4, 1)),
            person_row(105, "ГПХ Контракт", no="40", uch="30"),  # не должен предлагаться
        ],
    )

    plan = inspect_workbook_for_update(book_path, year=2026, dbf_folder=dbf, graphs=graphs, store=store)
    assert plan.master_sheet_name == "Мастер_Таб"
    assert [e.tn for e in plan.excel_edits] == [102]
    assert plan.excel_edits[0].graph_label == "2.1 / бригада 2"
    assert [p.tn for p in plan.dismissed] == [101]
    assert [p.tn for p in plan.transferred] == [103]  # подсвечен, не теряется молча
    assert [p.tn for p in plan.newly_hired] == [104]
    assert set(plan.preserved_sheets) == {"01", "вр", "условные обозначения"}

    # Пользователь решил: убрать уволенного 101, переведённого 103 оставить, нового 104 добавить
    backup = apply_workbook_update(
        plan,
        dbf_folder=dbf,
        graphs=graphs,
        store=store,
        add_tns=[104],
        remove_tns=[101],
    )
    assert backup is not None and backup.exists()

    after = load_workbook(book_path)
    assert "Мастер_Таб" in after.sheetnames and after.active.title == "Мастер_Таб"
    assert after["01"]["G7"].value == "ОТ"  # вкладка '01' полностью нетронута
    assert after["вр"]["A1"].value == "Табель вредности — не трогать"  # лист 'вр' нетронут
    master = after["Мастер_Таб"]
    assert [master.cell(r, 2).value for r in (7, 9, 11)] == [102, 103, 104]
    assert "'2.1_2'" in str(master["G7"].value)  # ручная правка в Excel сохранена
    assert master["AB3"].value == 3  # номер месяца сохранён
    assert master["AQ7"].value is None  # правых служебных колонок нет

    # Профиль в SQLite тоже обновился
    saved = store.get_profile_by_path(2026, book_path.name)
    assert saved is not None and [m.tn for m in saved.members] == [102, 103, 104]


def test_rollover_profiles_to_next_year(tmp_path, graphs):
    dbf = tmp_path / "dbf"
    _write_dbf(
        dbf,
        [
            person_row(101, "Уволен в 2026", no="07", uch="01", DATA_UVL=date(2026, 8, 10)),
            person_row(102, "Работает", no="07", uch="01", code="41"),
            person_row(103, "По другому графику", no="07", uch="01", code="99"),
        ],
    )
    store = ProfileStore(tmp_path / "tabeli.db")
    store.upsert_profile(
        BookProfile(
            year=2026,
            name="26Ведомость цех7 Пирог",
            kind=BOOK_VED_PIECEWORK,
            output_path="Цех 7/26Ведомость цех7 Пирог 2026.xlsx",
            department="Цех №7",
            no_filter="07",
            members=(
                ProfileMember(101, 0, "5д"),
                ProfileMember(102, 1, "2.1 / бригада 2"),
                ProfileMember(103, 2, "Старый_График"),  # в 2027 такого графика нет
            ),
        )
    )

    new_graphs = [make_graph("2.1", {1: SHIFT_1, 2: SHIFT_2})]
    report = rollover_profiles_to_year(
        store, from_year=2026, to_year=2027, dbf_folder=dbf, new_graphs=new_graphs
    )
    assert report.profiles_copied == 1
    assert report.members_kept == 2 and report.members_dismissed == 1
    assert report.schedules_kept == 1 and report.schedules_unassigned == 1

    profiles_2027 = store.list_profiles(2027)
    assert len(profiles_2027) == 1
    p27 = profiles_2027[0]
    assert p27.name == "27Ведомость цех7 Пирог"
    assert p27.output_path == "Цех 7/27Ведомость цех7 Пирог 2027.xlsx"
    assert [(m.tn, m.graph_label) for m in p27.members] == [(102, "2.1 / бригада 2"), (103, "")]
