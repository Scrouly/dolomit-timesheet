"""Тесты гибкого отбора работников: список ТН из готовой книги и фильтры DBF."""

from __future__ import annotations

from datetime import date

import pytest
from openpyxl import Workbook

from dbf_factory import LSCHET_FIELDS, person_row, write_dbf
from tabeli.roster import read_tns_from_xlsx, select_people_for_book


def _tab_like(path, tns, *, hidden_row=None, header_row=4, col=2, title="Таб"):
    wb = Workbook()
    ws = wb.active
    ws.title = title
    ws.cell(header_row, col, "Табельный №")
    r = header_row + 3
    for tn in tns:
        ws.cell(r, col, tn)
        r += 2
    if hidden_row is not None:
        ws.cell(hidden_row, col, 99999)
        ws.row_dimensions[hidden_row].hidden = True
    wb.create_sheet("условные обозначения")["A1"] = "Табельный № — не тот лист"
    wb.save(path)
    return path


def test_reads_tns_from_tab_preserving_order(tmp_path):
    path = _tab_like(tmp_path / "t.xlsx", [305, 101, "204", 101.0], hidden_row=40)
    assert read_tns_from_xlsx(path) == [305, 101, 204]  # без повторов и скрытой строки


def test_reads_tns_from_ved_layout(tmp_path):
    path = _tab_like(tmp_path / "v.xlsx", [7, 3], header_row=11, col=1, title="Вед")
    assert read_tns_from_xlsx(path) == [7, 3]


def test_explicit_sheet_and_errors(tmp_path):
    path = _tab_like(tmp_path / "t.xlsx", [1])
    assert read_tns_from_xlsx(path, sheet="Таб") == [1]
    with pytest.raises(ValueError, match="нет листа"):
        read_tns_from_xlsx(path, sheet="Нет")
    wb = Workbook()
    wb.active["A1"] = "пусто"
    wb.save(tmp_path / "e.xlsx")
    with pytest.raises(ValueError, match="Табельный"):
        read_tns_from_xlsx(tmp_path / "e.xlsx")


@pytest.fixture
def dbf(tmp_path):
    folder = tmp_path / "dbf"
    folder.mkdir()
    write_dbf(
        folder / "LSCHET.DBF",
        LSCHET_FIELDS,
        [
            person_row(10, "А А", no="07", uch="01", KATEG=3),
            person_row(11, "Б Б", no="07", uch="30", KATEG=2, SHDOLGN=5),
            person_row(12, "В В", no="40", uch="01", KATEG=3),  # ГПХ
            person_row(13, "Г Г", no="07", uch="01", KATEG=3, DATA_UVL=date(2020, 1, 1)),
            person_row(14, "Д Д", no="18", uch="01", KATEG=13),
        ],
    )
    return folder


def test_select_by_filters_excludes_contracts_and_dismissed(dbf):
    assert [p.tn for p in select_people_for_book(dbf, year=2026)] == [10, 14, 11]
    assert [p.tn for p in select_people_for_book(dbf, year=2026, no="07")] == [10, 11]
    assert [p.tn for p in select_people_for_book(dbf, year=2026, category="р")] == [10, 14]
    assert [p.tn for p in select_people_for_book(dbf, year=2026, include_contracts=True)] == [
        10, 12, 14, 11,
    ]  # fmt: skip
    assert [p.tn for p in select_people_for_book(dbf, year=2026, no="40")] == [12]


def test_select_by_position(dbf):
    positions = {83: "Слесарь-ремонтник", 5: "Мастер"}
    got = select_people_for_book(dbf, year=2026, position_query="маст", positions=positions)
    assert [p.tn for p in got] == [11]


def test_select_by_tns_sorts_leaders_first_then_by_tn(dbf):
    got = select_people_for_book(dbf, year=2026, tns=[14, 12, 10, 13, 999])
    assert [p.tn for p in got] == [10, 12, 14]  # явный список: ГПХ не отсекается, уволенный — да


def test_select_from_xlsx_plus_extra_tns(dbf, tmp_path):
    path = _tab_like(tmp_path / "t.xlsx", [11, 10])
    got = select_people_for_book(dbf, year=2026, from_xlsx=path, tns=[14, 10])
    assert [p.tn for p in got] == [10, 14, 11]


def test_select_sorts_leaders_before_lower_tn_workers(tmp_path):
    folder = tmp_path / "dbf_mixed"
    folder.mkdir()
    write_dbf(
        folder / "LSCHET.DBF",
        LSCHET_FIELDS,
        [
            person_row(5, "Рабочий", no="07", KATEG=1),
            person_row(20, "Начальник", no="07", KATEG=3),
            person_row(8, "Инженер", no="07", KATEG=2),
            person_row(15, "Мастер", no="07", KATEG=13),
        ],
    )
    assert [p.tn for p in select_people_for_book(folder, year=2026)] == [15, 20, 5, 8]
