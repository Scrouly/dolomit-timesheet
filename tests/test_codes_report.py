"""Тесты отчёта «коды графиков из DBF -> подсказки»."""

from __future__ import annotations

from datetime import date

from dbf_factory import KALEND_FIELDS, LSCHET_FIELDS, OTDEL_FIELDS, person_row, write_dbf
from tabeli.codes_report import build_code_report, format_report, main
from tabeli.dbf_reader import Person
from tabeli.suggest import NO_CALENDAR, NONE, PROBABLE, UNIQUE
from test_suggest import YEAR_A, YEAR_B, YEAR_C, make_graph, norms_of


def person(tn, code, no="07", uch="01", hired=date(2010, 1, 1), dismissed=None):
    return Person(tn, f"Работник {tn}", no, uch, 1, 1, code, hired, dismissed)


def test_report_counts_only_people_who_worked_in_the_year_and_sorts_by_count():
    people = [
        person(1, "41"),
        person(2, "41", uch="02"),
        person(3, "99"),
        person(4, "41", dismissed=date(2025, 12, 31)),  # уволен до начала года
        person(5, "41", hired=date(2027, 1, 1)),  # принят после конца года
    ]
    graphs = [make_graph("2.1", {1: YEAR_A})]
    rows = build_code_report(people, {"41": norms_of(YEAR_A)}, graphs, 2026)
    assert [(r.code, r.people) for r in rows] == [("41", 2), ("99", 1)]
    assert rows[0].suggestion.status == UNIQUE
    assert rows[0].sections == {("07", "01"): 1, ("07", "02"): 1}
    assert rows[1].suggestion.status == NO_CALENDAR  # у кода 99 нет норм


def test_code_without_matching_graph():
    rows = build_code_report([person(1, "41")], {"41": norms_of(YEAR_C)}, [], 2026)
    assert rows[0].suggestion.status == NONE


def test_format_report_is_readable():
    graphs = [make_graph("2.1", {1: YEAR_A})]
    rows = build_code_report([person(1, "41")], {"41": norms_of(YEAR_A)}, graphs, 2026)
    text = format_report(rows, {("07", "01"): "1-я см."})
    assert "41" in text and "2.1" in text and "бригада 1" in text
    assert "07/01" in text


def test_cli_end_to_end(tmp_path, save_graph, capsys):
    dbf = tmp_path / "dbf"
    dbf.mkdir()
    write_dbf(
        dbf / "LSCHET.DBF", LSCHET_FIELDS, [person_row(1, code="41"), person_row(2, code="55")]
    )
    write_dbf(dbf / "OTDEL.DBF", OTDEL_FIELDS, [{"NO": "07", "UCH": "01", "ONAMED": "1-я см."}])
    kalend = [
        {"GOD": 2026, "MES": m, "PR_DN": "41", "FOND_CH": h, "KOL_RD": 1}
        for m, h in enumerate(YEAR_A, start=1)
    ]
    write_dbf(dbf / "KALEND.DBF", KALEND_FIELDS, kalend)
    blocks = {m: [[h, "В"]] for m, h in enumerate(YEAR_A, start=1)}
    graph_path = save_graph(blocks, title="ГРАФИК работы №2.1 на 2026 год")

    code = main(["--dbf", str(dbf), "--graphs", str(graph_path), "--year", "2026"])
    out = capsys.readouterr().out
    assert code == 0
    assert "41" in out and "бригада 1" in out
    assert "55" in out  # код без норм тоже виден в отчёте


def test_probable_is_shown_with_differing_months():
    graphs = [make_graph("2.2", {1: YEAR_A, 2: YEAR_B})]
    norms = norms_of([h + 11.5 if m in (4, 10) else h for m, h in enumerate(YEAR_A, start=1)])
    rows = build_code_report([person(1, "90")], {"90": norms}, graphs, 2026)
    assert rows[0].suggestion.status == PROBABLE
    text = format_report(rows, {})
    assert "ВЕРОЯТНО" in text and "апрель" in text and "октябрь" in text and "10 из 12" in text
