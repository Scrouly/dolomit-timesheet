"""Проверка парсера на реальных графиках из tests/data/graphs.

Ожидаемые суммы часов взяты из норм KALEND (FOND_CH) и совпали с итогами в самих
файлах: это независимое подтверждение, что строки читаются правильно.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from tabeli.graph_parser import check_totals, parse_graph_file

DATA = Path(__file__).parent / "data" / "graphs"

# файл -> (название графика, число бригад, есть ли строки ночных)
EXPECTED = {
    "1_1_07_ст_.xlsx": ("1.1", 1, False),
    "1а_бензовоз.xlsx": ("1а", 2, False),
    "1в.xlsx": ("1в", 2, False),
    "1л_Головешко.xlsx": ("1л", 1, False),
    "2_2_по_115ч_ЭШ_операт_деж_.xlsx": ("2.2", 4, True),
    "2г_январь-март.xlsx": ("2г", 4, True),
    "4.xlsx": ("4", 2, False),
    "4а_январь-март.xlsx": ("4а", 2, True),
    "Копия_2_1_д-н-д-н-2вых.xlsx": ("2.1", 4, True),
}

# файл -> номер бригады -> часы за январь, февраль, март
FIRST_QUARTER_HOURS = {
    "1_1_07_ст_.xlsx": {1: [105.7, 112, 123.2]},
    "1л_Головешко.xlsx": {1: [132.12, 140, 154]},
    "4.xlsx": {1: [154, 154, 183], 2: [165, 161, 172]},
    "4а_январь-март.xlsx": {1: [165, 154, 168], 2: [176, 150, 161]},
    "2г_январь-март.xlsx": {1: [154, 154, 179], 2: [154, 155.5, 177.5]},
    "Копия_2_1_д-н-д-н-2вых.xlsx": {
        1: [161, 149.5, 165],
        2: [165, 145.5, 161],
        3: [161, 149.5, 172.5],
        4: [161, 153.5, 168.5],
    },
    "2_2_по_115ч_ЭШ_операт_деж_.xlsx": {1: [176.5, 161, 180]},
}

pytestmark = pytest.mark.skipif(not DATA.exists(), reason="нет tests/data/graphs")


def _graph(filename: str):
    result = parse_graph_file(DATA / filename)
    assert len(result.graphs) == 1, result.skipped
    return result.graphs[0]


def test_all_expected_files_are_present():
    assert sorted(p.name for p in DATA.glob("*.xlsx")) == sorted(EXPECTED)


@pytest.mark.parametrize("filename", sorted(EXPECTED))
def test_structure(filename):
    name, brigades, has_night = EXPECTED[filename]
    graph = _graph(filename)
    assert graph.name == name
    assert graph.year == 2026
    assert len(graph.brigades) == brigades
    night_total = sum(b.night_hours(m) for b in graph.brigades for m in b.months)
    assert (night_total > 0) == has_night


@pytest.mark.parametrize("filename", sorted(EXPECTED))
def test_no_warnings_and_totals_match_file(filename):
    graph = _graph(filename)
    assert graph.warnings == []
    assert check_totals(graph) == []


@pytest.mark.parametrize("filename", sorted(FIRST_QUARTER_HOURS))
def test_first_quarter_hours(filename):
    graph = _graph(filename)
    for number, expected in FIRST_QUARTER_HOURS[filename].items():
        brigade = graph.brigades[number - 1]
        got = [round(brigade.hours(m), 2) for m in (1, 2, 3)]
        assert got == pytest.approx(expected), f"бригада {number}"


@pytest.mark.parametrize("filename", ["2г_январь-март.xlsx", "4а_январь-март.xlsx"])
def test_quarter_files_have_three_months(filename):
    graph = _graph(filename)
    assert graph.period == "квартал"
    assert all(sorted(b.months) == [1, 2, 3] for b in graph.brigades)


def test_hidden_sheets_of_1v_are_ignored():
    result = parse_graph_file(DATA / "1в.xlsx")
    assert [g.sheet for g in result.graphs] == ["3 вых"]
    assert len(result.skipped) >= 10


def test_night_hours_attach_to_the_same_day():
    # график 2.1, бригада 1, январь: 5-е число — 4 ч смены и 2 ночных, 6-е — 7,5 и 5,5
    brigade = _graph("Копия_2_1_д-н-д-н-2вых.xlsx").brigades[0]
    jan = brigade.months[1]
    assert (jan[4].hours, jan[4].night) == (4, 2)
    assert (jan[5].hours, jan[5].night) == (7.5, 5.5)
    assert jan[0].code == "Вд"


def test_night_never_exceeds_shift_hours():
    for filename, (_, _, has_night) in EXPECTED.items():
        if not has_night:
            continue
        for brigade in _graph(filename).brigades:
            for month, days in brigade.months.items():
                for day in days:
                    if day.night is not None:
                        assert day.hours is not None and day.night <= day.hours, (
                            filename,
                            brigade.number,
                            month,
                        )
