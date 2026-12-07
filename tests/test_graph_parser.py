"""Тесты парсера графиков на синтетических файлах."""

from __future__ import annotations

import pytest

from conftest import full_year
from tabeli.graph_parser import parse_graph_file

DAYS_2026 = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]


def five_day_row(month: int) -> list:
    """Простая строка: на каждый день 8 часов, 1-е число — выходной."""
    days = DAYS_2026[month - 1]
    return ["В"] + [8] * (days - 1)


def test_name_year_and_single_brigade(save_graph):
    path = save_graph(full_year(lambda m: [five_day_row(m)]))
    result = parse_graph_file(path)
    assert len(result.graphs) == 1
    graph = result.graphs[0]
    assert graph.name == "T1"
    assert graph.year == 2026
    assert len(graph.brigades) == 1
    assert sorted(graph.brigades[0].months) == list(range(1, 13))


def test_single_row_values(save_graph):
    path = save_graph(full_year(lambda m: [five_day_row(m)]))
    brigade = parse_graph_file(path).graphs[0].brigades[0]
    jan = brigade.months[1]
    assert len(jan) == 31
    assert jan[0].code == "В" and jan[0].hours is None
    assert jan[1].hours == 8 and jan[1].code is None
    assert brigade.hours(1) == 8 * 30
    assert brigade.work_days(1) == 30
    assert brigade.off_days(1) == 1


def test_february_has_28_days(save_graph):
    path = save_graph(full_year(lambda m: [five_day_row(m)]))
    brigade = parse_graph_file(path).graphs[0].brigades[0]
    assert len(brigade.months[2]) == 28


def test_text_numbers_and_comma(save_graph):
    def rows(m):
        row = five_day_row(m)
        row[1] = "11,5"
        row[2] = "11.5"
        row[3] = " 4 "
        return [row]

    path = save_graph(full_year(rows))
    jan = parse_graph_file(path).graphs[0].brigades[0].months[1]
    assert jan[1].hours == 11.5
    assert jan[2].hours == 11.5
    assert jan[3].hours == 4


def test_off_codes_are_normalised(save_graph):
    def rows(m):
        row = five_day_row(m)
        row[0] = "в"
        row[1] = " Вд "
        return [row]

    path = save_graph(full_year(rows))
    jan = parse_graph_file(path).graphs[0].brigades[0].months[1]
    assert jan[0].code == "В"
    assert jan[1].code == "Вд"
    assert jan[1].is_off and not jan[1].is_work


def test_two_brigades_with_night_rows(save_graph):
    def rows(m):
        days = DAYS_2026[m - 1]
        shift1 = ["В", 11.5, 4, 7.5] + ["В"] * (days - 4)
        night1 = [None, None, 2, 5.5] + [None] * (days - 4)
        shift2 = [4, 7.5, "В", 11.5] + ["В"] * (days - 4)
        night2 = [2, 5.5, None, None] + [None] * (days - 4)
        return [shift1, night1, shift2, night2]

    path = save_graph(full_year(rows))
    graph = parse_graph_file(path).graphs[0]
    assert len(graph.brigades) == 2
    b1, b2 = graph.brigades
    assert (b1.number, b2.number) == (1, 2)
    # ночные часы привязаны к тому же дню, что и смена
    assert b1.months[1][2].hours == 4 and b1.months[1][2].night == 2
    assert b1.months[1][3].hours == 7.5 and b1.months[1][3].night == 5.5
    assert b2.months[1][0].hours == 4 and b2.months[1][0].night == 2
    # строки ночных не попадают в сумму часов смены
    assert b1.hours(1) == 11.5 + 4 + 7.5
    assert b1.night_hours(1) == 2 + 5.5


def test_graph_without_night_rows_has_no_night(save_graph):
    def rows(m):
        days = DAYS_2026[m - 1]
        return [[11, 11] + ["В"] * (days - 2), ["В", "В"] + [11] * (days - 2)]

    path = save_graph(full_year(rows))
    graph = parse_graph_file(path).graphs[0]
    assert len(graph.brigades) == 2
    assert graph.brigades[0].months[1][0].night is None
    assert graph.brigades[0].night_hours(1) == 0


def test_hidden_sheet_is_ignored(save_graph):
    path = save_graph(full_year(lambda m: [five_day_row(m)]), hidden_sheet=True)
    result = parse_graph_file(path)
    assert [g.sheet for g in result.graphs] == ["Лист1"]
    assert any(name == "Старый" for name, _ in result.skipped)


def test_quarter_graph_has_only_present_months(save_graph):
    blocks = {m: [five_day_row(m)] for m in (1, 2, 3)}
    note = "(суммированный учет рабочего времени, учетный период - квартал)"
    path = save_graph(blocks, extra_text=[note])
    graph = parse_graph_file(path).graphs[0]
    assert sorted(graph.brigades[0].months) == [1, 2, 3]
    assert graph.period == "квартал"


def test_value_beyond_month_length_warns(save_graph):
    def rows(m):
        row = five_day_row(m)
        if m == 2:
            row = row + [8, 8, 8]  # 29-31 февраля
        return [row]

    path = save_graph(full_year(rows))
    graph = parse_graph_file(path).graphs[0]
    assert len(graph.brigades[0].months[2]) == 28
    assert any("февраль" in w.lower() for w in graph.warnings)


def test_empty_day_inside_month_warns(save_graph):
    def rows(m):
        row = five_day_row(m)
        if m == 5:
            row[9] = None
        return [row]

    path = save_graph(full_year(rows))
    graph = parse_graph_file(path).graphs[0]
    assert graph.brigades[0].months[5][9].is_empty
    assert any("май" in w.lower() for w in graph.warnings)


def test_unknown_code_warns(save_graph):
    def rows(m):
        row = five_day_row(m)
        if m == 1:
            row[4] = "Х"
        return [row]

    path = save_graph(full_year(rows))
    graph = parse_graph_file(path).graphs[0]
    assert graph.brigades[0].months[1][4].code == "Х"
    assert any("Х" in w for w in graph.warnings)


def test_sheet_without_months_is_skipped(tmp_path):
    from openpyxl import Workbook

    wb = Workbook()
    wb.active["A1"] = "ничего похожего на график"
    path = tmp_path / "empty.xlsx"
    wb.save(path)
    result = parse_graph_file(path)
    assert result.graphs == []
    assert result.skipped


def test_year_can_be_passed_explicitly(save_graph):
    path = save_graph(
        full_year(lambda m: [five_day_row(m)]),
        title="Какой-то заголовок без года",
    )
    with pytest.raises(ValueError):
        parse_graph_file(path)
    graph = parse_graph_file(path, year=2026).graphs[0]
    assert graph.year == 2026


def _blocks_with_header_after(month_with_header: int, rows_factory):
    """Блоки месяцев; после указанного месяца вставлена повторная шапка 1…31."""
    blocks = full_year(rows_factory)
    blocks[month_with_header] = blocks[month_with_header] + [list(range(1, 32))]
    return blocks


def test_repeated_day_header_row_is_not_a_warning(save_graph):
    blocks = _blocks_with_header_after(6, lambda m: [five_day_row(m), five_day_row(m)])
    graph = parse_graph_file(save_graph(blocks)).graphs[0]
    assert len(graph.brigades) == 2
    assert graph.warnings == []
    # данные после вставленной шапки читаются с правильных строк
    assert graph.brigades[0].months[7][1].hours == 8


def test_empty_row_plus_header_row_is_not_a_warning(save_graph):
    blocks = full_year(lambda m: [five_day_row(m), five_day_row(m)])
    blocks[9] = blocks[9] + [[None] * 31, list(range(1, 32))]
    graph = parse_graph_file(save_graph(blocks)).graphs[0]
    assert graph.warnings == []


def test_unexpected_extra_row_warns_with_month(save_graph):
    blocks = full_year(lambda m: [five_day_row(m)])
    blocks[4] = blocks[4] + [[9, 9, 9]]
    graph = parse_graph_file(save_graph(blocks)).graphs[0]
    assert any("апрель" in w.lower() and "лишн" in w.lower() for w in graph.warnings)


def test_short_block_warns_with_month(save_graph):
    blocks = full_year(lambda m: [five_day_row(m), five_day_row(m)])
    blocks[3] = blocks[3][:1]
    graph = parse_graph_file(save_graph(blocks)).graphs[0]
    assert any("март" in w.lower() and "короче" in w.lower() for w in graph.warnings)
