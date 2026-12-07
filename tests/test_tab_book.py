"""Тесты книги с листами «Таб», «графики», «списки» (на синтетических графиках)."""

from __future__ import annotations

import calendar
from pathlib import Path

import pytest

from lo_helper import needs_libreoffice, recalculate, value
from tabeli.graph_model import Brigade, Day, Graph
from tabeli.workbook_builder import TabPerson, build_tab_workbook, graph_label_table

YEAR = 2026


def days_of(spec: list, month: int) -> tuple[Day, ...]:
    """spec: 'В' / 'Вд' / число / (часы, ночные); остаток месяца добивается 'В'."""
    n = calendar.monthrange(YEAR, month)[1]
    out: list[Day] = []
    for item in spec[:n]:
        if item in ("В", "Вд"):
            out.append(Day(code=item))
        elif isinstance(item, tuple):
            out.append(Day(hours=item[0], night=item[1]))
        else:
            out.append(Day(hours=float(item)))
    out.extend(Day(code="В") for _ in range(n - len(out)))
    return tuple(out)


def make_graph(name: str, brigade_specs: dict[int, list], months=range(1, 13), source="g.xlsx"):
    brigades = []
    for number, spec in brigade_specs.items():
        brigade = Brigade(number=number)
        for month in months:
            full = spec if not callable(spec) else spec(month)
            brigade.months[month] = days_of(full, month)
        brigades.append(brigade)
    return Graph(name=name, year=YEAR, source=Path(source), sheet="Лист1", brigades=tuple(brigades))


def five_day(month: int) -> list:
    n = calendar.monthrange(YEAR, month)[1]
    spec = ["В", "В"] + [8] * (n - 2)
    if month == 1:
        spec[9] = 7  # предпраздничный день, 10-е число
    return spec


SHIFT_1 = ["Вд", "В", 11.5, (4, 2), (7.5, 5.5)]  # январь и далее: 3 смены, остальное «В»
SHIFT_2 = ["В", "В", "В", "В", "В", 11.5, (4, 2), (7.5, 5.5)]


@pytest.fixture(scope="module")
def graphs():
    return [
        make_graph("5д", {1: five_day}),
        make_graph("2.1", {1: SHIFT_1, 2: SHIFT_2}),
        make_graph("4а", {1: lambda m: [8] * 31}, months=(1, 2, 3)),
    ]


PEOPLE = [
    TabPerson(1001, "Первый Тест Тестович", "слесарь", "5д"),
    TabPerson(1002, "Второй Тест Тестович", "мастер смены", "2.1 / бригада 1"),
    TabPerson(1003, "Третий Тест Тестович", "оператор", "2.1 / бригада 1", hours_per_day=7.5),
    TabPerson(1004, "Четвёртый Тест Тестович", "инженер", "4а"),
]


def build(graphs, month=1, people=PEOPLE):
    return build_tab_workbook(
        graphs, people, department="Тестовый цех", year=YEAR, month=month, head_name="А.Б.Вовов"
    )


# ------------------------------------------------------------------ структура (без LibreOffice)


def test_sheets_and_labels(graphs):
    wb = build(graphs)
    assert wb.sheetnames == ["Таб", "графики", "списки", "условные обозначения"]
    labels = [entry.label for entry in graph_label_table(graphs)]
    assert labels == ["5д", "2.1 / бригада 1", "2.1 / бригада 2", "4а"]
    lists = wb["списки"]
    assert [lists.cell(r, 1).value for r in range(2, 6)] == labels


def test_identical_graphs_from_two_files_are_one_label():
    a = make_graph("2_1", {1: SHIFT_1}, source="Табель_7.xlsx")
    b = make_graph("2_1", {1: SHIFT_1}, source="Табель_Диспетчера.xlsx")
    assert [e.label for e in graph_label_table([a, b])] == ["2_1"]


def test_same_name_with_different_data_gets_file_suffix():
    a = make_graph("2_1", {1: SHIFT_1}, source="a.xlsx")
    b = make_graph("2_1", {1: SHIFT_2}, source="b.xlsx")
    assert [e.label for e in graph_label_table([a, b])] == ["2_1", "2_1 [b]"]


def test_person_rows_and_service_cells(graphs):
    ws = build(graphs)["Таб"]
    assert (ws["B7"].value, ws["C7"].value, ws["D7"].value) == (
        1001,
        "Первый Тест Тестович",
        "слесарь",
    )
    assert ws["A7"].value == 1 and ws["A9"].value == "=A7+1"
    assert ws["AR9"].value == "2.1 / бригада 1" and ws["AS11"].value == 7.5
    assert ws["AS7"].value == 8
    assert {"A7:A8", "C9:C10", "AR7:AR8"} <= {str(m) for m in ws.merged_cells.ranges}
    assert ws["A2"].value == "Наименование структурного подразделения   Тестовый цех"


def test_dropdown_for_graph_and_month(graphs):
    ws = build(graphs)["Таб"]
    validations = {str(v.sqref): v for v in ws.data_validations.dataValidation}
    assert any("AR7" in key for key in validations)
    assert any("AA3" in key for key in validations)


def test_no_volatile_or_unsupported_functions(graphs):
    wb = build(graphs)
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    assert "INDIRECT" not in cell.value and "OFFSET" not in cell.value
                    assert len(cell.value) < 1000


def test_unknown_graph_label_is_an_error(graphs):
    bad = [TabPerson(1, "X", "Y", "нет такого графика")]
    with pytest.raises(ValueError, match="нет такого графика"):
        build(graphs, people=bad)


def test_template_has_no_personal_data():
    import re

    from openpyxl import load_workbook

    from tabeli.workbook_builder import TEMPLATE

    ws = load_workbook(TEMPLATE)["Таб"]
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.coordinate != "D1":
                assert not re.search(r"[А-ЯЁ]{3,} [А-ЯЁ]{3,}", cell.value), cell.coordinate
                assert not re.search(r"/ [А-ЯЁ]\.", cell.value), cell.coordinate


# ------------------------------------------------------------------ значения (через LibreOffice)


@pytest.fixture(scope="module")
def january(graphs):
    wb = build(graphs, month=1)
    ws = wb["Таб"]
    # третий человек: неявки поверх графика (как это делает пользователь в Excel)
    ws["G11"] = "О"  # 1-е число: было «Вд»
    ws["I11"] = "Б"  # 3-е число: было 11,5
    ws["K11"] = "К"  # 5-е число: было 7,5 (5,5 ночных)
    return recalculate(wb)["Таб"]


@pytest.fixture(scope="module")
def february(graphs):
    return recalculate(build(graphs, month=2))["Таб"]


@pytest.fixture(scope="module")
def april(graphs):
    return recalculate(build(graphs, month=4))["Таб"]


@needs_libreoffice
def test_header_follows_month_number(january, february):
    assert value(january, "Q2") == "январь" and value(january, "AC3") == 31
    assert value(february, "Q2") == "февраль" and value(february, "AC3") == 28
    assert value(january, "W2") == 2026


@needs_libreoffice
def test_days_are_pulled_from_graph(january):
    # человек 1 (5-дневка): 1–2 «В», 10-е — 7 часов, остальные 8; 31-е в строке 2
    assert [value(january, c) for c in ("G7", "H7", "I7", "P7")] == ["В", "В", 8, 7]
    assert value(january, "G8") == 8 and value(january, "V8") == 8  # 16-е и 31-е
    # человек 2 (смена): Вд, В, 11,5, 4, 7,5
    assert [value(january, f"{c}9") for c in "GHIJK"] == ["Вд", "В", 11.5, 4, 7.5]


@needs_libreoffice
def test_days_beyond_month_length_are_blank(february):
    assert [value(february, c) for c in ("T8", "U8", "V8")] == [None, None, None]  # 29–31 февраля
    assert value(february, "S8") == 8  # 28-е


@needs_libreoffice
def test_totals_for_five_day_and_shift_workers(january):
    # 5-дневка: 29 рабочих дней, 231 час, 2 выходных
    assert (value(january, "W7"), value(january, "W8"), value(january, "AI7")) == (29, 231, 2)
    # сменщик: считаются ВСЕ дни с часами (в образцах считались только 5/7/7,5/8)
    assert (value(january, "W9"), value(january, "W10")) == (3, 23)
    assert (value(january, "AI9"), value(january, "AP9")) == (28, 1)  # В+Вд и Вд
    assert value(january, "AO7") == value(january, "AO9") == 31  # дней = календарных


@needs_libreoffice
def test_night_hours_from_graph(january):
    assert value(january, "AJ10") == 7.5  # 2 + 5,5
    assert value(january, "AJ8") in (None, 0)  # у 5-дневки ночных нет


@needs_libreoffice
def test_absences_override_graph_and_night_hours(january):
    # человек 3: 1-е «О», 3-е «Б», 5-е «К»; остался только 4-й день (4 часа, 2 ночных)
    assert [value(january, f"{c}11") for c in "GHIJK"] == ["О", "В", "Б", 4, "К"]
    assert (value(january, "W11"), value(january, "W12")) == (1, 4)
    assert (value(january, "Y11"), value(january, "AB11"), value(january, "AA11")) == (1, 1, 1)
    assert value(january, "AJ12") == 2  # ночные за перекрытые неявкой дни не считаются
    assert (value(january, "AI11"), value(january, "AP11")) == (27, 0)  # «Вд» заменён на «О»
    assert value(january, "AO11") == 31


@needs_libreoffice
def test_absence_hours_use_personal_hours_per_day(january):
    # командировка: 1 день × 7,5 ч/день у человека 3 (в образцах везде жёстко «×8»)
    assert value(january, "AA12") == 7.5


@needs_libreoffice
def test_bottom_sums(january):
    rows = {value(january, f"A{r}"): r for r in range(15, 19) if value(january, f"A{r}")}
    days, hours = rows["Сумма в днях"], rows["Сумма в часах"]
    assert value(january, f"W{days}") == 29 + 3 + 1 + 31
    assert value(january, f"W{hours}") == 231 + 23 + 4 + 248
    assert value(january, f"AJ{hours}") == 7.5 + 2
    assert value(january, f"Y{days}") == 1


@needs_libreoffice
def test_month_without_graph_data_is_blank_with_message(april):
    # график «4а» квартальный: в апреле данных нет
    assert [value(april, c) for c in ("G13", "H13", "G14")] == [None, None, None]
    assert value(april, "AU13") == "нет графика на этот месяц"
    assert value(april, "W13") == 0
    assert value(april, "AU7") in (None, "")  # у 5-дневки апрель есть


@needs_libreoffice
def test_control_flags_days_that_do_not_add_up(january):
    # у всех людей в январе дни сходятся с календарными — предупреждений нет
    assert all(value(january, f"AU{r}") in (None, "") for r in (7, 9, 11, 13))


@needs_libreoffice
def test_control_message_when_a_code_is_not_counted(graphs):
    wb = build(graphs, month=1)
    wb["Таб"]["G7"] = "Р"  # код, для которого в табеле нет колонки итогов
    ws = recalculate(wb)["Таб"]
    assert value(ws, "AO7") == 30
    assert value(ws, "AU7") == "дней в табеле 30 из 31"


@needs_libreoffice
def test_person_without_graph_is_flagged_as_not_selected(graphs):
    people = [TabPerson(1, "Без Графика", "рабочий", "")]
    ws = recalculate(build(graphs, month=1, people=people))["Таб"]
    assert value(ws, "AU7") == "график не выбран"
    assert [value(ws, c) for c in ("G7", "H7")] == [None, None]
    assert value(ws, "W7") == 0


@needs_libreoffice
def test_donor_days_have_their_own_column(graphs):
    wb = build(graphs, month=1)
    ws = wb["Таб"]
    ws["G7"] = "Д"  # 1-е число (было «В») — донорский день
    ws["H7"] = "Д"
    result = recalculate(wb)["Таб"]
    assert value(result, "AH7") == 2  # колонка «Д» стоит сразу после «ДМ»
    assert value(result, "AI7") == 0  # оба выходных («В») заменены донорскими днями
    assert value(result, "AO7") == 31  # дни сходятся с календарными, предупреждения нет
    assert value(result, "AU7") in (None, "")


def test_total_days_column_has_a_header(graphs):
    ws = build(graphs)["Таб"]
    assert ws["AO6"].value == "всего дней"
    assert ws["AP6"].value == "вд"
