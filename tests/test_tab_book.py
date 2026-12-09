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
    assert wb.sheetnames == ["условные обозначения", "5д", "2.1_1", "2.1_2", "4а", "Таб"]
    assert wb.active.title == "Таб"
    labels = [entry.label for entry in graph_label_table(graphs)]
    assert labels == ["5д", "2.1 / бригада 1", "2.1 / бригада 2", "4а"]
    # проверяем структуру отдельного листа графика (строки 5..16, итог 17)
    s = wb["2.1_1"]
    assert s["A5"].value == "январь" and s["A16"].value == "декабрь"
    assert s["B5"].value == "Вд" and s["D5"].value == 11.5
    assert s["AG5"].value == 31 and s["AI17"].value == "=SUM(AI5:AI16)"


def test_only_needed_schedules_are_included(graphs):
    all_graphs = [*graphs, make_graph("1", {1: five_day}), make_graph("ОЖ", {1: lambda m: ["В"] * 31})]
    wb = build_tab_workbook(
        all_graphs,
        [TabPerson(1, "Тест", "инженер", "2.1 / бригада 1")],
        department="Цех",
        year=YEAR,
    )
    # включён «календарь» (график 1) и все бригады использованного 2.1, а лишних 5д / 4а / ОЖ нет
    assert wb.sheetnames == ["условные обозначения", "календарь", "2.1_1", "2.1_2", "Таб"]
    # но с extra_graphs можно добавить любой доп. график (напр. ОЖ)
    wb_extra = build_tab_workbook(
        all_graphs,
        [TabPerson(1, "Тест", "инженер", "2.1 / бригада 1")],
        department="Цех",
        year=YEAR,
        extra_graphs=["ОЖ"],
    )
    assert "ОЖ" in wb_extra.sheetnames


def test_identical_graphs_from_two_files_are_one_label():
    a = make_graph("2_1", {1: SHIFT_1}, source="Табель_7.xlsx")
    b = make_graph("2_1", {1: SHIFT_1}, source="Табель_Диспетчера.xlsx")
    assert [e.label for e in graph_label_table([a, b])] == ["2_1"]


def test_same_name_with_different_data_gets_file_suffix():
    a = make_graph("2_1", {1: SHIFT_1}, source="a.xlsx")
    b = make_graph("2_1", {1: SHIFT_2}, source="b.xlsx")
    entries = graph_label_table([a, b])
    assert [e.label for e in entries] == ["2_1", "2_1 [b]"]
    assert all(len(e.sheet_name) <= 31 and "[" not in e.sheet_name for e in entries)


def test_person_rows_and_no_service_cells(graphs):
    ws = build(graphs)["Таб"]
    assert (ws["B7"].value, ws["C7"].value, ws["D7"].value) == (
        1001,
        "Первый Тест Тестович",
        "слесарь",
    )
    assert ws["A7"].value == 1 and ws["A9"].value == "=A7+1"
    assert ws["G7"].value.startswith("=IF($AB$3=1,'5д'!$B$5,")
    assert ws["G9"].value.startswith("=IF($AB$3=1,'2.1_1'!$B$5,")
    assert ws["X8"].value == "=X7*8" and ws["X12"].value == "=X11*7.5"
    # ночные в AJ пусты для ручного ввода
    assert ws["AJ8"].value is None and ws["AJ10"].value is None
    # справа от AL (38) колонок AM..AP («вд», «31» и т.д.) нет вообще
    assert ws.max_column == 38
    assert ws["AN4"].value is None and ws["AO4"].value is None
    for r in range(1, ws.max_row + 1):
        for c in range(39, ws.max_column + 1):
            assert ws.cell(r, c).value is None, (r, c, ws.cell(r, c).value)
    # одинаковая высота 1-й и 2-й строки блока сотрудника (и резервных блоков)
    for r in range(7, 25):
        assert ws.row_dimensions[r].height == 19.5
    # 4 активных блока (7..14) видимы, затем 5 скрытых резервных блоков (15..24) с формулами
    assert all(not ws.row_dimensions[r].hidden for r in range(7, 15))
    assert all(ws.row_dimensions[r].hidden for r in range(15, 25))
    for r in range(15, 25, 2):
        assert ws[f"A{r}"].value == f"=A{r - 2}+1"
        assert ws[f"B{r}"].value is None and ws[f"C{r}"].value is None
        assert all(ws.cell(row, c).value is None for row in (r, r + 1) for c in range(7, 23))
        assert ws[f"W{r}"].value == f'=COUNTIF($G{r}:$V{r + 1},">0")'
        assert ws[f"W{r + 1}"].value == f"=SUM($G{r}:$V{r + 1})"
        assert ws[f"X{r + 1}"].value == f"=X{r}*8"
    # нижние итоги на строках 25–26 захватывают и резервные блоки ($7:$24)
    assert ws["A25"].value == "Сумма в днях" and ws["A26"].value == "Сумма в часах"
    assert ws["W25"].value == "=SUMPRODUCT(--(MOD(ROW(W$7:W$24),2)=1),W$7:W$24)"
    assert ws["W26"].value == "=SUMPRODUCT(--(MOD(ROW(W$7:W$24),2)=0),W$7:W$24)"
    assert {"A7:A8", "C9:C10", "A15:A16", "F23:F24"} <= {str(m) for m in ws.merged_cells.ranges}
    assert ws["A2"].value == "Наименование структурного подразделения   Тестовый цех"


def test_validation_only_for_month(graphs):
    ws = build(graphs)["Таб"]
    validations = {str(v.sqref): v for v in ws.data_validations.dataValidation}
    assert list(validations) == ["AB3"]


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


def test_tab_signatures_author_head_title_and_extra_signers(graphs):
    ws_def = build(graphs)["Таб"]
    # 4 активных + 5 резервных = 9 блоков (строки 7..24), итоги 25–26, подписи на 28 и 30
    assert ws_def["C28"].value == "Руководитель структурного подразделения"
    assert ws_def["Z28"].value == "/ А.Б.Вовов /"
    assert ws_def["C30"].value == "Табель составил"
    assert ws_def["Z30"].value == "/" + " " * 20 + "/"
    assert ws_def.print_area is not None and "$AL$30" in ws_def.print_area

    wb_custom = build_tab_workbook(
        graphs,
        PEOPLE,
        department="Цех",
        year=YEAR,
        month=1,
        head_title="Главный механик",
        head_name="И.И.Механик",
        author_name="П.П.Составитель",
        extra_signers=[("Заместитель начальника по ремонту", "С.С.Замов")],
    )
    ws = wb_custom["Таб"]
    assert ws["C28"].value == "Главный механик" and ws["Z28"].value == "/ И.И.Механик /"
    assert ws["C30"].value == "Заместитель начальника по ремонту" and ws["Z30"].value == "/ С.С.Замов /"
    assert ws["C32"].value == "Табель составил" and ws["Z32"].value == "/ П.П.Составитель /"
    assert ws.print_area is not None and "$AL$32" in ws.print_area


def _all_templates():
    from tabeli.workbook_builder import TEMPLATE, VED_TEMPLATES

    return [TEMPLATE, *VED_TEMPLATES.values()]


@pytest.mark.parametrize("template", _all_templates(), ids=lambda p: p.stem)
def test_template_has_no_personal_data(template):
    """Во всех шаблонах на всех листах нет ФИО, подписей и табельных номеров людей."""
    import re

    from openpyxl import load_workbook

    assert template.exists(), template
    wb = load_workbook(template)
    fio_patterns = (
        r"[А-ЯЁ][а-яё]+ [А-ЯЁ]\. ?[А-ЯЁ]\.",  # Фамилия И.О.
        r"[А-ЯЁ]\. ?[А-ЯЁ]\. ?[А-ЯЁ][а-яё]+",  # И.О.Фамилия
        r"[А-ЯЁ][а-яё]+ [А-ЯЁ][а-яё]+ [А-ЯЁ][а-яё]+(вич|вна|ична)\b",  # полное ФИО
    )
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and not cell.value.startswith("="):
                    where = f"{template.name}!{ws.title}!{cell.coordinate}"
                    text = re.sub(r"Фамилия ?И\.? ?О\.?|И\. ?О\. ?Фамилия", "", cell.value)
                    for pattern in fio_patterns:
                        assert not re.search(pattern, text), where
                    assert not re.search(r"/ [А-ЯЁ]\.", text), where
        if ws.title in ("Таб", "Вед"):
            # строки людей шаблона очищены: табельных номеров (чисел 3–5 знаков в A/B) нет
            for r in range(7 if ws.title == "Таб" else 15, ws.max_row + 1):
                for col in (1, 2):
                    v = ws.cell(r, col).value
                    assert not (isinstance(v, int) and v >= 100), f"{template.name}!{ws.title}!R{r}C{col}"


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
    assert value(january, "Q2") == "январь" and value(january, "AD3") == 31
    assert value(february, "Q2") == "февраль" and value(february, "AD3") == 28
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
    assert [value(february, c) for c in ("T8", "U8", "V8")] in (
        [None, None, None],
        [0, 0, 0],
    )  # 29–31 февраля (пустые на листе графика)
    assert value(february, "S8") == 8  # 28-е


@needs_libreoffice
def test_totals_for_five_day_and_shift_workers(january):
    # 5-дневка: 29 рабочих дней, 231 час, 2 выходных
    assert (value(january, "W7"), value(january, "W8"), value(january, "AG7")) == (29, 231, 2)
    # сменщик: считаются ВСЕ дни с часами (в образцах считались только 5/7/7,5/8)
    assert (value(january, "W9"), value(january, "W10")) == (3, 23)
    assert value(january, "AG9") == 28  # В+Вд


@needs_libreoffice
def test_night_hours_are_blank_for_manual_input(january):
    assert value(january, "AJ10") in (None, 0)
    assert value(january, "AJ8") in (None, 0)


@needs_libreoffice
def test_absences_override_graph(january):
    # человек 3: 1-е «О», 3-е «Б», 5-е «К»; остался только 4-й день (4 часа)
    assert [value(january, f"{c}11") for c in "GHIJK"] == ["О", "В", "Б", 4, "К"]
    assert (value(january, "W11"), value(january, "W12")) == (1, 4)
    assert (value(january, "Y11"), value(january, "AB11"), value(january, "AA11")) == (1, 1, 1)
    assert value(january, "AG11") == 27  # «Вд» заменён на «О»


@needs_libreoffice
def test_absence_hours_use_personal_hours_per_day(january):
    # командировка: 1 день × 7,5 ч/день у человека 3 (прямая формула =AA11*7.5)
    assert value(january, "AA12") == 7.5


@needs_libreoffice
def test_bottom_sums(january):
    rows = {value(january, f"A{r}"): r for r in range(25, 29) if value(january, f"A{r}")}
    days, hours = rows["Сумма в днях"], rows["Сумма в часах"]
    assert value(january, f"W{days}") == 29 + 3 + 1 + 31
    assert value(january, f"W{hours}") == 231 + 23 + 4 + 248
    assert value(january, f"Y{days}") == 1


@needs_libreoffice
def test_month_without_graph_data_is_blank(april):
    # график «4а» квартальный: в апреле данных нет
    assert [value(april, c) for c in ("G13", "H13", "G14")] in ([None, None, None], [0, 0, 0])
    assert value(april, "W13") == 0


@needs_libreoffice
def test_person_without_graph_has_blank_days(graphs):
    people = [TabPerson(1, "Без Графика", "рабочий", "")]
    ws = recalculate(build(graphs, month=1, people=people))["Таб"]
    assert [value(ws, c) for c in ("G7", "H7")] == [None, None]
    assert value(ws, "W7") == 0
