"""Тесты книги «Вед» (этап 4): 3 заводских шаблона ведомости на синтетических графиках."""

from __future__ import annotations

import re

import pytest
from openpyxl.utils import column_index_from_string

from tabeli.ved_sheet import VARIANT_SPECS, get_variant_spec
from tabeli.workbook_builder import (
    VED_DRIVERS,
    VED_PIECEWORK,
    VED_STANDARD,
    VED_TEMPLATES,
    VED_VARIANTS,
    VedPerson,
    build_ved_workbook,
)
from test_tab_book import SHIFT_1, SHIFT_2, five_day, make_graph

PEOPLE = [
    VedPerson(2001, "Первый Тест", "слесарь", "5д", grade=4),
    VedPerson(2002, "Второй Тест", "водитель", "2.1 / бригада 2", grade="6//1"),
    VedPerson(2003, "Третий Тест", "оператор", ""),
]


@pytest.fixture(scope="module")
def graphs():
    return [make_graph("5д", {1: five_day}), make_graph("2.1", {1: SHIFT_1, 2: SHIFT_2})]


def build(graphs, variant, people=PEOPLE, month=3):
    return build_ved_workbook(
        graphs, people, variant=variant, department="Тестовый участок", year=2026, month=month,
        master_line="Мастер участка", head_name="А.Б.Вовов", author_name="В.Г.Дедов",
    )  # fmt: skip


@pytest.fixture(scope="module", params=VED_VARIANTS)
def book(request, graphs):
    return request.param, build(graphs, request.param)


def test_templates_exist_for_every_variant():
    assert set(VED_TEMPLATES) == {VED_STANDARD, VED_PIECEWORK, VED_DRIVERS}
    assert all(path.exists() for path in VED_TEMPLATES.values())


def test_unknown_variant_is_an_error(graphs):
    with pytest.raises(ValueError, match="шаблон"):
        get_variant_spec("нет такого")
    with pytest.raises(ValueError):
        build(graphs, "нет такого")


def test_sheet_order_and_header(book):
    variant, wb = book
    spec = VARIANT_SPECS[variant]
    assert wb.sheetnames == ["условные обозначения", "5д", "2.1_1", "2.1_2", "Вед"]
    assert wb.active.title == "Вед"
    ws = wb["Вед"]
    assert ws["A6"].value == "Тестовый участок"
    assert ws["A8"].value == "Мастер участка"
    assert ws[spec.month_input_coord].value == 3
    assert ws[spec.year_coord].value == 2026
    assert ws[spec.month_name_coord].value.startswith("=CHOOSE(")
    assert ws[spec.cal_days_coord].value == f"=DAY(DATE({spec.year_cell},{spec.month_cell}+1,0))"
    assert [ws.cell(12, c).value for c in (8, 17)] == [1, 10]
    assert [ws.cell(13, c).value for c in (8, 17)] == [11, 20]
    assert [ws.cell(14, c).value for c in (8, 18)] == [21, 31]


def test_three_rows_per_person_with_merged_cards(book):
    variant, wb = book
    ws = wb["Вед"]
    merged = {str(m) for m in ws.merged_cells.ranges}
    for index, person in enumerate(PEOPLE):
        r = 15 + 3 * index
        assert ws[f"A{r}"].value == person.tn
        assert ws[f"C{r}"].value == person.fio
        assert ws[f"D{r}"].value == person.position
        assert f"A{r}:B{r + 2}" in merged
        assert {f"{c}{r}:{c}{r + 2}" for c in "CDEFG"} <= merged
    assert ws["E18"].value == "6//1"  # разряд/классность у водителя как есть


def test_day_formulas_layout(book):
    variant, wb = book
    spec = VARIANT_SPECS[variant]
    ws = wb["Вед"]
    # день 1 — H15, день 11 — H16, день 21 — H17, день 31 — R17
    day_cols = (("H15", "B"), ("Q15", "K"), ("H16", "L"), ("Q16", "U"), ("H17", "V"), ("R17", "AF"))
    for coord, s_col in day_cols:
        formula = ws[coord].value
        assert formula.startswith(f"=IF({spec.month_cell}=1,'5д'!${s_col}$5,")
        assert formula.endswith(f",'5д'!${s_col}$16))))))))))))")
    assert ws["R15"].value is None and ws["R16"].value is None  # 11-я колонка только у дней 21–31
    assert ws["H18"].value.startswith(f"=IF({spec.month_cell}=1,'2.1_2'!$B$5,")
    assert ws["H21"].value is None  # у 3-го человека график не выбран -> дни пустые


def test_day_counts_in_middle_row_and_hours_in_bottom_row(book):
    variant, wb = book
    spec = VARIANT_SPECS[variant]
    ws = wb["Вед"]
    rng = "$H15:$R17"
    assert ws[f"{spec.c_worked}16"].value == f'=COUNTIF({rng},">0")'
    assert ws[f"{spec.c_worked}17"].value == f"=SUM({rng})"
    assert ws[f"{spec.c_worked}15"].value is None
    assert ws[f"{spec.c_off}16"].value == f'=COUNTIF({rng},"В")+COUNTIF({rng},"Вд")'
    assert ws[f"{spec.c_vacation}16"].value == f'=COUNTIF({rng},"О")'
    assert ws[f"{spec.c_sick}16"].value == f'=COUNTIF({rng},"Б")'


def test_variant_specific_formulas_and_manual_columns(graphs):
    std = build(graphs, VED_STANDARD)["Вед"]
    piece = build(graphs, VED_PIECEWORK)["Вед"]
    drv = build(graphs, VED_DRIVERS)["Вед"]
    assert std["T17"].value is None  # повременно — ручной ввод
    assert piece["T17"].value == "=S17"
    assert drv["T17"].value == "=S17-U17" and drv["AJ17"].value == "=T17"
    # доплаты (ночные, праздничные и пр.) — пустые для ручного ввода
    for ws, cols in ((std, ("AF", "AG", "AH")), (drv, ("AF", "AG", "AH"))):
        for col in cols:
            assert all(ws[f"{col}{r}"].value is None for r in range(15, 24)), col


def test_bottom_totals_split_days_and_hours(book):
    variant, wb = book
    spec = VARIANT_SPECS[variant]
    ws = wb["Вед"]
    # 3 активных + 5 скрытых резервных блоков = 8 блоков по 3 строки -> строки ИТОГО 39 и 40
    days_row = 15 + 3 * (len(PEOPLE) + 5)
    hours_row = days_row + 1
    assert ws[f"O{days_row}"].value == "ИТОГО"
    for col in spec.sum_cols:
        letter = ws.cell(1, col).column_letter
        rng = f"{letter}$15:{letter}${days_row - 1}"
        assert ws.cell(days_row, col).value == f"=SUMPRODUCT(--(MOD(ROW({rng})-15,3)=1),{rng})"
        assert ws.cell(hours_row, col).value == f"=SUMPRODUCT(--(MOD(ROW({rng})-15,3)=2),{rng})"
    # итоги покрывают колонку «отработано» и первую колонку доплат (ночные)
    assert column_index_from_string(spec.c_worked) in spec.sum_cols
    first_extra = "AM" if variant == VED_PIECEWORK else "AF"
    assert column_index_from_string(first_extra) in spec.sum_cols


def test_hidden_reserve_blocks(book):
    variant, wb = book
    spec = VARIANT_SPECS[variant]
    ws = wb["Вед"]
    active_end = 15 + 3 * len(PEOPLE)
    reserve_end = active_end + 3 * 5
    assert all(not ws.row_dimensions[r].hidden for r in range(15, active_end))
    assert all(ws.row_dimensions[r].hidden for r in range(active_end, reserve_end))
    merged = {str(m) for m in ws.merged_cells.ranges}
    for r in range(active_end, reserve_end, 3):
        m, b = r + 1, r + 2
        assert f"A{r}:B{b}" in merged and f"C{r}:C{b}" in merged
        assert ws[f"A{r}"].value is None and ws[f"C{r}"].value is None
        assert all(ws.cell(row, c).value is None for row in (r, m, b) for c in range(8, 19))
        assert ws[f"{spec.c_worked}{m}"].value == f'=COUNTIF($H{r}:$R{b},">0")'
        assert ws[f"{spec.c_worked}{b}"].value == f"=SUM($H{r}:$R{b})"
        if variant == VED_PIECEWORK:
            assert ws[f"T{b}"].value == f"=S{b}"
        elif variant == VED_DRIVERS:
            assert ws[f"T{b}"].value == f"=S{b}-U{b}" and ws[f"AJ{b}"].value == f"=T{b}"


def test_no_service_columns_and_validations(book):
    variant, wb = book
    spec = VARIANT_SPECS[variant]
    ws = wb["Вед"]
    for r in range(1, ws.max_row + 1):
        for c in range(spec.template_cols + 1, ws.max_column + 1):
            assert ws.cell(r, c).value is None, (r, c, ws.cell(r, c).value)
    sqrefs = [str(v.sqref) for v in ws.data_validations.dataValidation]
    assert sqrefs == [spec.month_input_coord]
    assert ws.print_area is not None and f"$A$1:${spec.last_print_col}$" in ws.print_area


def test_signatures(book):
    _, wb = book
    ws = wb["Вед"]
    texts = {c.value for row in ws.iter_rows(min_row=24) for c in row if isinstance(c.value, str)}
    assert {"Ведомость составил", "Проверил", "Бухгалтер", "А.Б.Вовов", "В.Г.Дедов"} <= texts
    assert "Руководитель структурного подразделения" in texts


def test_no_volatile_functions_and_no_template_people(book):
    _, wb = book
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    assert "INDIRECT" not in cell.value and "OFFSET" not in cell.value
                    assert len(cell.value) < 1000
    ws = wb["Вед"]
    tns = [ws.cell(r, 1).value for r in range(15, ws.max_row + 1)]
    assert [v for v in tns if isinstance(v, int) and v > 99] == [2001, 2002, 2003]


def test_empty_people_list_still_builds(graphs):
    ws = build(graphs, VED_STANDARD, people=[])["Вед"]
    assert ws["O30"].value == "ИТОГО"
    assert all(ws.row_dimensions[r].hidden for r in range(15, 30))


def test_unknown_graph_label_is_an_error(graphs):
    with pytest.raises(ValueError, match="нет графика"):
        build(graphs, VED_STANDARD, people=[VedPerson(1, "X", "Y", "нет графика")])


def test_formulas_reference_only_existing_sheets(book):
    _, wb = book
    names = set(wb.sheetnames)
    for row in wb["Вед"].iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                for q, plain in re.findall(r"(?:'([^']+)'|([A-Za-zА-Яа-яЁё][A-Za-zА-Яа-яЁё0-9]*))!", cell.value):
                    ref = q or plain
                    assert ref in names, (cell.coordinate, ref)


def test_ved_includes_only_needed_schedules_and_extra_graphs(graphs):
    all_graphs = [*graphs, make_graph("1", {1: five_day}), make_graph("ОЖ", {1: lambda m: ["В"] * 31})]
    wb = build_ved_workbook(
        all_graphs,
        [VedPerson(2001, "Первый", "водитель", "2.1 / бригада 1")],
        variant=VED_DRIVERS,
        department="Автоколонна",
        year=2026,
        extra_graphs=["ОЖ"],
    )
    assert wb.sheetnames == ["условные обозначения", "календарь", "2.1_1", "2.1_2", "ОЖ", "Вед"]
