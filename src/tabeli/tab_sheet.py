"""Лист «Таб» — табель учёта рабочего времени (единый стандартный заводской шаблон).

Оформление берётся из обезличенного шаблона ``tab_template.xlsx`` (стандартная раскладка
95% подразделений ОАО «Доломит»: номер месяца в ``AB3``, календарные дни в ``AD3``,
колонки донорского дня «Д», сверхурочных, ночных, совмещения и работы в выходной день,
строго столбцы ``A…AL`` без дополнительных колонок справа).
На каждого человека две строки одинаковой высоты (``19.5`` pt): дни 1–15 и дни 16–31;
верхняя строка итогов — «дни», нижняя — «часы». После активных сотрудников добавляются
скрытые резервные блоки с готовыми формулами итогов.

Каждая ячейка дня подтягивает значение прямой формулой ``IF($AB$3=1,...,IF($AB$3=12,...))``
с отдельной вкладки нужного графика (``календарь``, ``2_1``, ``2.1_1``…), без каких-либо
служебных таблиц справа от табеля. Ночные часы (``AJ``) оставляются пустыми для ручного ввода.
"""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from copy import copy
from dataclasses import dataclass

from openpyxl.utils import get_column_letter as col_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.worksheet import Worksheet

from tabeli.graph_sheet import day_if_formula

MONTH_NAMES_RU = (
    "январь", "февраль", "март", "апрель", "май", "июнь",
    "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь",
)  # fmt: skip

FIRST_PERSON_ROW = 7
PROTO_BLOCK, PROTO_SUM_DAYS, PROTO_SUM_HOURS, PROTO_SIGN = 7, 9, 10, 12
TEMPLATE_COLS = 38  # A…AL
RESERVE_BLOCKS = 5  # скрытые пустые блоки под списком людей
ROW_HEIGHT = 19.5
DAY_COL_FIRST = 7  # G
MONTH_INPUT_COORD = "AB3"
MONTH_CELL, YEAR_CELL = "$AB$3", "$W$2"

# итоги стандартного заводского табеля (W…AL)
C_WORKED, C_IDLE, C_VACATION, C_UNPAID, C_TRIP = "W", "X", "Y", "Z", "AA"
C_SICK, C_DUTY, C_STUDY, C_ABSENT, C_DM = "AB", "AC", "AD", "AE", "AF"
C_OFF, C_DONOR, C_OVERTIME, C_NIGHT, C_COMBINE, C_WEEKEND_WORK = (
    "AG",
    "AH",
    "AI",
    "AJ",
    "AK",
    "AL",
)
SUM_COLS = tuple(range(23, 39))  # W…AL


@dataclass(frozen=True, slots=True)
class TabPerson:
    """Строка табеля: человек и его график."""

    tn: int
    fio: str
    position: str
    graph_label: str  # подпись графика или имя листа (пусто — график не назначен)
    hours_per_day: float = 8.0  # сколько часов считать за день неявки
    qualification: str = ""  # «Квалификационная категория» (разряд)
    category: str = ""  # «Категория» (Р — рабочий, С — служащий)


DEFAULT_HEAD_TITLE = "Руководитель структурного подразделения"


def _capture(ws: Worksheet, row: int):
    styles = [copy(ws.cell(row, c)._style) for c in range(1, TEMPLATE_COLS + 1)]
    return styles, ws.row_dimensions[row].height


def _apply(ws: Worksheet, row: int, proto) -> None:
    styles, height = proto
    for col, style in enumerate(styles, start=1):
        ws.cell(row, col)._style = copy(style)
    ws.row_dimensions[row].height = height


def _count(rng: str, code: str) -> str:
    return f'COUNTIF({rng},"{code}")'


def _write_tab_summary_formulas(ws: Worksheet, r: int, h: int, hours_per_day: float) -> None:
    """Проставляет формулы итоговых колонок ``W…AH`` для одного двухстрочного блока."""
    rng = f"$G{r}:$V{h}"
    ws[f"{C_WORKED}{r}"] = f'=COUNTIF({rng},">0")'
    ws[f"{C_WORKED}{h}"] = f"=SUM({rng})"
    ws[f"{C_IDLE}{r}"] = f"={_count(rng, 'П')}"
    ws[f"{C_VACATION}{r}"] = f"={_count(rng, 'О')}"
    ws[f"{C_UNPAID}{r}"] = f"={_count(rng, 'ОТ')}"
    ws[f"{C_TRIP}{r}"] = f"={_count(rng, 'К')}"
    ws[f"{C_SICK}{r}"] = f"={_count(rng, 'Б')}"
    ws[f"{C_DUTY}{r}"] = f"={_count(rng, 'Г')}"
    ws[f"{C_STUDY}{r}"] = f"={_count(rng, 'У')}+{_count(rng, 'ОУ')}+{_count(rng, 'УО')}"
    ws[f"{C_ABSENT}{r}"] = f"={_count(rng, 'ПР')}"
    ws[f"{C_DM}{r}"] = f"={_count(rng, 'ДМ')}"
    ws[f"{C_OFF}{r}"] = f"={_count(rng, 'В')}+{_count(rng, 'Вд')}"
    ws[f"{C_DONOR}{r}"] = f"={_count(rng, 'Д')}"
    for col in (C_IDLE, C_TRIP, C_DUTY, C_STUDY, C_DONOR):  # часы неявок — прямой формулой × ч/дн
        ws[f"{col}{h}"] = f"={col}{r}*{hours_per_day:g}"


def _init_person_block(
    ws: Worksheet,
    r: int,
    h: int,
    total_index: int,
    protos: Mapping[int, tuple],
    hours_per_day: float,
    *,
    hidden: bool,
) -> None:
    """Оформляет 2-строчный блок сотрудника (или скрытый резерв) с единой высотой и формулами."""
    _apply(ws, r, protos[PROTO_BLOCK])
    _apply(ws, h, protos[PROTO_BLOCK + 1])
    ws.row_dimensions[r].height = ROW_HEIGHT
    ws.row_dimensions[h].height = ROW_HEIGHT
    ws.row_dimensions[r].hidden = hidden
    ws.row_dimensions[h].hidden = hidden
    for col in range(1, 7):
        ws.merge_cells(start_row=r, start_column=col, end_row=h, end_column=col)
    ws.cell(r, 1, 1 if total_index == 0 else f"=A{r - 2}+1")
    _write_tab_summary_formulas(ws, r, h, hours_per_day)


def write_tab_sheet(
    ws: Worksheet,
    people: list[TabPerson],
    *,
    department: str,
    year: int,
    month: int,
    head_name: str,
    head_title: str = DEFAULT_HEAD_TITLE,
    author_name: str = "",
    extra_signers: Sequence[tuple[str, str]] = (),
    label_to_sheet: Mapping[str, str],
    reserve_blocks: int = RESERVE_BLOCKS,
) -> None:
    protos = {r: _capture(ws, r) for r in (PROTO_BLOCK, PROTO_BLOCK + 1, PROTO_SUM_DAYS,
                                           PROTO_SUM_HOURS, PROTO_SIGN)}  # fmt: skip
    ws.delete_rows(FIRST_PERSON_ROW, max(ws.max_row - FIRST_PERSON_ROW + 1, 6))
    if ws.max_column > TEMPLATE_COLS:
        ws.delete_cols(TEMPLATE_COLS + 1, ws.max_column - TEMPLATE_COLS)

    # ---- шапка (стандарт завода: месяц в AB3, календарные дни в AD3)
    ws["A2"] = f"Наименование структурного подразделения   {department}"
    ws["W2"] = year
    ws["W2"].number_format = '0" г."'
    ws["AA3"] = "в месяце"
    ws[MONTH_INPUT_COORD] = month
    months = ",".join(f'"{name}"' for name in MONTH_NAMES_RU)
    ws["Q2"] = f"=CHOOSE({MONTH_CELL},{months})"
    ws["AD3"] = f"=DAY(DATE({YEAR_CELL},{MONTH_CELL}+1,0))"
    ws["AE3"] = "календарных дней"
    for d in range(1, 16):  # номера дней — числа
        ws.cell(5, DAY_COL_FIRST + d - 1, d)
    for d in range(16, 32):
        ws.cell(6, DAY_COL_FIRST + d - 16, d)

    # ---- люди и скрытый резерв
    first_row = FIRST_PERSON_ROW
    reserve_count = max(reserve_blocks, 0)
    for index, person in enumerate(people):
        r = first_row + 2 * index
        h = r + 1  # строка часов
        _init_person_block(ws, r, h, index, protos, person.hours_per_day, hidden=False)
        ws.cell(r, 2, person.tn)
        ws.cell(r, 3, person.fio)
        ws.cell(r, 4, person.position)
        ws.cell(r, 5, person.qualification or None)
        ws.cell(r, 6, person.category or None)

        # дни месяца — прямой формулой с отдельной вкладки графика (или пусто)
        sheet_name = label_to_sheet.get(person.graph_label, "") if person.graph_label else ""
        for d in range(1, 32):
            row = r if d <= 15 else h
            col = DAY_COL_FIRST + (d - 1 if d <= 15 else d - 16)
            ws.cell(row, col).value = day_if_formula(MONTH_CELL, sheet_name, d) if sheet_name else None

    for res_offset in range(reserve_count):
        total_index = len(people) + res_offset
        r = first_row + 2 * total_index
        h = r + 1
        _init_person_block(ws, r, h, total_index, protos, 8.0, hidden=True)

    # ---- итоги внизу и подписи
    total_blocks = len(people) + reserve_count
    last_row = first_row + 2 * total_blocks - 1
    sum_days_row = max(last_row + 1, first_row)
    sum_hours_row = sum_days_row + 1
    _apply(ws, sum_days_row, protos[PROTO_SUM_DAYS])
    _apply(ws, sum_hours_row, protos[PROTO_SUM_HOURS])
    for row, title in ((sum_days_row, "Сумма в днях"), (sum_hours_row, "Сумма в часах")):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        ws.cell(row, 1, title)
    if total_blocks > 0:
        for col in SUM_COLS:
            letter = col_letter(col)
            rng = f"{letter}${first_row}:{letter}${last_row}"
            for row, parity in ((sum_days_row, 1), (sum_hours_row, 0)):
                ws.cell(row, col, f"=SUMPRODUCT(--(MOD(ROW({rng}),2)={parity}),{rng})")

    resolved_head_title = head_title.strip() or DEFAULT_HEAD_TITLE
    sign_lines: list[tuple[str, str]] = [(resolved_head_title, head_name.strip())]
    for role, name in extra_signers:
        role_clean, name_clean = role.strip(), name.strip()
        if role_clean or name_clean:
            sign_lines.append((role_clean, name_clean))
    sign_lines.append(("Табель составил", author_name.strip()))

    last_sign_row = sum_hours_row + 2
    for idx, (role, name) in enumerate(sign_lines):
        row = sum_hours_row + 2 + 2 * idx
        _apply(ws, row, protos[PROTO_SIGN])
        ws.cell(row, 3, role or None)
        ws.cell(row, 13, "_" * 36)
        ws.cell(row, 26, f"/ {name} /" if name else "/" + " " * 20 + "/")
        last_sign_row = row

    # ---- проверка ввода месяца
    month_validation = DataValidation(
        type="whole", operator="between", formula1="1", formula2="12", showErrorMessage=True,
        errorTitle="Месяц", error="Номер месяца — число от 1 до 12.",
    )  # fmt: skip
    month_validation.add(MONTH_INPUT_COORD)
    ws.add_data_validation(month_validation)

    # ---- печать
    ws.print_area = f"A1:{C_WEEKEND_WORK}{last_sign_row}"
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
