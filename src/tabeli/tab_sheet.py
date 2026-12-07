"""Лист «Таб» — табель учёта рабочего времени.

Оформление берётся из шаблона (tab_template.xlsx, снят с образца Табель 7). На каждого
человека две строки: дни 1–15 и дни 16–31; верхняя строка — «дни», нижняя — «часы».

Как работают формулы (по сравнению с образцами они упрощены и исправлены):

* день подтягивается одной короткой формулой ``INDEX`` из листа «графики» по номеру
  строки в служебной ячейке (вместо длинной цепочки из 12 вложенных ``IF``);
* график и бригада человека — один выпадающий список в колонке AQ;
* «дни явок» считает все дни с часами > 0 (в образцах — только 5, 7, 7,5 и 8 часов, поэтому
  у сменщиков итог был неверным);
* часы неявок = дни × «часов в день» человека (в образцах везде жёстко ×8, а у части
  людей вручную поправлено на 7,5);
* ночные часы берутся из графика и не считаются за дни, перекрытые неявкой;
* колонка «МО» считает код «МО» (в образцах ошибочно считалась учёба).
"""

from __future__ import annotations

from copy import copy
from dataclasses import dataclass

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as col_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.worksheet import Worksheet

from tabeli.graph_sheet import (
    COL_DAY1,
    COL_NIGHT1,
    FIRST_DATA_ROW,
    GRAPH_SHEET,
    LISTS_SHEET,
)

MONTH_NAMES_RU = (
    "январь", "февраль", "март", "апрель", "май", "июнь",
    "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь",
)  # fmt: skip

FIRST_PERSON_ROW = 7
# строки-прототипы в шаблоне
PROTO_BLOCK, PROTO_SUM_DAYS, PROTO_SUM_HOURS, PROTO_SIGN = 7, 9, 10, 12
TEMPLATE_COLS = 43  # A…AQ
DAY_COL_FIRST = 7  # G
MONTH_CELL, YEAR_CELL, CAL_DAYS_CELL = "$AA$3", "$W$2", "$AC$3"

# итоги (колонки как в Табель 7)
C_WORKED, C_IDLE, C_VACATION, C_UNPAID, C_TRIP = "W", "X", "Y", "Z", "AA"
C_SICK, C_DUTY, C_STUDY, C_MO, C_ABSENT, C_DM = "AB", "AC", "AD", "AE", "AF", "AG"
C_DONOR = "AH"  # «Д» — донорские дни (в образцах есть не у всех, добавлена по решению заказчика)
C_OFF, C_NIGHT, C_TOTAL, C_EXTRA_OFF = "AI", "AJ", "AO", "AP"
# служебные колонки справа от печатной области
C_LABEL, C_HPD, C_ROW, C_CONTROL = "AR", "AS", "AT", "AU"
SUM_COLS = range(23, 43)  # W…AP

_THIN = Side(style="thin", color="808080")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
_HELPER_FILL = PatternFill("solid", fgColor="F2F2F2")
_SERVICE_FONT = Font(name="Calibri", size=8)


@dataclass(frozen=True, slots=True)
class TabPerson:
    """Строка табеля: человек и его график."""

    tn: int
    fio: str
    position: str
    graph_label: str  # подпись из списка «график / бригада» (пусто — график не назначен)
    hours_per_day: float = 8.0  # сколько часов считать за день неявки
    qualification: str = ""  # «Квалификационная категория»
    category: str = ""  # «Категория» (Р — рабочий, С — служащий)


def _capture(ws: Worksheet, row: int):
    styles = [copy(ws.cell(row, c)._style) for c in range(1, TEMPLATE_COLS + 1)]
    return styles, ws.row_dimensions[row].height


def _apply(ws: Worksheet, row: int, proto) -> None:
    styles, height = proto
    for col, style in enumerate(styles, start=1):
        ws.cell(row, col)._style = copy(style)
    ws.row_dimensions[row].height = height


def _service_style(cell, *, editable: bool) -> None:
    cell.font = _SERVICE_FONT
    cell.border = _BOX
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.fill = _INPUT_FILL if editable else _HELPER_FILL


def _count(rng: str, code: str) -> str:
    return f'COUNTIF({rng},"{code}")'


def write_tab_sheet(
    ws: Worksheet,
    people: list[TabPerson],
    *,
    department: str,
    year: int,
    month: int,
    head_name: str,
    graph_last_row: int,
    label_count: int,
) -> None:
    graph_keys = f"{GRAPH_SHEET}!$A${FIRST_DATA_ROW}:$A${graph_last_row}"
    day_first, day_last = col_letter(COL_DAY1), col_letter(COL_DAY1 + 30)
    night_first, night_last = col_letter(COL_NIGHT1), col_letter(COL_NIGHT1 + 30)
    days_rng = f"{GRAPH_SHEET}!${day_first}${FIRST_DATA_ROW}:${day_last}${graph_last_row}"
    night_rng = f"{GRAPH_SHEET}!${night_first}${FIRST_DATA_ROW}:${night_last}${graph_last_row}"

    protos = {r: _capture(ws, r) for r in (PROTO_BLOCK, PROTO_BLOCK + 1, PROTO_SUM_DAYS,
                                           PROTO_SUM_HOURS, PROTO_SIGN)}  # fmt: skip
    ws.delete_rows(FIRST_PERSON_ROW, 6)

    # ---- шапка
    ws["A2"] = f"Наименование структурного подразделения   {department}"
    ws["W2"] = year
    ws["W2"].number_format = '0" г."'
    ws["AA3"] = month
    months = ",".join(f'"{name}"' for name in MONTH_NAMES_RU)
    ws["Q2"] = f"=CHOOSE({MONTH_CELL},{months})"
    ws["AC3"] = f"=DAY(DATE({YEAR_CELL},{MONTH_CELL}+1,0))"
    for d in range(1, 16):  # номера дней — числа (в образце бывают текстом)
        ws.cell(5, DAY_COL_FIRST + d - 1, d)
    for d in range(16, 32):
        ws.cell(6, DAY_COL_FIRST + d - 16, d)
    ws[f"{C_TOTAL}6"] = "всего дней"  # в образцах колонка без заголовка
    ws[f"{C_TOTAL}6"]._style = copy(ws[f"{C_EXTRA_OFF}6"]._style)  # noqa: SLF001
    for col, text in (
        (C_LABEL, "График / бригада (выбрать из списка)"),
        (C_HPD, "Часов в день (для неявок)"),
        (C_ROW, "Строка графика (служебная)"),
        (C_CONTROL, "Контроль"),
    ):
        ws.merge_cells(f"{col}4:{col}6")
        ws[f"{col}4"] = text
        _service_style(ws[f"{col}4"], editable=False)
        for r in (5, 6):
            _service_style(ws[f"{col}{r}"], editable=False)
    for col, width in ((C_LABEL, 20), (C_HPD, 7), (C_ROW, 7), (C_CONTROL, 24)):
        ws.column_dimensions[col].width = width
    ws.column_dimensions["AQ"].width = 2

    # ---- люди
    first_row = FIRST_PERSON_ROW
    for index, person in enumerate(people):
        r = first_row + 2 * index
        _apply(ws, r, protos[PROTO_BLOCK])
        _apply(ws, r + 1, protos[PROTO_BLOCK + 1])
        for col in range(1, 7):
            ws.merge_cells(start_row=r, start_column=col, end_row=r + 1, end_column=col)
        ws.cell(r, 1, 1 if index == 0 else f"=A{r - 2}+1")
        ws.cell(r, 2, person.tn)
        ws.cell(r, 3, person.fio)
        ws.cell(r, 4, person.position)
        ws.cell(r, 5, person.qualification or None)
        ws.cell(r, 6, person.category or None)

        # служебные ячейки
        for col in (C_LABEL, C_HPD, C_ROW, C_CONTROL):
            ws.merge_cells(f"{col}{r}:{col}{r + 1}")
            for rr in (r, r + 1):
                _service_style(ws[f"{col}{rr}"], editable=col in (C_LABEL, C_HPD))
        ws[f"{C_LABEL}{r}"] = person.graph_label or None
        ws[f"{C_HPD}{r}"] = person.hours_per_day
        ws[f"{C_ROW}{r}"] = f'=IFERROR(MATCH(${C_LABEL}{r}&"|"&{MONTH_CELL},{graph_keys},0),0)'
        ws[f"{C_CONTROL}{r}"] = (
            f'=IF(${C_LABEL}{r}="","график не выбран",'
            f'IF(${C_ROW}{r}=0,"нет графика на этот месяц",'
            f"IF(${C_TOTAL}{r}<>{CAL_DAYS_CELL},"
            f'"дней в табеле "&${C_TOTAL}{r}&" из "&{CAL_DAYS_CELL},"")))'
        )
        ws[f"{C_CONTROL}{r}"].font = Font(name="Calibri", size=8, color="C00000")

        # дни месяца
        for d in range(1, 32):
            row = r if d <= 15 else r + 1
            col = DAY_COL_FIRST + (d - 1 if d <= 15 else d - 16)
            header = f"{col_letter(col)}${5 if d <= 15 else 6}"
            cell = f"INDEX({days_rng},${C_ROW}{r},{d})"
            ws.cell(
                row, col
            ).value = f'=IF(OR(${C_ROW}{r}=0,{header}>{CAL_DAYS_CELL}),"",IF({cell}="","",{cell}))'

        # итоги
        rng = f"$G{r}:$V{r + 1}"
        h = r + 1  # строка часов
        ws[f"{C_WORKED}{r}"] = f'=COUNTIF({rng},">0")'
        ws[f"{C_WORKED}{h}"] = f"=SUM({rng})"
        ws[f"{C_IDLE}{r}"] = f"={_count(rng, 'П')}"
        ws[f"{C_VACATION}{r}"] = f"={_count(rng, 'О')}"
        ws[f"{C_UNPAID}{r}"] = f"={_count(rng, 'ОТ')}"
        ws[f"{C_TRIP}{r}"] = f"={_count(rng, 'К')}"
        ws[f"{C_SICK}{r}"] = f"={_count(rng, 'Б')}"
        ws[f"{C_DUTY}{r}"] = f"={_count(rng, 'Г')}"
        ws[f"{C_STUDY}{r}"] = f"={_count(rng, 'У')}+{_count(rng, 'ОУ')}"
        ws[f"{C_MO}{r}"] = f"={_count(rng, 'МО')}"
        ws[f"{C_ABSENT}{r}"] = f"={_count(rng, 'ПР')}"
        ws[f"{C_DM}{r}"] = f"={_count(rng, 'ДМ')}"
        ws[f"{C_DONOR}{r}"] = f"={_count(rng, 'Д')}"
        ws[f"{C_OFF}{r}"] = f"={_count(rng, 'В')}+{_count(rng, 'Вд')}"
        ws[f"{C_EXTRA_OFF}{r}"] = f"={_count(rng, 'Вд')}"
        for col in (C_IDLE, C_TRIP, C_DUTY, C_STUDY, C_MO):  # часы неявок
            ws[f"{col}{h}"] = f"={col}{r}*${C_HPD}{r}"
        ws[f"{C_NIGHT}{h}"] = (
            f"=IF(${C_ROW}{r}=0,0,"
            f"SUMPRODUCT(--ISNUMBER($G{r}:$U{r}),"
            f"INDEX({night_rng},${C_ROW}{r},1):INDEX({night_rng},${C_ROW}{r},15))"
            f"+SUMPRODUCT(--ISNUMBER($G{h}:$V{h}),"
            f"INDEX({night_rng},${C_ROW}{r},16):INDEX({night_rng},${C_ROW}{r},31)))"
        )
        ws[f"{C_TOTAL}{r}"] = f"=SUM({C_WORKED}{r}:{C_NIGHT}{r})"  # W…AJ, включая «Д»

    # ---- итоги внизу и подпись
    last_row = first_row + 2 * len(people) - 1
    sum_days_row = last_row + 1
    sum_hours_row = last_row + 2
    sign_row = last_row + 4
    _apply(ws, sum_days_row, protos[PROTO_SUM_DAYS])
    _apply(ws, sum_hours_row, protos[PROTO_SUM_HOURS])
    _apply(ws, sign_row, protos[PROTO_SIGN])
    for row, title in ((sum_days_row, "Сумма в днях"), (sum_hours_row, "Сумма в часах")):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        ws.cell(row, 1, title)
    if people:
        for col in SUM_COLS:
            letter = col_letter(col)
            rng = f"{letter}${first_row}:{letter}${last_row}"
            for row, parity in ((sum_days_row, 1), (sum_hours_row, 0)):
                ws.cell(row, col, f"=SUMPRODUCT(--(MOD(ROW({rng}),2)={parity}),{rng})")
    ws.cell(sign_row, 3, "Руководитель структурного подразделения")
    ws.cell(sign_row, 13, "_" * 36)
    ws.cell(sign_row, 26, f"/ {head_name} /" if head_name else "/" + " " * 20 + "/")

    # ---- проверка данных
    if people:
        label_validation = DataValidation(
            type="list",
            formula1=f"={LISTS_SHEET}!$A$2:$A${max(label_count + 1, 2)}",
            allow_blank=True,
            showErrorMessage=True,
            errorTitle="График / бригада",
            error="Выберите значение из списка (лист «списки»).",
        )
        hours_validation = DataValidation(
            type="decimal", operator="between", formula1="0", formula2="24", allow_blank=False
        )
        label_validation.add(f"{C_LABEL}{first_row}:{C_LABEL}{last_row}")
        hours_validation.add(f"{C_HPD}{first_row}:{C_HPD}{last_row}")
        ws.add_data_validation(label_validation)
        ws.add_data_validation(hours_validation)
    month_validation = DataValidation(
        type="whole", operator="between", formula1="1", formula2="12", showErrorMessage=True,
        errorTitle="Месяц", error="Номер месяца — число от 1 до 12.",
    )  # fmt: skip
    month_validation.add("AA3")
    ws.add_data_validation(month_validation)

    # ---- печать
    ws.print_area = f"A1:AP{sign_row}"
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
