"""Листы «графики» и «списки» внутри книги.

Все графики и бригады лежат на одном листе «графики»: одна строка = одна бригада в
одном месяце. Слева часы/коды по дням (31 колонка), справа ночные часы по тем же дням.
Лист «Таб» находит нужную строку по ключу «<график / бригада>|<месяц>», поэтому смена
бригады человеку — это выбор другого значения из списка в одной ячейке.
"""

from __future__ import annotations

import calendar
from dataclasses import dataclass

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from tabeli.graph_model import Brigade, Graph

GRAPH_SHEET = "графики"
LISTS_SHEET = "списки"

FIRST_DATA_ROW = 5
COL_KEY, COL_GRAPH, COL_BRIGADE, COL_MONTH = 1, 2, 3, 4
COL_DAY1 = 5  # E: часы/коды, 31 колонка (E…AI)
COL_CAL_DAYS, COL_WORK_DAYS, COL_HOURS, COL_NIGHT_SUM = 36, 37, 38, 39  # AJ…AM
COL_NIGHT1 = 41  # AO: ночные часы, 31 колонка (AO…BS)

_THIN = Side(style="thin", color="999999")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_FONT = Font(name="Calibri", size=9)
_HEADER_FONT = Font(name="Calibri", size=9, bold=True)
_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_OFF_FILL = PatternFill("solid", fgColor="E7E6E6")
_NIGHT_FILL = PatternFill("solid", fgColor="DDEBF7")
_HEADER_FILL = PatternFill("solid", fgColor="F2F2F2")


@dataclass(frozen=True, slots=True)
class LabelEntry:
    """Строка выпадающего списка: подпись и откуда она взята."""

    label: str
    graph: Graph
    brigade: Brigade


def _fingerprint(brigade: Brigade) -> tuple:
    """Все дни бригады (код, часы, ночные): одинаковые листы из разных файлов совпадут."""
    return tuple(
        tuple((d.code, d.hours, d.night) for d in brigade.months[m]) for m in sorted(brigade.months)
    )


def graph_label_table(graphs: list[Graph]) -> list[LabelEntry]:
    """Подписи «график / бригада» для всех бригад всех графиков.

    * график с одной бригадой подписывается просто названием, с несколькими —
      «2.1 / бригада 2»;
    * одинаковые листы из разных файлов (например «2_1» в двух табелях) — одна запись;
    * одинаковое название при разных данных получает суффикс «[имя файла]».
    """
    entries: list[LabelEntry] = []
    seen_data: set[tuple] = set()
    used: set[str] = set()
    for graph in graphs:
        for brigade in graph.brigades:
            key = (graph.name, brigade.number, _fingerprint(brigade))
            if key in seen_data:
                continue
            seen_data.add(key)
            label = (
                graph.name
                if len(graph.brigades) == 1
                else (f"{graph.name} / бригада {brigade.number}")
            )
            if label in used:
                label = f"{label} [{graph.source.stem}]"
            counter = 2
            base = label
            while label in used:
                label = f"{base} ({counter})"
                counter += 1
            used.add(label)
            entries.append(LabelEntry(label, graph, brigade))
    return entries


def _style(cell, *, font=_FONT, fill=None, align=_CENTER) -> None:
    cell.font = font
    cell.border = _BORDER
    cell.alignment = align
    if fill is not None:
        cell.fill = fill


def write_graph_sheets(wb: Workbook, entries: list[LabelEntry], year: int) -> int:
    """Создать листы «графики» и «списки». Возвращает номер последней строки данных."""
    ws = wb.create_sheet(GRAPH_SHEET)
    ws["A1"] = f"Графики работы на {year} г."
    ws["A1"].font = Font(name="Calibri", size=12, bold=True)
    ws["A2"] = (
        "Одна строка — одна бригада в одном месяце: часы или код (В, Вд) по дням; справа — "
        "ночные часы по тем же дням. Лист «Таб» читает эти строки, структуру не менять."
    )
    ws["A2"].font = Font(name="Calibri", size=9, italic=True)

    headers = {
        COL_KEY: "Ключ", COL_GRAPH: "График", COL_BRIGADE: "Бри-гада", COL_MONTH: "Мес.",
        COL_CAL_DAYS: "Кал. дней", COL_WORK_DAYS: "Раб. дней", COL_HOURS: "Часов",
        COL_NIGHT_SUM: "Ночных",
    }  # fmt: skip
    for col, text in headers.items():
        ws.merge_cells(start_row=3, start_column=col, end_row=4, end_column=col)
        ws.cell(3, col, text)
        _style(ws.cell(3, col), font=_HEADER_FONT, fill=_HEADER_FILL)
        _style(ws.cell(4, col), fill=_HEADER_FILL)
    ws.cell(3, COL_DAY1, "Часы / коды по дням месяца")
    ws.merge_cells(start_row=3, start_column=COL_DAY1, end_row=3, end_column=COL_DAY1 + 30)
    ws.cell(3, COL_NIGHT1, "Ночные часы по дням месяца")
    ws.merge_cells(start_row=3, start_column=COL_NIGHT1, end_row=3, end_column=COL_NIGHT1 + 30)
    for first in (COL_DAY1, COL_NIGHT1):
        _style(ws.cell(3, first), font=_HEADER_FONT, fill=_HEADER_FILL)
        for day in range(1, 32):
            ws.cell(4, first + day - 1, day)
            _style(ws.cell(4, first + day - 1), font=_HEADER_FONT, fill=_HEADER_FILL)

    row = FIRST_DATA_ROW
    for entry in entries:
        for month in sorted(entry.brigade.months):
            days = entry.brigade.months[month]
            ws.cell(row, COL_KEY, f"{entry.label}|{month}")
            ws.cell(row, COL_GRAPH, entry.graph.name)
            ws.cell(row, COL_BRIGADE, entry.brigade.number)
            ws.cell(row, COL_MONTH, month)
            for index, day in enumerate(days):
                cell = ws.cell(row, COL_DAY1 + index)
                if day.hours is not None:
                    cell.value = day.hours
                elif day.code is not None:
                    cell.value = day.code
                if day.is_off:
                    cell.fill = _OFF_FILL
                if day.night is not None:
                    night_cell = ws.cell(row, COL_NIGHT1 + index, day.night)
                    night_cell.fill = _NIGHT_FILL
            ws.cell(row, COL_CAL_DAYS, calendar.monthrange(year, month)[1])
            first_day, last_day = get_column_letter(COL_DAY1), get_column_letter(COL_DAY1 + 30)
            first_night = get_column_letter(COL_NIGHT1)
            last_night = get_column_letter(COL_NIGHT1 + 30)
            ws.cell(row, COL_WORK_DAYS, f'=COUNTIF({first_day}{row}:{last_day}{row},">0")')
            ws.cell(row, COL_HOURS, f"=SUM({first_day}{row}:{last_day}{row})")
            ws.cell(row, COL_NIGHT_SUM, f"=SUM({first_night}{row}:{last_night}{row})")
            for col in [*range(1, COL_NIGHT_SUM + 1), *range(COL_NIGHT1, COL_NIGHT1 + 31)]:
                cell = ws.cell(row, col)  # заливку (выходные, ночные) не трогаем
                cell.font, cell.border, cell.alignment = _FONT, _BORDER, _CENTER
            ws.cell(row, COL_KEY).font = Font(name="Calibri", size=8, color="808080")
            row += 1
    last_row = max(row - 1, FIRST_DATA_ROW)

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 6
    ws.column_dimensions["D"].width = 5
    for col in list(range(COL_DAY1, COL_DAY1 + 31)) + list(range(COL_NIGHT1, COL_NIGHT1 + 31)):
        ws.column_dimensions[get_column_letter(col)].width = 4.3
    for col in range(COL_CAL_DAYS, COL_NIGHT_SUM + 1):
        ws.column_dimensions[get_column_letter(col)].width = 7
    ws.column_dimensions[get_column_letter(COL_NIGHT_SUM + 1)].width = 2
    ws.freeze_panes = ws.cell(FIRST_DATA_ROW, COL_DAY1)

    lists = wb.create_sheet(LISTS_SHEET)
    lists["A1"] = "График / бригада"
    lists["A1"].font = _HEADER_FONT
    lists["C1"] = "Список для выпадающего меню в колонке «График / бригада» листа «Таб»."
    lists["C1"].font = Font(name="Calibri", size=9, italic=True)
    for index, entry in enumerate(entries, start=2):
        lists.cell(index, 1, entry.label)
    lists.column_dimensions["A"].width = 32
    return last_row
