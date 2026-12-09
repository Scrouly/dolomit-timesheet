"""Отдельные вкладки графиков внутри выходной книги Excel.

Вместо общей таблицы «графики» каждый нужный этой книге график (и все бригады
используемого сменного графика) записывается на отдельную вкладку — в привычном
для завода 16-строчном виде:

* ``календарь`` — пятидневка (график №1);
* ``2_1``, ``2_2``, ``2_3``, ``2_4``, ``2.1_1``…``2.1_4``, ``4_1``, ``4_2`` — бригады сменных графиков;
* ``1л``, ``1з``, ``1и``, ``ОЖ`` и т. п. — однобригадные и специальные графики.

Ячейки дней в «Таб» и «Вед» ссылаются на эти вкладки прямой заводской формулой
``=IF($AB$3=1,календарь!$B$5,...,IF($AB$3=12,календарь!$B$16))))))))))))``.
"""

from __future__ import annotations

import calendar
import re
from collections.abc import Iterable, Sequence
from dataclasses import dataclass

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from tabeli.graph_model import MONTH_NAMES, Brigade, Graph, schedule_tier

DAY_COUNT = 31
FIRST_MONTH_ROW = 5
MAX_SHEET_TITLE_LEN = 31
_INVALID_SHEET_CHARS_RE = re.compile(r"[:\\/?*\[\]]")
_SIMPLE_SHEET_NAME_RE = re.compile(r"^[A-Za-zА-Яа-яЁё][A-Za-zА-Яа-яЁё0-9]*$")
_RESERVED_SHEET_NAMES = frozenset({"таб", "вед", "условные обозначения"})

_THIN = Side(style="thin", color="808080")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_TITLE_FONT = Font(name="Calibri", size=11, bold=True)
_HEADER_FONT = Font(name="Calibri", size=9, bold=True)
_FONT = Font(name="Calibri", size=9)
_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_LEFT = Alignment(horizontal="left", vertical="center")
_HEADER_FILL = PatternFill("solid", fgColor="F2F2F2")
_OFF_FILL = PatternFill("solid", fgColor="E7E6E6")


@dataclass(frozen=True, slots=True)
class LabelEntry:
    """Строка графика: подпись в программе, имя вкладки в Excel и исходные данные."""

    label: str
    graph: Graph
    brigade: Brigade
    sheet_name: str = ""


def _fingerprint(brigade: Brigade) -> tuple:
    """Подневный отпечаток (код, часы) без ночных — на 16-строчной вкладке выводятся только смены."""
    return tuple(
        tuple((d.code, d.hours) for d in brigade.months[m]) for m in sorted(brigade.months)
    )


def _sanitize_sheet_title(raw: str, used: set[str]) -> str:
    """Привести имя вкладки к требованиям Excel (<= 31 символ, без : \\ / ? * [ ], уникально)."""
    cleaned = raw.replace("[", "(").replace("]", ")")
    cleaned = _INVALID_SHEET_CHARS_RE.sub("_", cleaned).strip().strip("'")
    if not cleaned or cleaned.lower() in _RESERVED_SHEET_NAMES:
        cleaned = f"гр_{cleaned}" if cleaned else "график"
    base = cleaned[:MAX_SHEET_TITLE_LEN]
    candidate = base
    counter = 2
    while candidate.lower() in used:
        suffix = f" ({counter})"
        candidate = base[: MAX_SHEET_TITLE_LEN - len(suffix)] + suffix
        counter += 1
    used.add(candidate.lower())
    return candidate


def brigade_sheet_name(graph: Graph, brigade: Brigade) -> str:
    """Каноническое имя вкладки в Excel по образцу завода («календарь», «2_1», «1л»…)."""
    if graph.name.lower() in ("1", "календарь") and len(graph.brigades) == 1:
        return "календарь"
    if len(graph.brigades) == 1:
        return graph.name
    return f"{graph.name}_{brigade.number}"


def graph_label_table(graphs: list[Graph]) -> list[LabelEntry]:
    """Таблица графиков и бригад с подписями и уникальными именами вкладок Excel."""
    indexed: list[tuple[int, LabelEntry]] = []
    seen_data: set[tuple] = set()
    used_labels: set[str] = set()
    used_sheets: set[str] = set()

    ordered_graphs = sorted(
        enumerate(graphs), key=lambda ig: (schedule_tier(ig[1]), "копия" in ig[1].source.stem.lower())
    )
    for position, graph in ordered_graphs:
        for brigade in graph.brigades:
            key = (graph.name, brigade.number, _fingerprint(brigade))
            if key in seen_data:
                continue
            seen_data.add(key)

            label = (
                graph.name
                if len(graph.brigades) == 1
                else f"{graph.name} / бригада {brigade.number}"
            )
            base_sheet = brigade_sheet_name(graph, brigade)
            if label in used_labels:
                label = f"{label} [{graph.source.stem}]"
                if base_sheet != "календарь":
                    base_sheet = f"{base_sheet} ({graph.source.stem})"
            counter = 2
            base_label = label
            while label in used_labels:
                label = f"{base_label} ({counter})"
                counter += 1
            used_labels.add(label)

            sheet_name = _sanitize_sheet_title(base_sheet, used_sheets)
            indexed.append((position, LabelEntry(label, graph, brigade, sheet_name=sheet_name)))

    indexed.sort(key=lambda pe: pe[0])
    return [entry for _, entry in indexed]


def find_label_entry(entries: Sequence[LabelEntry], label_or_sheet: str) -> LabelEntry | None:
    """Найти запись графика по подписи (``2.1 / бригада 1``) или имени листа (``2.1_1``, ``календарь``)."""
    needle = label_or_sheet.strip()
    if not needle:
        return None
    for e in entries:
        if e.label == needle or e.sheet_name == needle:
            return e
    low = needle.lower()
    for e in entries:
        if e.label.lower() == low or e.sheet_name.lower() == low:
            return e
    return None


def _is_calendar_entry(entry: LabelEntry) -> bool:
    return entry.sheet_name.lower() == "календарь"


def select_book_entries(
    entries: Sequence[LabelEntry],
    used_labels: Iterable[str],
    extra_graphs: Iterable[str] = (),
    *,
    include_calendar: bool = True,
) -> list[LabelEntry]:
    """Отобрать только нужные конкретной книге вкладки графиков.

    1. Включается ``календарь`` (график №1), если он есть среди графиков.
    2. По всем используемым подписям и ``extra_graphs`` подтягиваются сами графики —
       причём для многобригадного графика добавляются ВСЕ его бригады (например,
       ``2_1..2_4``), чтобы они были под рукой в одной книге.
    """
    chosen_graphs: set[int] = set()
    chosen_entries: set[int] = set()

    if include_calendar:
        for e in entries:
            if _is_calendar_entry(e):
                chosen_entries.add(id(e))
                chosen_graphs.add(id(e.graph))
                break

    for raw in used_labels:
        entry = find_label_entry(entries, raw)
        if entry is not None:
            chosen_entries.add(id(entry))
            chosen_graphs.add(id(entry.graph))

    for raw_extra in extra_graphs:
        needle = raw_extra.strip()
        if not needle:
            continue
        entry = find_label_entry(entries, needle)
        if entry is not None:
            chosen_entries.add(id(entry))
            chosen_graphs.add(id(entry.graph))
            continue
        low = needle.lower()
        for e in entries:
            if e.graph.name.lower() == low:
                chosen_entries.add(id(e))
                chosen_graphs.add(id(e.graph))

    if not chosen_graphs and not chosen_entries:
        return list(entries)

    selected: list[LabelEntry] = []
    seen_sheets: set[str] = set()
    for e in entries:
        if _is_calendar_entry(e) and (id(e) in chosen_entries or id(e.graph) in chosen_graphs):
            selected.append(e)
            seen_sheets.add(e.sheet_name)
    for e in entries:
        if e.sheet_name in seen_sheets:
            continue
        if id(e) in chosen_entries or id(e.graph) in chosen_graphs:
            selected.append(e)
            seen_sheets.add(e.sheet_name)
    return selected


def day_if_formula(month_cell: str, sheet_name: str, day: int) -> str:
    """Штатная заводская формула дня: ``=IF($AB$3=1,календарь!$B$5,...,IF($AB$3=12,...))``."""
    if _SIMPLE_SHEET_NAME_RE.fullmatch(sheet_name):
        ref = sheet_name
    else:
        escaped = sheet_name.replace("'", "''")
        ref = f"'{escaped}'"
    col = get_column_letter(1 + day)
    parts = [f"IF({month_cell}={m},{ref}!${col}${FIRST_MONTH_ROW + m - 1}" for m in range(1, 13)]
    return "=" + ",".join(parts) + (")" * 12)


def _style(cell, *, font=_FONT, fill=None, align=_CENTER) -> None:
    cell.font = font
    cell.border = _BORDER
    cell.alignment = align
    if fill is not None:
        cell.fill = fill


def _write_single_schedule_sheet(ws, entry: LabelEntry, year: int) -> None:
    """Оформить одну вкладку графика по заводскому 16-строчному формату (строки 5–16)."""
    if entry.sheet_name == "календарь":
        ws["A1"] = f"График №1 работы на {year} г."
    else:
        ws["A1"] = f"График №{entry.sheet_name} работы на {year} г."
    ws["A1"].font = _TITLE_FONT

    ws.merge_cells("A3:A4")
    ws["A3"] = "Месяц"
    _style(ws["A3"], font=_HEADER_FONT, fill=_HEADER_FILL)
    _style(ws["A4"], fill=_HEADER_FILL)

    ws.merge_cells("B3:AF3")
    ws["B3"] = "числа"
    _style(ws["B3"], font=_HEADER_FONT, fill=_HEADER_FILL)
    for day in range(1, DAY_COUNT + 1):
        cell = ws.cell(4, 1 + day, day)
        _style(cell, font=_HEADER_FONT, fill=_HEADER_FILL)

    ws.merge_cells("AG3:AG4")
    ws["AG3"] = "Календарные дни"
    _style(ws["AG3"], font=_HEADER_FONT, fill=_HEADER_FILL)
    _style(ws["AG4"], fill=_HEADER_FILL)

    for col, top_txt, bot_txt in (
        (34, "Отработано", "дней"),
        (35, "Всего", "часов"),
        (36, "Выходные", "дней"),
    ):
        ws.cell(3, col, top_txt)
        ws.cell(4, col, bot_txt)
        _style(ws.cell(3, col), font=_HEADER_FONT, fill=_HEADER_FILL)
        _style(ws.cell(4, col), font=_HEADER_FONT, fill=_HEADER_FILL)

    for month in range(1, 13):
        row = FIRST_MONTH_ROW + month - 1
        ws.cell(row, 1, MONTH_NAMES[month - 1])
        _style(ws.cell(row, 1), font=_HEADER_FONT, align=_LEFT)

        days = entry.brigade.months.get(month, ())
        for idx in range(DAY_COUNT):
            cell = ws.cell(row, 2 + idx)
            _style(cell)
            if idx < len(days):
                day = days[idx]
                if day.hours is not None:
                    cell.value = day.hours
                elif day.code is not None:
                    cell.value = day.code
                if day.is_off:
                    cell.fill = _OFF_FILL

        ws.cell(row, 33, calendar.monthrange(year, month)[1])
        ws.cell(row, 34, f'=COUNTIF($B{row}:$AF{row},">0")')
        ws.cell(row, 35, f"=SUM($B{row}:$AF{row})")
        ws.cell(row, 36, f'=COUNTIF($B{row}:$AF{row},"В")+COUNTIF($B{row}:$AF{row},"Вд")')
        for col in range(33, 37):
            _style(ws.cell(row, col))

    total_row = FIRST_MONTH_ROW + 12  # строка 17
    ws.cell(total_row, 1, "Итого за год")
    _style(ws.cell(total_row, 1), font=_HEADER_FONT, align=_LEFT, fill=_HEADER_FILL)
    for col in range(33, 37):
        letter = get_column_letter(col)
        ws.cell(total_row, col, f"=SUM({letter}5:{letter}16)")
        _style(ws.cell(total_row, col), font=_HEADER_FONT, fill=_HEADER_FILL)

    ws.column_dimensions["A"].width = 13
    for col in range(2, 33):
        ws.column_dimensions[get_column_letter(col)].width = 4.5
    for col in range(33, 37):
        ws.column_dimensions[get_column_letter(col)].width = 11
    ws.freeze_panes = "B5"


def write_schedule_sheets(wb: Workbook, book_entries: Sequence[LabelEntry], year: int) -> list[str]:
    """Создать в книге отдельные вкладки графиков (по одной на каждую запись ``book_entries``)."""
    created: list[str] = []
    for entry in book_entries:
        if entry.sheet_name in wb.sheetnames:
            del wb[entry.sheet_name]
        ws = wb.create_sheet(entry.sheet_name)
        _write_single_schedule_sheet(ws, entry, year)
        created.append(entry.sheet_name)
    return created
