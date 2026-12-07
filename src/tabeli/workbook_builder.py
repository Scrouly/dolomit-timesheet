"""Сборка книги: «Таб» + «графики» + «списки» + «условные обозначения»."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook, load_workbook

from tabeli.graph_model import Graph
from tabeli.graph_sheet import LabelEntry, graph_label_table, write_graph_sheets
from tabeli.tab_sheet import TabPerson, write_tab_sheet

__all__ = ["TEMPLATE", "LabelEntry", "TabPerson", "build_tab_workbook", "graph_label_table"]

TEMPLATE = Path(__file__).parent / "templates" / "tab_template.xlsx"
SHEET_ORDER = ["Таб", "графики", "списки", "условные обозначения"]


def build_tab_workbook(
    graphs: list[Graph],
    people: list[TabPerson],
    *,
    department: str,
    year: int,
    month: int = 1,
    head_name: str = "",
    template: Path | None = None,
) -> Workbook:
    """Книга с табелем на живых формулах.

    Номер месяца стоит в одной ячейке (Таб!AA3); пользователь копирует лист «Таб» на
    каждый месяц и меняет только её.
    """
    entries = graph_label_table(graphs)
    labels = {entry.label for entry in entries}
    unknown = sorted(
        {p.graph_label for p in people if p.graph_label and p.graph_label not in labels}
    )
    if unknown:
        raise ValueError(f"Нет такого графика/бригады в списке: {', '.join(unknown)}")

    wb = load_workbook(template or TEMPLATE)
    graph_last_row = write_graph_sheets(wb, entries, year)
    write_tab_sheet(
        wb["Таб"],
        people,
        department=department,
        year=year,
        month=month,
        head_name=head_name,
        graph_last_row=graph_last_row,
        label_count=len(entries),
    )
    wb._sheets = [wb[name] for name in SHEET_ORDER]  # noqa: SLF001
    wb.active = 0
    return wb
