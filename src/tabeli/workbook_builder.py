"""Сборка книг Excel:
* табель («Таб» + нужные отдельные вкладки графиков + «условные обозначения»);
* ведомость в одном из 3 заводских шаблонов («Вед» + нужные вкладки графиков + «условные обозначения»).
"""

from __future__ import annotations

from collections.abc import Iterable, Sequence
from pathlib import Path

from openpyxl import Workbook, load_workbook

from tabeli.graph_model import Graph
from tabeli.graph_sheet import (
    LabelEntry,
    find_label_entry,
    graph_label_table,
    select_book_entries,
    write_schedule_sheets,
)
from tabeli.tab_sheet import TabPerson, write_tab_sheet
from tabeli.ved_sheet import (
    VED_DRIVERS,
    VED_PIECEWORK,
    VED_STANDARD,
    VED_VARIANT_TITLES,
    VED_VARIANTS,
    VedPerson,
    get_variant_spec,
    write_ved_sheet,
)

__all__ = [
    "TEMPLATES_DIR",
    "TEMPLATE",
    "VED_TEMPLATES",
    "VED_STANDARD",
    "VED_PIECEWORK",
    "VED_DRIVERS",
    "VED_VARIANTS",
    "VED_VARIANT_TITLES",
    "LabelEntry",
    "TabPerson",
    "VedPerson",
    "build_tab_workbook",
    "build_ved_workbook",
    "graph_label_table",
]

TEMPLATES_DIR = Path(__file__).parent / "templates"
TEMPLATE = TEMPLATES_DIR / "tab_template.xlsx"
VED_TEMPLATES: dict[str, Path] = {
    variant: TEMPLATES_DIR / get_variant_spec(variant).template_name for variant in VED_VARIANTS
}


def _check_known_labels(entries: list[LabelEntry], chosen_labels: list[str]) -> None:
    unknown = sorted(
        {lbl for lbl in chosen_labels if lbl and find_label_entry(entries, lbl) is None}
    )
    if unknown:
        raise ValueError(f"Нет такого графика/бригады в списке: {', '.join(unknown)}")


def _label_to_sheet_map(book_entries: list[LabelEntry]) -> dict[str, str]:
    mapping: dict[str, str] = {}
    for entry in book_entries:
        mapping[entry.label] = entry.sheet_name
        mapping[entry.sheet_name] = entry.sheet_name
    return mapping


def _arrange_sheets(wb: Workbook, graph_sheets: list[str], main_sheet: str) -> None:
    """Порядок вкладок как в ручных книгах: условные обозначения, графики, Таб/Вед."""
    desired = ["условные обозначения", *graph_sheets, main_sheet]
    wb._sheets = [wb[name] for name in desired if name in wb.sheetnames]  # noqa: SLF001
    wb.active = wb.sheetnames.index(main_sheet)


def build_tab_workbook(
    graphs: list[Graph],
    people: list[TabPerson],
    *,
    department: str,
    year: int,
    month: int = 1,
    head_name: str = "",
    head_title: str = "",
    author_name: str = "",
    extra_signers: Sequence[tuple[str, str]] = (),
    extra_graphs: Iterable[str] = (),
    template: Path | None = None,
) -> Workbook:
    """Книга с табелем на заводских формулах и отдельными вкладками только нужных графиков."""
    entries = graph_label_table(graphs)
    _check_known_labels(entries, [p.graph_label for p in people])

    book_entries = select_book_entries(entries, [p.graph_label for p in people], extra_graphs)
    wb = load_workbook(template or TEMPLATE)
    graph_sheets = write_schedule_sheets(wb, book_entries, year)
    write_tab_sheet(
        wb["Таб"],
        people,
        department=department,
        year=year,
        month=month,
        head_name=head_name,
        head_title=head_title,
        author_name=author_name,
        extra_signers=extra_signers,
        label_to_sheet=_label_to_sheet_map(book_entries),
    )
    _arrange_sheets(wb, graph_sheets, "Таб")
    return wb


def build_ved_workbook(
    graphs: list[Graph],
    people: list[VedPerson],
    *,
    variant: str = VED_STANDARD,
    department: str,
    year: int,
    month: int = 1,
    master_line: str = "",
    head_name: str = "",
    author_name: str = "",
    extra_graphs: Iterable[str] = (),
    template: Path | None = None,
) -> Workbook:
    """Книга с ведомостью на заводских формулах и отдельными вкладками только нужных графиков."""
    spec = get_variant_spec(variant)
    entries = graph_label_table(graphs)
    _check_known_labels(entries, [p.graph_label for p in people])

    book_entries = select_book_entries(entries, [p.graph_label for p in people], extra_graphs)
    wb = load_workbook(template or (TEMPLATES_DIR / spec.template_name))
    graph_sheets = write_schedule_sheets(wb, book_entries, year)
    write_ved_sheet(
        wb["Вед"],
        people,
        variant=variant,
        department=department,
        year=year,
        month=month,
        master_line=master_line,
        head_name=head_name,
        author_name=author_name,
        label_to_sheet=_label_to_sheet_map(book_entries),
    )
    _arrange_sheets(wb, graph_sheets, "Вед")
    return wb
