"""Общие помощники для тестов: сборка маленьких xlsx-графиков."""

from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import Workbook

MONTH_NAMES = [
    "январь", "февраль", "март", "апрель", "май", "июнь",
    "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь",
]  # fmt: skip

FIRST_MONTH_ROW = 12


def build_graph_workbook(
    blocks: dict[int, list[list]],
    *,
    title: str = "ГРАФИК работы №T1 на 2026 год",
    extra_text: list[str] | None = None,
    hidden_sheet: bool = False,
) -> Workbook:
    """Собрать книгу с графиком.

    blocks: {номер месяца: [строка1, строка2, ...]}; строка — список значений
    для дней 1..31 (короче 31 — остальные ячейки пустые). Название месяца пишется
    в колонку A первой строки блока. Блоки идут подряд, начиная с 12-й строки.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Лист1"
    ws["A1"] = "Открытое акционерное"
    ws["A2"] = 'общество "Доломит"'
    ws["A8"] = title
    for i, text in enumerate(extra_text or []):
        ws.cell(9 + i, 1, text)
    ws["A10"] = "Месяц"
    ws["B10"] = "ЧИСЛА"
    for d in range(1, 32):
        ws.cell(11, 1 + d, d)
    row = FIRST_MONTH_ROW
    for month in sorted(blocks):
        for i, values in enumerate(blocks[month]):
            if i == 0:
                ws.cell(row, 1, MONTH_NAMES[month - 1])
            for d, value in enumerate(values, start=1):
                if value is not None:
                    ws.cell(row, 1 + d, value)
            row += 1
    if hidden_sheet:
        hidden = wb.create_sheet("Старый")
        hidden["A1"] = "ГРАФИК работы №OLD на 2015 год"
        hidden["A12"] = "январь"
        hidden["B12"] = 8
        hidden.sheet_state = "hidden"
    return wb


@pytest.fixture
def save_graph(tmp_path: Path):
    def _save(blocks, name: str = "graph.xlsx", **kwargs) -> Path:
        path = tmp_path / name
        build_graph_workbook(blocks, **kwargs).save(path)
        return path

    return _save


def full_year(row_factory) -> dict[int, list[list]]:
    """Блоки на 12 месяцев; row_factory(month) -> список строк блока."""
    return {m: row_factory(m) for m in range(1, 13)}
