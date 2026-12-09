"""Собрать обезличенный стандартный шаблон листа «Таб» из заводского образца табеля.

Берёт оформление стандартной заводской раскладки (номер месяца в AB3, колонки с донорским
днём «Д», сверхурочными, ночными, совмещением и работой в выходной день) и оставляет
только «прототипы» строк со стилями: блок человека (2 строки), итоговые строки и строку
подписи. Фамилии, табельные номера и подписи руководителей в шаблон не попадают.

Запуск (нужен образец стандартной раскладки, например 26Табель Карьер.xlsx)::

    python scripts/make_tab_template.py "D:\\образцы\\26Табель Карьер.xlsx"

Результат: src/tabeli/templates/tab_template.xlsx
"""

from __future__ import annotations

import sys
from copy import copy
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

LAST_COL = 38  # AL (A..AL — только печатная часть табеля, без AM..AP)
PROTO_BLOCK, PROTO_SUM_DAYS, PROTO_SUM_HOURS, PROTO_SIGN = 7, 9, 10, 12
OUT = Path(__file__).resolve().parent.parent / "src" / "tabeli" / "templates" / "tab_template.xlsx"

# Явные ширины колонок, чтобы Excel/openpyxl не раздувал сгруппированные столбцы до 13.0
EXPLICIT_WIDTHS: dict[str, float] = {
    "A": 2.8,
    "B": 5.3,
    "C": 14.0,
    "D": 12.5,
    "E": 3.2,
    "F": 2.3,
    **{get_column_letter(c): 3.3 for c in range(7, 23)},  # G..V: дни 1..31
    "W": 5.8,
    "X": 4.4,
    "Y": 3.9,
    "Z": 3.2,
    "AA": 3.9,
    "AB": 3.9,
    "AC": 4.1,
    "AD": 3.8,
    "AE": 3.6,
    "AF": 3.6,
    "AG": 4.5,
    "AH": 4.0,
    "AI": 4.2,
    "AJ": 4.0,
    "AK": 4.5,
    "AL": 4.5,
}


def snapshot(ws, row: int, cols: int = LAST_COL) -> tuple[list, float | None]:
    return [copy(ws.cell(row, c)._style) for c in range(1, cols + 1)], ws.row_dimensions[row].height


def _find_row(ws, text: str, default: int) -> int:
    needle = text.lower()
    for r in range(7, ws.max_row + 1):
        for c in range(1, 6):
            val = ws.cell(r, c).value
            if isinstance(val, str) and needle in val.lower():
                return r
    return default


def main(source: str) -> None:
    wb = load_workbook(source)
    tab_name = "Таб" if "Таб" in wb.sheetnames else wb.sheetnames[0]
    for name in list(wb.sheetnames):
        if name not in (tab_name, "условные обозначения"):
            del wb[name]
    ws = wb[tab_name]
    ws.title = "Таб"

    src_sum_days = _find_row(ws, "сумма в днях", 57)
    src_sum_hours = _find_row(ws, "сумма в часах", src_sum_days + 1)
    src_sign = _find_row(ws, "руководитель", _find_row(ws, "табель составил", src_sum_hours + 2))

    protos = {
        PROTO_BLOCK: snapshot(ws, 7),
        PROTO_BLOCK + 1: snapshot(ws, 8),
        PROTO_SUM_DAYS: snapshot(ws, src_sum_days),
        PROTO_SUM_HOURS: snapshot(ws, src_sum_hours),
        PROTO_SIGN: snapshot(ws, src_sign),
    }

    for merged in [m for m in ws.merged_cells.ranges if m.min_row >= 7]:
        ws.unmerge_cells(str(merged))
    for row in ws.iter_rows(min_row=7, max_row=ws.max_row):
        for cell in row:
            cell.value = None
    for r in range(7, ws.max_row + 1):
        ws.row_dimensions[r].hidden = False
        ws.row_dimensions[r].height = None

    for row, (styles, height) in protos.items():
        for col, style in enumerate(styles, start=1):
            cell = ws.cell(row, col)
            cell.value = None
            cell._style = copy(style)
        if row in (PROTO_BLOCK, PROTO_BLOCK + 1):
            ws.row_dimensions[row].height = 19.5
        else:
            ws.row_dimensions[row].height = height or 18.0

    for merged in [m for m in ws.merged_cells.ranges if m.max_col > LAST_COL]:
        ws.unmerge_cells(str(merged))
    ws.delete_rows(PROTO_SIGN + 1, ws.max_row)
    if ws.max_column > LAST_COL:
        ws.delete_cols(LAST_COL + 1, ws.max_column - LAST_COL)
    for col_letter in ("AM", "AN", "AO", "AP"):
        ws.column_dimensions.pop(col_letter, None)

    # Стандартная заводская шапка (месяц в AB3, календарные дни в AD3)
    ws["A2"] = "Наименование структурного подразделения"
    ws["AA3"] = "в месяце"
    ws["AB3"] = 1
    ws["Q2"] = None
    ws["AD3"] = None
    ws["W2"] = None
    ws["AK4"] = "совмещение"
    for r in range(1, 7):
        for c in range(1, LAST_COL + 1):
            value = ws.cell(r, c).value
            if isinstance(value, str) and value.startswith("="):
                ws.cell(r, c).value = None

    for col_letter, width in EXPLICIT_WIDTHS.items():
        ws.column_dimensions[col_letter].width = width

    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    print(f"Шаблон сохранён: {OUT}")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit(__doc__)
    main(sys.argv[1])
