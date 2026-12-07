"""Собрать обезличенный шаблон листа «Таб» из образца табеля.

Берёт оформление (шапку, ширину колонок, рамки, шрифты, печать) из реального табеля и
оставляет только «прототипы» строк со стилями: блок человека (2 строки), итоговые строки
и строку подписи. Фамилии, табельные номера и подпись руководителя в шаблон не попадают.

Запуск (нужен образец, он содержит ПДн и в репозиторий не кладётся)::

    python scripts/make_tab_template.py "D:\\образцы\\26Табель 7.xlsx"

Результат: src/tabeli/templates/tab_template.xlsx
"""

from __future__ import annotations

import sys
from copy import copy
from pathlib import Path

from openpyxl import load_workbook

LAST_COL = 43  # AQ: в шаблоне после вставки колонки «Д»
DONOR_COL = 34  # AH: «Д» (донор) вставляется сразу после «ДМ» (AG)
# строки образца: (блок человека, сумма в днях, сумма в часах, подпись)
SRC_BLOCK, SRC_SUM_DAYS, SRC_SUM_HOURS, SRC_SIGN = 7, 77, 78, 80
# строки шаблона, куда кладутся прототипы
PROTO_BLOCK, PROTO_SUM_DAYS, PROTO_SUM_HOURS, PROTO_SIGN = 7, 9, 10, 12
OUT = Path(__file__).resolve().parent.parent / "src" / "tabeli" / "templates" / "tab_template.xlsx"


def insert_donor_column(ws) -> None:
    """Вставить колонку «Д» (донор) после «ДМ»: правая часть табеля сдвигается на одну."""
    at = DONOR_COL
    moved = [m for m in ws.merged_cells.ranges if m.min_col >= at]
    group = next((m for m in ws.merged_cells.ranges if str(m) == "X4:AG4"), None)
    ranges = [(m.min_row, m.min_col, m.max_row, m.max_col) for m in moved]
    for merged in moved:
        ws.unmerge_cells(str(merged))
    if group is not None:
        ws.unmerge_cells(str(group))

    widths = {}
    for dim in list(ws.column_dimensions.values()):
        for col in range(dim.min or 1, (dim.max or dim.min or 1) + 1):
            widths[col] = dim.width
    for key in [k for k, d in ws.column_dimensions.items() if (d.max or 0) >= at]:
        dim = ws.column_dimensions[key]
        if (dim.min or 1) < at:  # группа колонок, пересекающая границу
            dim.max = at - 1
        else:
            del ws.column_dimensions[key]

    ws.insert_cols(at)
    for r in range(1, ws.max_row + 1):  # оформление новой колонки — как у «ДМ»
        ws.cell(r, at)._style = copy(ws.cell(r, at - 1)._style)

    for row_a, col_a, row_b, col_b in ranges:
        ws.merge_cells(start_row=row_a, start_column=col_a + 1, end_row=row_b, end_column=col_b + 1)
    ws.merge_cells("X4:AH4")  # группа «Дни неявок» теперь включает «Д»
    ws.merge_cells(start_row=5, start_column=at, end_row=6, end_column=at)
    ws.cell(5, at).value = "Д"

    from openpyxl.utils import get_column_letter

    shifted = {col + 1: width for col, width in widths.items() if col >= at}
    shifted[at] = widths.get(at - 1)
    for col, width in shifted.items():
        if width:
            ws.column_dimensions[get_column_letter(col)].width = width


def snapshot(ws, row: int, cols: int = LAST_COL) -> tuple[list, float | None]:
    return [copy(ws.cell(row, c)._style) for c in range(1, cols + 1)], ws.row_dimensions[row].height


def main(source: str) -> None:
    wb = load_workbook(source)
    for name in wb.sheetnames:
        if name not in ("Таб", "условные обозначения"):
            del wb[name]
    ws = wb["Таб"]

    for merged in [m for m in ws.merged_cells.ranges if m.min_row >= 7]:
        ws.unmerge_cells(str(merged))
    insert_donor_column(ws)

    protos = {
        PROTO_BLOCK: snapshot(ws, SRC_BLOCK),
        PROTO_BLOCK + 1: snapshot(ws, SRC_BLOCK + 1),
        PROTO_SUM_DAYS: snapshot(ws, SRC_SUM_DAYS),
        PROTO_SUM_HOURS: snapshot(ws, SRC_SUM_HOURS),
        PROTO_SIGN: snapshot(ws, SRC_SIGN),
    }

    # всё, что ниже шапки (строка 7 и дальше), удаляем (объединения уже сняты выше)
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
        ws.row_dimensions[row].height = height

    ws.delete_rows(PROTO_SIGN + 1, ws.max_row)  # лишние отформатированные строки ниже

    # шапка: убираем конкретику, оставляем подписи
    ws["A2"] = "Наименование структурного подразделения"
    ws["AA3"] = 1
    ws["Q2"] = None
    ws["AC3"] = None
    ws["W2"] = None
    for r in range(1, 7):  # формулы шапки пересоберёт программа
        for c in range(1, LAST_COL + 1):
            value = ws.cell(r, c).value
            if isinstance(value, str) and value.startswith("="):
                ws.cell(r, c).value = None

    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    print(f"Шаблон сохранён: {OUT}")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit(__doc__)
    main(sys.argv[1])
