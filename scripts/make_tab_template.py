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

LAST_COL = 42  # AP
# строки образца: (блок человека, сумма в днях, сумма в часах, подпись)
SRC_BLOCK, SRC_SUM_DAYS, SRC_SUM_HOURS, SRC_SIGN = 7, 77, 78, 80
# строки шаблона, куда кладутся прототипы
PROTO_BLOCK, PROTO_SUM_DAYS, PROTO_SUM_HOURS, PROTO_SIGN = 7, 9, 10, 12
OUT = Path(__file__).resolve().parent.parent / "src" / "tabeli" / "templates" / "tab_template.xlsx"


def snapshot(ws, row: int, cols: int = LAST_COL) -> tuple[list, float | None]:
    return [copy(ws.cell(row, c)._style) for c in range(1, cols + 1)], ws.row_dimensions[row].height


def main(source: str) -> None:
    wb = load_workbook(source)
    for name in wb.sheetnames:
        if name not in ("Таб", "условные обозначения"):
            del wb[name]
    ws = wb["Таб"]

    protos = {
        PROTO_BLOCK: snapshot(ws, SRC_BLOCK),
        PROTO_BLOCK + 1: snapshot(ws, SRC_BLOCK + 1),
        PROTO_SUM_DAYS: snapshot(ws, SRC_SUM_DAYS),
        PROTO_SUM_HOURS: snapshot(ws, SRC_SUM_HOURS),
        PROTO_SIGN: snapshot(ws, SRC_SIGN),
    }

    # всё, что ниже шапки (строка 7 и дальше), удаляем вместе с объединениями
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
