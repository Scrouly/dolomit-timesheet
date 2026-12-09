"""Собрать 3 обезличенных шаблона листа «Вед» из реальных образцов ведомостей:

1. ``ved_standard_template.xlsx``  — повременно-ремонтная (большинство цехов);
2. ``ved_piecework_template.xlsx`` — сдельно-повременная с КТУ и КД (Цех №7);
3. ``ved_drivers_template.xlsx``   — водительская (автоколонна, классность).

Из образцов переносятся только шапка таблицы, ширины колонок, шрифты, рамки, настройки
печати и прототипы стилей строк (3 строки работника + 2 строки ИТОГО + подписи).
Никакие ФИО, табельные номера, должности конкретных людей, плановые объёмы и фамилии
подписантов в шаблоны не попадают.

Запуск::

    python scripts/make_ved_templates.py ^
        --standard "D:\\Ведомости\\26Ведомость центральный склад.xlsx" ^
        --piecework "D:\\Ведомости\\26Ведомость цех7 Пирог.xlsx" ^
        --drivers "D:\\Ведомости\\26Ведомость 18 водители ГАЗ 32841, МАЗ 203047.xlsx"
"""

from __future__ import annotations

import argparse
from copy import copy
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

TEMPLATES_DIR = Path(__file__).resolve().parent.parent / "src" / "tabeli" / "templates"

# Прототипы строк ниже шапки (шапка занимает строки 1..14, данные начинаются с 15)
PROTO_BLOCK = 15  # 15, 16, 17 — 3 строки работника
PROTO_SUM_DAYS = 18  # строка ИТОГО (дни)
PROTO_SUM_HOURS = 19  # строка ИТОГО (часы)
PROTO_SIGN_ROLE = 21  # строка подписи (должность / линия / И.О.Фамилия)
PROTO_SIGN_HINT = 22  # строка подстрочника («подпись», «И.О.Фамилия»)


def _snapshot(ws, row: int, cols: int) -> tuple[list, float | None]:
    return [copy(ws.cell(row, c)._style) for c in range(1, cols + 1)], ws.row_dimensions[row].height


def _find_visible_person_row(ws) -> int:
    for r in range(15, ws.max_row - 2):
        if ws.row_dimensions[r].hidden:
            continue
        tn = ws.cell(r, 1).value
        fio = ws.cell(r, 3).value
        if tn is not None and str(tn).strip().isdigit() and fio:
            return r
    return 15


def _find_itogo_row(ws) -> int:
    for r in range(15, ws.max_row + 1):
        for c in range(1, 20):
            val = ws.cell(r, c).value
            if isinstance(val, str) and "итого" in val.lower():
                return r
    raise ValueError("Не найдена строка ИТОГО")


def _find_sign_row(ws, start_row: int) -> int:
    for r in range(start_row, ws.max_row + 1):
        for c in range(1, 10):
            val = ws.cell(r, c).value
            if isinstance(val, str) and "составил" in val.lower():
                return r
    return start_row + 2


def build_clean_ved_template(source: Path, out_name: str, last_col: int, month_cell: str) -> Path:
    wb = load_workbook(source)
    for name in list(wb.sheetnames):
        if name not in ("Вед", "условные обозначения"):
            del wb[name]
    ws = wb["Вед"]

    src_person = _find_visible_person_row(ws)
    src_itogo = _find_itogo_row(ws)
    src_sign = _find_sign_row(ws, src_itogo + 1)

    protos = {
        PROTO_BLOCK: _snapshot(ws, src_person, last_col),
        PROTO_BLOCK + 1: _snapshot(ws, src_person + 1, last_col),
        PROTO_BLOCK + 2: _snapshot(ws, src_person + 2, last_col),
        PROTO_SUM_DAYS: _snapshot(ws, src_itogo, last_col),
        PROTO_SUM_HOURS: _snapshot(ws, src_itogo + 1, last_col),
        PROTO_SIGN_ROLE: _snapshot(ws, src_sign, last_col),
        PROTO_SIGN_HINT: _snapshot(ws, src_sign + 1, last_col),
    }

    # Очищаем всё ниже шапки (строки 15+)
    for merged in [m for m in ws.merged_cells.ranges if m.min_row >= 15]:
        ws.unmerge_cells(str(merged))
    for row in ws.iter_rows(min_row=15, max_row=ws.max_row):
        for cell in row:
            cell.value = None
    for r in range(15, ws.max_row + 1):
        ws.row_dimensions[r].hidden = False
        ws.row_dimensions[r].height = None

    for row, (styles, height) in protos.items():
        for col, style in enumerate(styles, start=1):
            cell = ws.cell(row, col)
            cell.value = None
            cell._style = copy(style)
        ws.row_dimensions[row].height = height or 22.0

    ws.delete_rows(PROTO_SIGN_HINT + 1, ws.max_row)
    if ws.max_column > last_col:
        ws.delete_cols(last_col + 1, ws.max_column - last_col)

    # Обезличиваем шапку (строки 1..14): убираем названия конкретных цехов, мастеров и планы
    ws["A6"] = None
    ws["A8"] = None
    for r in (4, 6, 7, 8, 10):
        for c in range(1, last_col + 1):
            val = ws.cell(r, c).value
            if isinstance(val, str) and val.startswith("="):
                ws.cell(r, c).value = None
            elif r in (7, 8) and c >= 28 and isinstance(val, (int, float)):
                ws.cell(r, c).value = None  # плановые/фактические тонны в шапке Цеха 7
    ws[month_cell] = 1

    # Нормализуем ширины колонок дней (H..R = 8..18), чтобы не оставалось дефолтных 13.0
    for c in range(8, 19):
        ws.column_dimensions[get_column_letter(c)].width = 4.2
    for c in range(19, last_col + 1):
        letter = get_column_letter(c)
        w = ws.column_dimensions[letter].width
        if w is None or w == 13.0:
            ws.column_dimensions[letter].width = 5.2

    TEMPLATES_DIR.mkdir(parents=True, exist_ok=True)
    out_path = TEMPLATES_DIR / out_name
    wb.save(out_path)
    print(f"Шаблон сохранён: {out_path}")
    return out_path


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Сборка 3 обезличенных шаблонов «Вед»")
    parser.add_argument("--standard", required=True, help="образец повременно-ремонтной ведомости")
    parser.add_argument("--piecework", required=True, help="образец сдельной ведомости с КТУ")
    parser.add_argument("--drivers", required=True, help="образец водительской ведомости")
    args = parser.parse_args(argv)

    # last_col включает 1 узкую разделительную колонку справа перед служебными ячейками
    build_clean_ved_template(Path(args.standard), "ved_standard_template.xlsx", 41, "AC10")
    build_clean_ved_template(Path(args.piecework), "ved_piecework_template.xlsx", 50, "AD10")
    build_clean_ved_template(Path(args.drivers), "ved_drivers_template.xlsx", 39, "AC10")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
