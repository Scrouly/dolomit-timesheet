"""Сверка собранной книги с настоящим табелем-образцом (ячейка в ячейку, по месяцам).

Образец пересчитывается в LibreOffice для каждого номера месяца; затем по его людям и
графикам собирается наша книга, тоже пересчитывается, и сравниваются:
* значения дней (G…V) у каждого человека;
* итоги, у которых смысл совпадает с образцом.

Запуск вручную::

    set TABELI_SAMPLES_DIR=D:\\образцы
    python -m pytest tests/test_real_samples.py -s
"""

from __future__ import annotations

import calendar
import re
from dataclasses import dataclass
from pathlib import Path

from openpyxl import load_workbook

from lo_helper import recalculate_many
from tabeli.graph_parser import parse_graph_file
from tabeli.workbook_builder import TabPerson, build_tab_workbook

YEAR = 2026
SHEET_RE = re.compile(r"IF\(\$A[AB]\$3=1,(?:'([^']+)'|([^!]+))!")
HOURS_RE = re.compile(r"\*([\d.]+)$")


@dataclass
class SamplePerson:
    row: int
    person: TabPerson


def month_cell_of(ws) -> str:
    """Ячейка с номером месяца: справа от подписи «в месяце» (в образцах AA3 или AB3)."""
    for cell in ws[3]:
        if isinstance(cell.value, str) and cell.value.strip() == "в месяце":
            return ws.cell(3, cell.column + 1).coordinate
    raise ValueError("не нашли подпись «в месяце»")


def read_sample_people(ws) -> list[SamplePerson]:
    people = []
    for r in range(7, ws.max_row, 2):
        tn = ws.cell(r, 2).value
        if tn in (None, "") or not str(tn).strip().isdigit() or ws.cell(r, 3).value in (None, ""):
            continue
        match = SHEET_RE.search(str(ws.cell(r, 7).value))
        label = match.group(1) or match.group(2)
        hours = HOURS_RE.search(str(ws.cell(r + 1, 24).value or ""))  # X{r+1} = X{r}*8
        people.append(
            SamplePerson(
                r,
                TabPerson(
                    tn=int(tn),
                    fio=str(ws.cell(r, 3).value),
                    position=str(ws.cell(r, 4).value or ""),
                    graph_label=label,
                    hours_per_day=float(hours.group(1)) if hours else 8.0,
                    qualification=str(ws.cell(r, 5).value or ""),
                    category=str(ws.cell(r, 6).value or ""),
                ),
            )
        )
    return people


def norm(value):
    """Привести значение к сравнимому виду: число или текст; пусто -> None."""
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    try:
        return float(text.replace(",", "."))
    except ValueError:
        return text


# итоги, у которых смысл в образце и у нас одинаков (колонки W…AO у Табель 7)
# колонка образца -> колонка у нас (у нас после «ДМ» вставлена колонка «Д», правая часть сдвинута)
SAME_TOTALS = {
    "X": "X", "Y": "Y", "Z": "Z", "AA": "AA", "AB": "AB", "AC": "AC", "AD": "AD",
    "AF": "AF", "AG": "AG", "AH": "AI", "AO": "AP",
}  # fmt: skip


def compare_sample(path: Path, months=range(1, 13)) -> dict[str, list[str]]:
    sample_wb = load_workbook(path)
    ws = sample_wb["Таб"]
    month_cell = month_cell_of(ws)
    people = read_sample_people(ws)
    graphs = [g for g in parse_graph_file(path, year=YEAR).graphs if g.sheet != "Таб"]
    department = str(ws["A2"].value).replace("Наименование структурного подразделения", "").strip()
    same_layout = ws["AH4"].value == "выходные и праздничные дни"  # раскладка итогов как в Табель 7

    expected_books, our_books = {}, {}
    for m in months:
        sample_copy = load_workbook(path)
        sample_copy["Таб"][month_cell] = m
        expected_books[f"s{m}"] = sample_copy
        our_books[f"o{m}"] = build_tab_workbook(
            graphs, [p.person for p in people], department=department, year=YEAR, month=m
        )
    expected = recalculate_many(expected_books)
    ours = recalculate_many(our_books)

    problems: dict[str, list[str]] = {"дни": [], "итоги": [], "различия по замыслу": []}
    stats = {"сравнено непустых": 0}
    for m in months:
        exp, got = expected[f"s{m}"]["Таб"], ours[f"o{m}"]["Таб"]
        days_in_month = calendar.monthrange(YEAR, m)[1]
        for index, item in enumerate(people):
            r_exp, r_got = item.row, 7 + 2 * index
            for d in range(1, 32):
                row_off, col = (0, 6 + d) if d <= 15 else (1, 6 + d - 15)
                a = norm(exp.cell(r_exp + row_off, col).value)
                b = norm(got.cell(r_got + row_off, col).value)
                stats["сравнено непустых"] += a is not None
                if a == b or (a == 0.0 and b is None and d > days_in_month):
                    continue
                problems["дни"].append(
                    f"мес.{m} ТН {item.person.tn} день {d}: образец {a!r}, у нас {b!r}"
                )
            if not same_layout:
                continue
            for col, our_col in SAME_TOTALS.items():
                a, b = norm(exp[f"{col}{r_exp}"].value), norm(got[f"{our_col}{r_got}"].value)
                if (a or 0) != (b or 0):
                    problems["итоги"].append(
                        f"мес.{m} ТН {item.person.tn} {col}: образец {a!r}, у нас {b!r}"
                    )
            # итоги, где мы сознательно отличаемся (см. docs/sample_discrepancies.md)
            for col, name in (("W", "дни явок"), ("AE", "МО")):
                a, b = norm(exp[f"{col}{r_exp}"].value), norm(got[f"{col}{r_got}"].value)
                if (a or 0) != (b or 0):
                    problems["различия по замыслу"].append(
                        f"мес.{m} ТН {item.person.tn} {name}: образец {a!r}, у нас {b!r}"
                    )
    problems["_статистика"] = [f"{k}: {v}" for k, v in stats.items()]
    return problems


if __name__ == "__main__":
    import sys

    for name, items in compare_sample(Path(sys.argv[1])).items():
        print(name, len(items))
        for line in items[:30]:
            print("  ", line)
