"""Собрать книгу с табелем: люди из DBF + графики из xlsx.

В назначение графика подставляются только ТОЧНЫЕ совпадения кода из DBF с графиком
(см. suggest.autofill_candidate). Остальные люди остаются «не определено»: в книге у них
пустая ячейка «График / бригада», её выбирают из выпадающего списка.

Запуск::

    python -m tabeli.make_tab --dbf D:\\dbf --graphs D:\\графики --year 2026 --no 07 ^
        --out D:\\Таб_цех7.xlsx
    python -m tabeli.make_tab --dbf D:\\dbf --graphs D:\\графики --year 2026 --no 07 --uch 30 ^
        --out D:\\Таб_ИТР.xlsx
"""

from __future__ import annotations

import argparse
import sys
from collections import Counter
from datetime import date

from tabeli.dbf_reader import (
    read_departments,
    read_norms,
    read_people,
    read_positions,
    worked_in_period,
)
from tabeli.graph_parser import load_graphs
from tabeli.suggest import autofill_candidate, suggest_all
from tabeli.workbook_builder import TabPerson, build_tab_workbook, graph_label_table


def _department_title(departments, no: str, uch: str | None, override: str | None) -> str:
    if override:
        return override
    for key in ((no, uch), (no, "00")):
        if key[1] is not None and departments.get(key):
            return departments[key]
    return f"подразделение {no}"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Книга с табелем из DBF и графиков")
    parser.add_argument("--dbf", required=True, help="папка с LSCHET/OTDEL/DOLGN/KALEND .DBF")
    parser.add_argument("--graphs", nargs="+", required=True, help="файлы или папки с графиками")
    parser.add_argument("--year", type=int, required=True)
    parser.add_argument("--no", required=True, help="код подразделения (цеха), например 07")
    parser.add_argument("--uch", default=None, help="код участка (если нужен не весь цех)")
    parser.add_argument("--month", type=int, default=1, help="номер месяца в шапке (1–12)")
    parser.add_argument("--title", default=None, help="название подразделения для шапки")
    parser.add_argument("--head", default="", help="И.О.Фамилия руководителя для подписи")
    parser.add_argument("--out", required=True, help="куда сохранить .xlsx")
    args = parser.parse_args(argv)

    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")

    start, end = date(args.year, 1, 1), date(args.year, 12, 31)
    people = [
        p
        for p in read_people(args.dbf, no=args.no, uch=args.uch)
        if worked_in_period(p, start, end)
    ]
    people.sort(key=lambda p: p.tn)
    if not people:
        print("В выбранном подразделении нет людей, работавших в этом году.", file=sys.stderr)
        return 1

    graphs = load_graphs(args.graphs, year=args.year)
    positions = read_positions(args.dbf)
    suggestions = suggest_all(read_norms(args.dbf, args.year), graphs)
    entries = graph_label_table(graphs)

    def label_for(code: str) -> str:
        suggestion = suggestions.get(code)
        candidate = autofill_candidate(suggestion) if suggestion else None
        if candidate is None:
            return ""
        for entry in entries:  # подпись строки графика в выпадающем списке
            if (
                entry.graph.name == candidate.graph_name
                and entry.brigade.number == candidate.brigade
                and entry.graph.source.name == candidate.source
            ):
                return entry.label
        return ""

    rows: list[TabPerson] = []
    undetermined: Counter[str] = Counter()
    for person in people:
        label = label_for(person.schedule_code)
        if not label:
            undetermined[person.schedule_code or "—"] += 1
        rows.append(
            TabPerson(
                tn=person.tn,
                fio=person.fio,
                position=positions.get(person.position_code, "") if person.position_code else "",
                graph_label=label,
            )
        )

    title = _department_title(read_departments(args.dbf), args.no, args.uch, args.title)
    workbook = build_tab_workbook(
        graphs, rows, department=title, year=args.year, month=args.month, head_name=args.head
    )
    workbook.save(args.out)

    assigned = len(rows) - sum(undetermined.values())
    print(f"Сохранено: {args.out}")
    print(f"Подразделение: {title}. Людей в табеле: {len(rows)}.")
    print(f"Графиков (листов) прочитано: {len(graphs)}.")
    print(f"График назначен: {assigned}; не определено: {sum(undetermined.values())}.")
    if undetermined:
        listing = ", ".join(f"{code} — {n} чел." for code, n in undetermined.most_common())
        print(f"Коды графиков без точного совпадения: {listing}.")
        print("Выберите «График / бригада» у этих людей из выпадающего списка (колонка AQ).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
