"""Отчёт «коды графиков из DBF -> подсказки по графикам и бригадам».

Показывает, какие коды ``PR_DN`` реально используются, сколько людей на каждом
коде и какой график и бригаду подсказывают нормы из KALEND. Коды без подсказки
нужно сопоставить с графиками вручную (экран «Назначения»).

Запуск::

    python -m tabeli.codes_report --dbf D:\\dbf --graphs D:\\графики --year 2026
    python -m tabeli.codes_report --dbf D:\\dbf --graphs D:\\графики --year 2026 --no 07
"""

from __future__ import annotations

import argparse
import sys
from collections import Counter
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from datetime import date

from tabeli.dbf_reader import (
    Norm,
    Person,
    read_departments,
    read_norms,
    read_people,
    worked_in_period,
)
from tabeli.graph_model import MONTH_NAMES, Graph
from tabeli.graph_parser import load_graphs
from tabeli.suggest import (
    AMBIGUOUS,
    NO_CALENDAR,
    NONE,
    PROBABLE,
    UNIQUE,
    Suggestion,
    suggest_for_norms,
)

MAX_SECTIONS_SHOWN = 4


@dataclass(slots=True)
class CodeRow:
    code: str
    people: int
    sections: dict[tuple[str, str], int]  # (цех, участок) -> число людей
    suggestion: Suggestion


def build_code_report(
    people: Iterable[Person],
    norms_by_code: Mapping[str, Mapping[int, Norm]],
    graphs: Iterable[Graph],
    year: int,
) -> list[CodeRow]:
    """По кодам графиков: сколько людей работало в году и какая подсказка."""
    start, end = date(year, 1, 1), date(year, 12, 31)
    counts: Counter[str] = Counter()
    sections: dict[str, Counter[tuple[str, str]]] = {}
    for person in people:
        if not worked_in_period(person, start, end):
            continue
        counts[person.schedule_code] += 1
        sections.setdefault(person.schedule_code, Counter())[(person.no, person.uch)] += 1

    graph_list = list(graphs)
    rows = [
        CodeRow(
            code=code,
            people=count,
            sections=dict(sections[code]),
            suggestion=suggest_for_norms(norms_by_code.get(code, {}), graph_list),
        )
        for code, count in counts.items()
    ]
    return sorted(rows, key=lambda row: (-row.people, row.code))


def _describe(suggestion: Suggestion) -> str:
    if suggestion.status == UNIQUE:
        c = suggestion.candidates[0]
        return (
            f"график {c.graph_name}, бригада {c.brigade} "
            f"({c.source}, мес.: {suggestion.months_compared})"
        )
    if suggestion.status == PROBABLE:
        c = suggestion.candidates[0]
        matched = suggestion.months_compared - len(suggestion.mismatched_months)
        months = ", ".join(MONTH_NAMES[m - 1] for m in suggestion.mismatched_months)
        return (
            f"ВЕРОЯТНО (только подсказка, не назначается): график {c.graph_name}, "
            f"бригада {c.brigade} ({c.source}); "
            f"совпало {matched} из {suggestion.months_compared} мес., расходятся: {months}"
        )
    if suggestion.status == AMBIGUOUS:
        names = ", ".join(f"{c.graph_name}/{c.brigade}" for c in suggestion.candidates)
        return f"НЕОДНОЗНАЧНО: {names}"
    if suggestion.status == NONE:
        return "не найдено: нормы не совпали ни с одним графиком"
    if suggestion.status == NO_CALENDAR:
        return "в календаре нет норм за этот год"
    return suggestion.status


def format_report(rows: list[CodeRow], departments: Mapping[tuple[str, str], str]) -> str:
    lines = [f"{'Код':<4} {'Людей':>5}  {'Где (цех/уч: человек)':<46} Подсказка", "-" * 110]
    for row in rows:
        top = sorted(row.sections.items(), key=lambda item: (-item[1], item[0]))
        shown = ", ".join(f"{no}/{uch}: {n}" for (no, uch), n in top[:MAX_SECTIONS_SHOWN])
        if len(top) > MAX_SECTIONS_SHOWN:
            shown += f" … (+{len(top) - MAX_SECTIONS_SHOWN})"
        lines.append(
            f"{row.code or '—':<4} {row.people:>5}  {shown:<46} {_describe(row.suggestion)}"
        )
    unique = sum(1 for r in rows if r.suggestion.status == UNIQUE)
    probable = sum(1 for r in rows if r.suggestion.status == PROBABLE)
    lines.append("-" * 110)
    lines.append(
        f"Кодов: {len(rows)}; точная подсказка: {unique}; "
        f"вероятная (только подсказка): {probable}; "
        f"без подсказки: {len(rows) - unique - probable}"
    )
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Коды графиков DBF -> подсказки")
    parser.add_argument("--dbf", required=True, help="папка с LSCHET/OTDEL/KALEND .DBF")
    parser.add_argument("--graphs", nargs="+", required=True, help="файлы или папки с графиками")
    parser.add_argument("--year", type=int, required=True)
    parser.add_argument("--no", default=None, help="только этот цех (код подразделения, напр. 07)")
    args = parser.parse_args(argv)

    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")

    people = read_people(args.dbf, no=args.no)
    norms = read_norms(args.dbf, args.year)
    graphs = load_graphs(args.graphs, year=args.year)
    print(f"Год {args.year}. Графиков (листов) прочитано: {len(graphs)}.")
    if not norms:
        print("ВНИМАНИЕ: в KALEND нет норм за этот год — подсказок не будет.")
    rows = build_code_report(people, norms, graphs, args.year)
    print(format_report(rows, read_departments(args.dbf)))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
