"""Диагностика графиков: что распознал парсер.

Запуск::

    python -m tabeli.diagnose tests/data/graphs
    python -m tabeli.diagnose "C:\\графики\\4.xlsx" "C:\\графики\\1л.xlsx"
"""

from __future__ import annotations

import argparse
import sys
from collections.abc import Iterable
from pathlib import Path

from tabeli.graph_model import MONTH_NAMES, Graph
from tabeli.graph_parser import check_totals, parse_graph_file

MAX_WARNINGS_SHOWN = 15


def collect_files(paths: Iterable[str]) -> list[Path]:
    files: list[Path] = []
    for raw in paths:
        path = Path(raw)
        if path.is_dir():
            files.extend(sorted(p for p in path.glob("*.xlsx") if not p.name.startswith("~$")))
        else:
            files.append(path)
    return files


def describe_graph(graph: Graph, *, verbose: bool = False) -> list[str]:
    lines = [
        f"  График «{graph.name}», {graph.year} г., лист «{graph.sheet}»"
        + (f", учётный период: {graph.period}" if graph.period else ""),
        f"    бригад: {len(graph.brigades)}",
    ]
    for brigade in graph.brigades:
        months = sorted(brigade.months)
        has_night = any(row[1] is not None for row in brigade.source_rows.values())
        first, last = MONTH_NAMES[months[0] - 1], MONTH_NAMES[months[-1] - 1]
        total = sum(brigade.hours(m) for m in months)
        night = sum(brigade.night_hours(m) for m in months)
        lines.append(
            f"    бригада {brigade.number}: месяцев {len(months)} ({first}–{last}), "
            f"часов за период {total:g}"
            + (f", ночных {night:g}" if has_night else ", строки ночных нет")
        )
        if verbose:
            hours = " ".join(f"{brigade.hours(m):g}" for m in months)
            lines.append(f"      часы по месяцам: {hours}")
    problems = check_totals(graph)
    if problems:
        lines.append(f"    РАСХОЖДЕНИЯ С ИТОГАМИ В ФАЙЛЕ ({len(problems)}):")
        lines.extend(f"      - {p}" for p in problems[:MAX_WARNINGS_SHOWN])
    else:
        lines.append("    итоги часов совпадают с файлом (или в файле их нет)")
    if graph.warnings:
        lines.append(f"    предупреждения парсера ({len(graph.warnings)}):")
        lines.extend(f"      - {w}" for w in graph.warnings[:MAX_WARNINGS_SHOWN])
        if len(graph.warnings) > MAX_WARNINGS_SHOWN:
            lines.append(f"      … и ещё {len(graph.warnings) - MAX_WARNINGS_SHOWN}")
    return lines


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Диагностика xlsx-графиков")
    parser.add_argument("paths", nargs="+", help="файлы .xlsx или папки с ними")
    parser.add_argument("--year", type=int, default=None, help="год, если его нет в заголовке")
    parser.add_argument("-v", "--verbose", action="store_true", help="часы по месяцам")
    args = parser.parse_args(argv)

    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")

    exit_code = 0
    for path in collect_files(args.paths):
        print(f"\n{path.name}")
        try:
            result = parse_graph_file(path, year=args.year)
        except Exception as exc:  # диагностика не должна падать на первом же файле
            print(f"  ОШИБКА: {exc}")
            exit_code = 1
            continue
        for graph in result.graphs:
            print("\n".join(describe_graph(graph, verbose=args.verbose)))
        for sheet, reason in result.skipped:
            print(f"  лист «{sheet}» пропущен: {reason}")
    return exit_code


if __name__ == "__main__":
    raise SystemExit(main())
