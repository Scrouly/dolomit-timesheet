"""Собрать книгу с табелем: люди из DBF + графики из xlsx.

Поддерживает гибкий отбор людей для конкретного файла:
* по цеху / участку / категории (Р/С) / должности;
* по явному списку табельных номеров (``--tns``);
* подгрузкой состава людей из уже готового .xlsx файла (``--from-xlsx``).

В назначение графика подставляются только ТОЧНЫЕ совпадения кода из DBF с графиком
(см. suggest.autofill_candidate). Остальные люди остаются «не определено»: в книге у них
пустая ячейка «График / бригада», её выбирают из выпадающего списка.

Запуск::

    python -m tabeli.make_tab --dbf D:\\dbf --graphs D:\\графики --year 2026 --no 07 --uch 30 ^
        --out D:\\Таб_ИТР_цех7.xlsx
    python -m tabeli.make_tab --dbf D:\\dbf --graphs D:\\графики --year 2026 ^
        --from-xlsx "D:\\Табели\\26Табель 7.xlsx" --out D:\\Таб_цех7_новый.xlsx
"""

from __future__ import annotations

import argparse
import sys
from collections import Counter

from tabeli.dbf_reader import department_title, read_departments, read_norms, read_positions
from tabeli.graph_model import Graph, make_ozh_graph
from tabeli.graph_parser import load_graphs
from tabeli.roster import select_people_for_book
from tabeli.suggest import Suggestion, autofill_candidate, suggest_all
from tabeli.workbook_builder import LabelEntry, TabPerson, build_tab_workbook, graph_label_table


def resolve_graph_label(
    code: str,
    suggestions: dict[str, Suggestion],
    entries: list[LabelEntry],
) -> str:
    """Подпись строки графика из выпадающего списка по коду PR_DN (только для UNIQUE)."""
    suggestion = suggestions.get(code)
    candidate = autofill_candidate(suggestion) if suggestion else None
    if candidate is None:
        return ""
    for entry in entries:
        if (
            entry.graph.name == candidate.graph_name
            and entry.brigade.number == candidate.brigade
            and entry.graph.source.name == candidate.source
        ):
            return entry.label
    # Резервное сопоставление, если тот же график пришёл под другим файлом-дубликатом
    for entry in entries:
        if entry.graph.name == candidate.graph_name and entry.brigade.number == candidate.brigade:
            return entry.label
    return ""


def load_graphs_with_options(paths: list[str], *, year: int, with_ozh: bool) -> list[Graph]:
    graphs = load_graphs(paths, year=year)
    if with_ozh and not any(g.name.upper() == "ОЖ" for g in graphs):
        graphs.append(make_ozh_graph(year))
    return graphs


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Книга с табелем из DBF и графиков")
    parser.add_argument("--dbf", required=True, help="папка с LSCHET/OTDEL/DOLGN/KALEND .DBF")
    parser.add_argument("--graphs", nargs="+", required=True, help="файлы или папки с графиками")
    parser.add_argument("--year", type=int, required=True)
    parser.add_argument("--no", default=None, help="код подразделения (цеха), например 07")
    parser.add_argument("--uch", default=None, help="код участка (например 30 для ИТР)")
    parser.add_argument("--category", choices=("Р", "С", "р", "с"), default=None, help="категория Р/С")
    parser.add_argument("--position", default=None, help="фильтр по подстроке должности")
    parser.add_argument("--tns", nargs="+", type=int, default=None, help="явный список ТН")
    parser.add_argument("--from-xlsx", default=None, help="подгрузить список ТН из готового .xlsx")
    parser.add_argument(
        "--include-contracts", action="store_true", help="включать договоры ГПХ (NO=40)"
    )
    parser.add_argument("--with-ozh", action="store_true", help="добавить встроенный график «ОЖ»")
    parser.add_argument("--month", type=int, default=1, help="номер месяца в шапке (1–12)")
    parser.add_argument("--title", default=None, help="название подразделения для шапки")
    parser.add_argument("--head", default="", help="И.О.Фамилия руководителя для подписи")
    parser.add_argument("--head-title", default="", help="должность руководителя в подписи табеля")
    parser.add_argument("--author", default="", help="И.О.Фамилия составителя («Табель составил»)")
    parser.add_argument("--out", required=True, help="куда сохранить .xlsx")
    args = parser.parse_args(argv)

    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")

    if not any((args.no, args.uch, args.category, args.position, args.tns, args.from_xlsx)):
        parser.error(
            "Укажите отбор людей: --no / --uch / --category / --position, "
            "--tns (список ТН) или --from-xlsx (готовый файл .xlsx)"
        )

    positions = read_positions(args.dbf)
    people = select_people_for_book(
        args.dbf,
        year=args.year,
        no=args.no,
        uch=args.uch,
        category=args.category,
        position_query=args.position,
        positions=positions,
        tns=args.tns,
        from_xlsx=args.from_xlsx,
        include_contracts=args.include_contracts,
    )
    if not people:
        print("По заданным условиям отбора нет сотрудников, работавших в этом году.", file=sys.stderr)
        return 1

    graphs = load_graphs_with_options(args.graphs, year=args.year, with_ozh=args.with_ozh)
    suggestions = suggest_all(read_norms(args.dbf, args.year), graphs)
    entries = graph_label_table(graphs)

    rows: list[TabPerson] = []
    undetermined: Counter[str] = Counter()
    for person in people:
        label = resolve_graph_label(person.schedule_code, suggestions, entries)
        if not label:
            undetermined[person.schedule_code or "—"] += 1
        rows.append(
            TabPerson(
                tn=person.tn,
                fio=person.fio,
                position=positions.get(person.position_code, "") if person.position_code else "",
                graph_label=label,
                qualification=str(person.grade) if person.grade else "",
                category=person.category,
            )
        )

    inferred_no = args.no or (people[0].no if len({p.no for p in people}) == 1 else None)
    title = department_title(read_departments(args.dbf), inferred_no, args.uch, args.title)
    workbook = build_tab_workbook(
        graphs,
        rows,
        department=title,
        year=args.year,
        month=args.month,
        head_name=args.head,
        head_title=args.head_title,
        author_name=args.author,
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
        print("Назначьте график этим работникам в программе (python -m tabeli).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
