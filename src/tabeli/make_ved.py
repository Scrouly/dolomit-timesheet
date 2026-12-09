"""Собрать книгу с ведомостью («Вед») в одном из 3 заводских шаблонов: люди из DBF + графики.

Варианты шаблона ``--variant``:
* ``standard``  — повременно-ремонтная ведомость (по умолчанию, большинство цехов);
* ``piecework`` — сдельно-повременная ведомость с КТУ и КД (Цех №7);
* ``drivers``   — водительская ведомость (автоколонна, классность).

Поддерживает гибкий отбор людей: по цеху/участку/должности/категории, явному списку ``--tns``
или подгрузкой состава по табельным номерам из готовой ведомости ``--from-xlsx``.

Запуск::

    python -m tabeli.make_ved --dbf D:\\dbf --graphs D:\\графики --year 2026 ^
        --variant piecework --from-xlsx "D:\\Ведомости\\26Ведомость цех7 Пирог.xlsx" ^
        --title "Бригадо-смена цеха №7" --master "Мастер смены, Пирог И.К." ^
        --out D:\\Вед_цех7_Пирог.xlsx
"""

from __future__ import annotations

import argparse
import sys
from collections import Counter

from tabeli.dbf_reader import department_title, read_departments, read_norms, read_positions
from tabeli.make_tab import load_graphs_with_options, resolve_graph_label
from tabeli.roster import select_people_for_book
from tabeli.suggest import suggest_all
from tabeli.ved_sheet import VED_STANDARD, VED_VARIANTS
from tabeli.workbook_builder import VedPerson, build_ved_workbook, graph_label_table


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Книга с ведомостью («Вед») из DBF и графиков")
    parser.add_argument("--dbf", required=True, help="папка с LSCHET/OTDEL/DOLGN/KALEND .DBF")
    parser.add_argument("--graphs", nargs="+", required=True, help="файлы или папки с графиками")
    parser.add_argument("--year", type=int, required=True)
    parser.add_argument(
        "--variant",
        choices=VED_VARIANTS,
        default=VED_STANDARD,
        help="вид шаблона ведомости: standard (повременная), piecework (сдельная с КТУ), drivers (водители)",
    )
    parser.add_argument("--no", default=None, help="код подразделения (цеха), например 07 или 18")
    parser.add_argument("--uch", default=None, help="код участка")
    parser.add_argument("--category", choices=("Р", "С", "р", "с"), default=None, help="категория Р/С")
    parser.add_argument("--position", default=None, help="фильтр по подстроке профессии/должности")
    parser.add_argument("--tns", nargs="+", type=int, default=None, help="явный список ТН")
    parser.add_argument("--from-xlsx", default=None, help="подгрузить список ТН из готового .xlsx")
    parser.add_argument(
        "--include-contracts", action="store_true", help="включать договоры ГПХ (NO=40)"
    )
    parser.add_argument("--with-ozh", action="store_true", help="добавить встроенный график «ОЖ»")
    parser.add_argument("--month", type=int, default=1, help="номер месяца в шапке (1–12)")
    parser.add_argument("--title", default=None, help="название подразделения для строки A6")
    parser.add_argument("--master", default="", help="должность и ФИО мастера/начальника (строка A8)")
    parser.add_argument("--head", default="", help="И.О.Фамилия руководителя для подписи")
    parser.add_argument("--author", default="", help="И.О.Фамилия составителя для подписи")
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

    rows: list[VedPerson] = []
    undetermined: Counter[str] = Counter()
    for person in people:
        label = resolve_graph_label(person.schedule_code, suggestions, entries)
        if not label:
            undetermined[person.schedule_code or "—"] += 1
        rows.append(
            VedPerson(
                tn=person.tn,
                fio=person.fio,
                position=positions.get(person.position_code, "") if person.position_code else "",
                graph_label=label,
                grade=person.grade,
            )
        )

    inferred_no = args.no or (people[0].no if len({p.no for p in people}) == 1 else None)
    title = department_title(read_departments(args.dbf), inferred_no, args.uch, args.title)
    workbook = build_ved_workbook(
        graphs,
        rows,
        variant=args.variant,
        department=title,
        year=args.year,
        month=args.month,
        master_line=args.master,
        head_name=args.head,
        author_name=args.author,
    )
    workbook.save(args.out)

    assigned = len(rows) - sum(undetermined.values())
    print(f"Сохранено: {args.out} (шаблон: {args.variant})")
    print(f"Подразделение: {title}. Людей в ведомости: {len(rows)}.")
    print(f"Графиков (листов) прочитано: {len(graphs)}.")
    print(f"График назначен: {assigned}; не определено: {sum(undetermined.values())}.")
    if undetermined:
        listing = ", ".join(f"{code} — {n} чел." for code, n in undetermined.most_common())
        print(f"Коды графиков без точного совпадения: {listing}.")
        print("Назначьте график этим работникам в программе (python -m tabeli).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
