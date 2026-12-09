"""Тесты команды make_tab: DBF + графики -> книга с табелем."""

from __future__ import annotations

from openpyxl import load_workbook

from dbf_factory import (
    DOLGN_FIELDS,
    KALEND_FIELDS,
    LSCHET_FIELDS,
    OTDEL_FIELDS,
    person_row,
    write_dbf,
)
from tabeli.make_tab import main
from test_suggest import YEAR_A, YEAR_C


def make_dbf(folder):
    folder.mkdir()
    write_dbf(
        folder / "LSCHET.DBF",
        LSCHET_FIELDS,
        [
            person_row(101, "Петров Пётр", no="07", uch="01", code="41"),
            person_row(102, "Сидоров Семён", no="07", uch="01", code="90"),  # график неизвестен
            person_row(103, "Иванов Иван", no="07", uch="02", code="41"),
            person_row(104, "Другой Цех", no="18", uch="01", code="41"),
            person_row(
                105, "Уволен Давно", no="07", uch="01", code="41", DATA_UVL=_date(2020, 5, 1)
            ),
        ],
    )
    write_dbf(
        folder / "OTDEL.DBF",
        OTDEL_FIELDS,
        [
            {"NO": "07", "UCH": "00", "ONAMED": "Цех №7"},
            {"NO": "07", "UCH": "01", "ONAMED": "1-я см."},
        ],
    )
    write_dbf(folder / "DOLGN.DBF", DOLGN_FIELDS, [{"DSHIFR": 83, "DNAME": "Слесарь"}])
    kalend = [
        {"GOD": 2026, "MES": m, "PR_DN": code, "FOND_CH": h, "KOL_RD": 1}
        for code, hours in (("41", YEAR_A), ("90", YEAR_C))
        for m, h in enumerate(hours, start=1)
    ]
    write_dbf(folder / "KALEND.DBF", KALEND_FIELDS, kalend)


def _date(*args):
    from datetime import date

    return date(*args)


def test_make_tab_end_to_end(tmp_path, save_graph, capsys):
    dbf = tmp_path / "dbf"
    make_dbf(dbf)
    # график, подходящий только коду 41
    blocks = {m: [[h, "В"]] for m, h in enumerate(YEAR_A, start=1)}
    graph = save_graph(blocks, title="ГРАФИК работы №2.1 на 2026 год")
    out = tmp_path / "tab.xlsx"

    code = main(
        [
            "--dbf",
            str(dbf),
            "--graphs",
            str(graph),
            "--year",
            "2026",
            "--no",
            "07",
            "--out",
            str(out),
            "--head",
            "А.Б.Вовов",
        ]  # fmt: skip
    )
    text = capsys.readouterr().out
    assert code == 0 and out.exists()

    ws = load_workbook(out)["Таб"]
    assert ws["A2"].value.endswith("Цех №7")
    people_days = {
        ws.cell(r, 2).value: ws.cell(r, 7).value for r in range(7, 20, 2) if ws.cell(r, 2).value
    }
    # другой цех и давно уволенный не попали; код 41 -> формула 2.1, код 90 -> пусто, AQ пусто
    assert set(people_days) == {101, 102, 103}
    assert "'2.1'" in str(people_days[101]) and "'2.1'" in str(people_days[103])
    assert people_days[102] is None
    assert ws["AQ7"].value is None
    assert ws["D7"].value == "Слесарь"
    assert "не определено: 1" in text and "90" in text


def test_make_tab_filters_by_section(tmp_path, save_graph):
    dbf = tmp_path / "dbf"
    make_dbf(dbf)
    graph = save_graph({m: [[h, "В"]] for m, h in enumerate(YEAR_A, start=1)})
    out = tmp_path / "tab.xlsx"
    main(["--dbf", str(dbf), "--graphs", str(graph), "--year", "2026", "--no", "07",
          "--uch", "02", "--out", str(out)])  # fmt: skip
    ws = load_workbook(out)["Таб"]
    assert [ws.cell(r, 2).value for r in range(7, 12, 2) if ws.cell(r, 2).value] == [103]


def _run(tmp_path, graph, *extra):
    dbf = tmp_path / "dbf"
    if not dbf.exists():
        make_dbf(dbf)
    out = tmp_path / "tab.xlsx"
    code = main(["--dbf", str(dbf), "--graphs", str(graph), "--year", "2026",
                 "--out", str(out), *extra])  # fmt: skip
    return code, load_workbook(out)["Таб"] if code == 0 else None


def _tns(ws):
    return [ws.cell(r, 2).value for r in range(7, ws.max_row + 1, 2)
            if isinstance(ws.cell(r, 2).value, int)]  # fmt: skip


def test_make_tab_fills_grade_and_category(tmp_path, save_graph):
    graph = save_graph({m: [[h, "В"]] for m, h in enumerate(YEAR_A, start=1)})
    code, ws = _run(tmp_path, graph, "--no", "07")
    assert code == 0
    assert ws["E7"].value in (4, "4")  # RAZR
    assert ws["F7"].value == "С"  # KATEG=2 -> служащий
    assert ws["AB3"].value == 1


def test_make_tab_by_tns_and_from_xlsx(tmp_path, save_graph):
    graph = save_graph({m: [[h, "В"]] for m, h in enumerate(YEAR_A, start=1)})
    code, ws = _run(tmp_path, graph, "--tns", "103", "104", "101")
    assert code == 0 and _tns(ws) == [101, 103, 104]
    ready = tmp_path / "ready.xlsx"
    (tmp_path / "tab.xlsx").rename(ready)
    code, ws = _run(tmp_path, graph, "--from-xlsx", str(ready))
    assert code == 0 and _tns(ws) == [101, 103, 104]


def test_make_tab_excludes_contracts_by_default(tmp_path, save_graph):
    dbf = tmp_path / "dbf"
    dbf.mkdir()
    write_dbf(dbf / "LSCHET.DBF", LSCHET_FIELDS, [
        person_row(1, "А А", no="18", uch="01"),
        person_row(2, "Б Б", no="40", uch="01"),
    ])  # fmt: skip
    write_dbf(dbf / "OTDEL.DBF", OTDEL_FIELDS, [{"NO": "18", "UCH": "", "ONAMED": "Автоколонна"}])
    write_dbf(dbf / "DOLGN.DBF", DOLGN_FIELDS, [{"DSHIFR": 83, "DNAME": "Водитель"}])
    graph = save_graph({m: [[h, "В"]] for m, h in enumerate(YEAR_A, start=1)})
    code, ws = _run(tmp_path, graph, "--category", "С")
    assert code == 0 and _tns(ws) == [1]
    assert ws["A2"].value.endswith("Автоколонна")  # пустой UCH в OTDEL
