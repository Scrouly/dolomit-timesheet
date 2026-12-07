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
    people = {
        ws.cell(r, 2).value: ws.cell(r, 43).value for r in range(7, 20, 2) if ws.cell(r, 2).value
    }
    # другой цех и давно уволенный не попали; код 41 -> график, код 90 -> «не определено»
    assert people == {101: "2.1", 102: None, 103: "2.1"}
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
