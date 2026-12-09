"""Тесты команды make_ved: DBF + графики -> книга с ведомостью (3 шаблона)."""

from __future__ import annotations

import pytest
from openpyxl import load_workbook

from tabeli.make_ved import main
from tabeli.ved_sheet import VARIANT_SPECS, VED_VARIANTS
from test_make_tab import make_dbf
from test_suggest import YEAR_A


@pytest.fixture
def inputs(tmp_path, save_graph):
    dbf = tmp_path / "dbf"
    make_dbf(dbf)
    graph = save_graph(
        {m: [[h, "В"]] for m, h in enumerate(YEAR_A, start=1)},
        title="ГРАФИК работы №2.1 на 2026 год",
    )
    return dbf, graph


def _tns(ws):
    return [ws.cell(r, 1).value for r in range(15, ws.max_row + 1, 3)
            if isinstance(ws.cell(r, 1).value, int)]  # fmt: skip


@pytest.mark.parametrize("variant", VED_VARIANTS)
def test_make_ved_each_variant(tmp_path, inputs, variant, capsys):
    dbf, graph = inputs
    out = tmp_path / f"ved_{variant}.xlsx"
    code = main(["--dbf", str(dbf), "--graphs", str(graph), "--year", "2026", "--no", "07",
                 "--variant", variant, "--month", "2", "--out", str(out)])  # fmt: skip
    text = capsys.readouterr().out
    assert code == 0 and out.exists() and variant in text
    spec = VARIANT_SPECS[variant]
    ws = load_workbook(out)["Вед"]
    assert ws["A6"].value == "Цех №7"
    assert ws[spec.month_input_coord].value == 2
    assert _tns(ws) == [101, 102, 103]
    assert "'2.1'" in str(ws["H15"].value) and "'2.1'" in str(ws["H21"].value)
    assert ws["H18"].value is None
    assert ws["D15"].value == "Слесарь" and ws["E15"].value == 4


def test_make_ved_from_xlsx_and_tns(tmp_path, inputs):
    dbf, graph = inputs
    first = tmp_path / "first.xlsx"
    main(["--dbf", str(dbf), "--graphs", str(graph), "--year", "2026",
          "--tns", "103", "101", "--out", str(first)])  # fmt: skip
    assert _tns(load_workbook(first)["Вед"]) == [101, 103]

    second = tmp_path / "second.xlsx"
    main(["--dbf", str(dbf), "--graphs", str(graph), "--year", "2026", "--variant", "drivers",
          "--from-xlsx", str(first), "--tns", "102", "--out", str(second)])  # fmt: skip
    assert _tns(load_workbook(second)["Вед"]) == [101, 102, 103]


def test_make_ved_requires_selection(tmp_path, inputs):
    dbf, graph = inputs
    with pytest.raises(SystemExit):
        main(["--dbf", str(dbf), "--graphs", str(graph), "--year", "2026",
              "--out", str(tmp_path / "x.xlsx")])  # fmt: skip


def test_make_ved_nobody_selected(tmp_path, inputs):
    dbf, graph = inputs
    code = main(["--dbf", str(dbf), "--graphs", str(graph), "--year", "2026", "--no", "77",
                 "--out", str(tmp_path / "x.xlsx")])  # fmt: skip
    assert code == 1 and not (tmp_path / "x.xlsx").exists()
