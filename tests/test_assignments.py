"""Тесты этапа 5: портативное SQLite-хранилище профилей книг и назначений."""

from __future__ import annotations

from datetime import date

import pytest
from openpyxl import load_workbook

from dbf_factory import (
    DOLGN_FIELDS,
    KALEND_FIELDS,
    LSCHET_FIELDS,
    OTDEL_FIELDS,
    person_row,
    write_dbf,
)
from tabeli.assignments import (
    BOOK_KINDS,
    BOOK_TAB,
    BOOK_VED_DRIVERS,
    BOOK_VED_PIECEWORK,
    BOOK_VED_STANDARD,
    AppSettings,
    BookProfile,
    ProfileMember,
    ProfileStore,
    build_book_from_profile,
    from_portable_path,
    generate_all_profiles,
    to_portable_path,
)
from test_suggest import YEAR_A
from test_tab_book import SHIFT_1, SHIFT_2, five_day, make_graph


@pytest.fixture
def env(tmp_path):
    dbf = tmp_path / "dbf"
    dbf.mkdir()
    write_dbf(
        dbf / "LSCHET.DBF",
        LSCHET_FIELDS,
        [
            person_row(101, "Первый Тест", no="07", uch="30", code="41", KATEG=2, RAZR=0),
            person_row(102, "Второй Тест", no="07", uch="01", code="90", KATEG=3, RAZR=5),
            person_row(103, "Третий Тест", no="18", uch="01", code="41", KATEG=3, RAZR=6),
        ],
    )
    write_dbf(
        dbf / "OTDEL.DBF",
        OTDEL_FIELDS,
        [
            {"NO": "07", "UCH": "", "ONAMED": "Цех №7"},
            {"NO": "07", "UCH": "30", "ONAMED": "ИТР"},
            {"NO": "18", "UCH": "", "ONAMED": "Автоколонна"},
        ],
    )
    write_dbf(dbf / "DOLGN.DBF", DOLGN_FIELDS, [{"DSHIFR": 83, "DNAME": "Слесарь"}])
    write_dbf(
        dbf / "KALEND.DBF",
        KALEND_FIELDS,
        [{"GOD": 2026, "MES": m, "PR_DN": "41", "FOND_CH": h, "KOL_RD": 1}
         for m, h in enumerate(YEAR_A, start=1)],  # fmt: skip
    )
    graphs = [
        make_graph("5д", {1: five_day}),
        make_graph("2.1", {1: SHIFT_1, 2: SHIFT_2}),
    ]
    store = ProfileStore(tmp_path / "work" / "tabeli.db")
    return tmp_path, dbf, graphs, store


def test_portable_paths_and_settings(tmp_path):
    db_file = tmp_path / "base" / "tabeli.db"
    store = ProfileStore(db_file)
    dbf_path = tmp_path / "base" / "dbf"
    dbf_path.mkdir(parents=True)
    graph_path = tmp_path / "shared_graphs"

    rel = to_portable_path(dbf_path, db_file.parent)
    assert rel == "dbf" and from_portable_path(rel, db_file.parent) == dbf_path.resolve()

    store.save_settings(
        AppSettings(
            dbf_dir=str(dbf_path),
            graph_dirs=(str(graph_path),),
            output_root=str(tmp_path / "out"),
            year=2026,
            month=3,
        )
    )
    loaded = store.load_settings()
    assert loaded.dbf_dir == str(dbf_path.resolve())
    assert loaded.graph_dirs == (str(graph_path.resolve()),)
    assert loaded.year == 2026 and loaded.month == 3


def test_profile_crud_order_and_global_assignments(env):
    _, _, _, store = env
    profile = BookProfile(
        year=2026,
        name="Цех 7 ИТР",
        kind=BOOK_TAB,
        output_path="Цех 7/26Табель 7.xlsx",
        department="Цех №7 (ИТР)",
        no_filter="07",
        uch_filter="30",
        head_name="А.Б.Вовов",
        members=(
            ProfileMember(102, 0, graph_label="2.1 / бригада 2", hours_per_day=7.5),
            ProfileMember(101, 1, graph_label="5д"),
        ),
    )
    saved = store.upsert_profile(profile)
    assert saved.profile_id is not None

    loaded = store.get_profile(saved.profile_id)
    assert loaded is not None
    assert [m.tn for m in loaded.members] == [102, 101]
    assert loaded.members[0].hours_per_day == 7.5
    assert store.get_profile_by_path(2026, "Цех 7/26Табель 7.xlsx") == loaded

    # глобальное назначение подхватилось из профиля
    assignments = store.get_assignments(2026)
    assert assignments[102].graph_label == "2.1 / бригада 2"

    # профиль без явного графика у 102 подтянет глобальное назначение при сборке
    second = store.upsert_profile(
        BookProfile(
            year=2026,
            name="Ведомость",
            kind=BOOK_VED_STANDARD,
            output_path="26Вед.xlsx",
            members=(ProfileMember(102, 0),),
        ),
        sync_assignments=False,
    )
    assert store.list_profiles(2026)[0].profile_id == second.profile_id
    store.delete_profile(saved.profile_id)
    assert len(store.list_profiles(2026)) == 1


@pytest.mark.parametrize("kind", BOOK_KINDS)
def test_build_book_from_profile_all_kinds(env, kind):
    _, dbf, graphs, store = env
    profile = BookProfile(
        year=2026,
        name=f"Книга {kind}",
        kind=kind,
        output_path=f"{kind}.xlsx",
        department="Цех №7",
        members=(
            ProfileMember(103, 0, graph_label="2.1 / бригада 1", grade_override="6//1"),
            ProfileMember(101, 1, graph_label="5д", hours_per_day=7.5),
        ),
    )
    wb = build_book_from_profile(profile, dbf_folder=dbf, graphs=graphs, store=store, month=4)
    if kind == BOOK_TAB:
        ws = wb["Таб"]
        assert ws["AB3"].value == 4
        assert [ws["B7"].value, ws["B9"].value] == [103, 101]
        assert ws["X10"].value == "=X9*7.5" and ws["F9"].value == "С"
        assert ws["AQ7"].value is None and ws["AR9"].value is None
    else:
        ws = wb["Вед"]
        assert [ws["A15"].value, ws["A18"].value] == [103, 101]
        assert ws["E15"].value == "6//1"
        if kind == BOOK_VED_PIECEWORK:
            assert ws["T17"].value == "=S17"
        elif kind == BOOK_VED_DRIVERS:
            assert ws["AJ17"].value == "=T17"


def test_generate_all_profiles_preserves_subfolders(env):
    tmp_path, dbf, graphs, store = env
    store.upsert_profile(
        BookProfile(
            year=2026,
            name="26Табель 7",
            kind=BOOK_TAB,
            output_path="Цех 7/26Табель 7.xlsx",
            department="Цех №7",
            members=(ProfileMember(101, 0, graph_label="5д"),),
        )
    )
    store.upsert_profile(
        BookProfile(
            year=2026,
            name="26Ведомость 18",
            kind=BOOK_VED_DRIVERS,
            output_path="Цех 18/26Ведомость 18.xlsx",
            department="Автоколонна",
            members=(ProfileMember(103, 0, graph_label="2.1 / бригада 1", grade_override="6//1"),),
        )
    )
    out_root = tmp_path / "out_books"
    written = generate_all_profiles(store, year=2026, output_root=out_root, dbf_folder=dbf, graphs=graphs, month=2)
    assert len(written) == 2
    assert (out_root / "Цех 7/26Табель 7.xlsx").exists()
    assert (out_root / "Цех 18/26Ведомость 18.xlsx").exists()
    assert load_workbook(out_root / "Цех 18/26Ведомость 18.xlsx")["Вед"]["AC10"].value == 2


def test_unknown_kind_raises():
    with pytest.raises(ValueError, match="вид книги"):
        BookProfile(year=2026, name="X", kind="weird", output_path="x.xlsx")
