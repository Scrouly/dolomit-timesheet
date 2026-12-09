"""Тесты чтения DBF на синтетических файлах."""

from __future__ import annotations

import dataclasses
from datetime import date

import pytest

from dbf_factory import (
    DOLGN_FIELDS,
    KALEND_FIELDS,
    LSCHET_FIELDS,
    OTDEL_FIELDS,
    person_row,
    write_dbf,
)
from tabeli.dbf_reader import (
    Norm,
    Person,
    is_leader_person,
    person_sort_key,
    read_departments,
    read_norms,
    read_people,
    read_positions,
    worked_in_month,
    worked_in_period,
)


@pytest.fixture
def dbf_dir(tmp_path):
    write_dbf(
        tmp_path / "LSCHET.DBF",
        LSCHET_FIELDS,
        [
            person_row(101, "Петров Пётр Петрович", uch="01", code="90"),
            person_row(102, "Сидоров Семён", uch="02", code="93", DATA_UVL=date(2026, 3, 15)),
            person_row(103, "Фёдоров Фёдор", no="18", uch="30", code="01", DNRAB=None),
            person_row(104, "Удалённый Работник", uch="01"),
        ],
        deleted=frozenset({3}),
    )
    write_dbf(
        tmp_path / "OTDEL.DBF",
        OTDEL_FIELDS,
        [
            {"NO": "07", "UCH": "01", "ONAMED": "1-я см. Пирог"},
            {"NO": "07", "UCH": "30", "ONAMED": "ИТР"},
        ],
    )
    write_dbf(
        tmp_path / "DOLGN.DBF",
        DOLGN_FIELDS,
        [{"DSHIFR": 83, "DNAME": "Слесарь-ремонтник"}, {"DSHIFR": 5, "DNAME": "Мастер"}],
    )
    write_dbf(
        tmp_path / "KALEND.DBF",
        KALEND_FIELDS,
        [
            {"GOD": 2026, "MES": 1, "PR_DN": "90", "FOND_CH": 130.5, "KOL_RD": 12},
            {"GOD": 2026, "MES": 2, "PR_DN": "90", "FOND_CH": 161, "KOL_RD": 14},
            {"GOD": 2026, "MES": 1, "PR_DN": "01", "FOND_CH": 151, "KOL_RD": 19},
            {"GOD": 2025, "MES": 1, "PR_DN": "90", "FOND_CH": 999, "KOL_RD": 1},
            {"GOD": 2026, "MES": 3, "PR_DN": "93", "FOND_CH": None, "KOL_RD": None},
        ],
    )
    return tmp_path


def test_person_has_only_allowed_fields():
    names = {f.name for f in dataclasses.fields(Person)}
    assert names == {
        "tn", "fio", "no", "uch", "position_code", "grade", "schedule_code", "hired", "dismissed",
        "category_code",
    }  # fmt: skip


def test_read_people_returns_clean_values_and_skips_deleted(dbf_dir):
    people = read_people(dbf_dir)
    assert [p.tn for p in people] == [101, 102, 103]  # 104 помечен удалённым
    first = people[0]
    assert first.fio == "Петров Пётр Петрович"
    assert (first.no, first.uch, first.schedule_code) == ("07", "01", "90")
    assert (first.position_code, first.grade) == (83, 4)
    assert first.hired == date(2010, 3, 1) and first.dismissed is None
    assert people[2].hired is None


def test_read_people_filters_by_department_and_section(dbf_dir):
    assert [p.tn for p in read_people(dbf_dir, no="07")] == [101, 102]
    assert [p.tn for p in read_people(dbf_dir, no="07", uch="02")] == [102]
    assert [p.tn for p in read_people(dbf_dir, no="18")] == [103]


def test_departments_and_positions(dbf_dir):
    assert read_departments(dbf_dir) == {("07", "01"): "1-я см. Пирог", ("07", "30"): "ИТР"}
    assert read_positions(dbf_dir) == {83: "Слесарь-ремонтник", 5: "Мастер"}


def test_norms_for_year(dbf_dir):
    norms = read_norms(dbf_dir, 2026)
    assert norms["90"] == {1: Norm(130.5, 12), 2: Norm(161.0, 14)}
    assert norms["01"] == {1: Norm(151.0, 19)}
    assert "93" not in norms  # месяц без нормы пропускается, пустой код не создаётся


def test_norms_for_year_without_data_is_empty(dbf_dir):
    assert read_norms(dbf_dir, 2027) == {}


def test_file_names_are_case_insensitive(dbf_dir):
    (dbf_dir / "OTDEL.DBF").rename(dbf_dir / "otdel.dbf")
    assert ("07", "01") in read_departments(dbf_dir)


def test_missing_file_gives_clear_message(tmp_path):
    with pytest.raises(FileNotFoundError, match="LSCHET.DBF"):
        read_people(tmp_path)


@pytest.mark.parametrize(
    ("hired", "dismissed", "expected"),
    [
        (date(2010, 1, 1), None, True),
        (None, None, True),  # даты приёма нет — нижней границы нет
        (date(2026, 4, 1), None, False),  # принят после конца месяца
        (date(2026, 3, 31), None, True),  # принят в последний день месяца
        (date(2010, 1, 1), date(2026, 2, 28), False),  # уволен до начала месяца
        (date(2010, 1, 1), date(2026, 3, 1), True),  # уволен в первый день месяца
        (date(2010, 1, 1), date(2026, 3, 15), True),  # уволен в середине месяца
    ],
)
def test_worked_in_month(hired, dismissed, expected):
    person = Person(1, "X", "07", "01", 1, 1, "90", hired, dismissed)
    assert worked_in_month(person, 2026, 3) is expected


def test_worked_in_period_for_whole_year():
    person = Person(1, "X", "07", "01", 1, 1, "90", date(2010, 1, 1), date(2025, 12, 31))
    assert not worked_in_period(person, date(2026, 1, 1), date(2026, 12, 31))
    person = Person(1, "X", "07", "01", 1, 1, "90", date(2010, 1, 1), date(2026, 1, 1))
    assert worked_in_period(person, date(2026, 1, 1), date(2026, 12, 31))


# ------------------------------------------------------------------ категория, ГПХ, пустые файлы


@pytest.mark.parametrize(
    ("kateg", "letter"),
    [(3, "Р"), (13, "Р"), (1, ""), (2, "С"), (11, "С"), (12, "С"), (None, ""), (7, "")],
)
def test_person_category_letter(kateg, letter):
    person = Person(1, "X", "07", "01", 1, 1, "90", None, None, kateg)
    assert person.category == letter


def test_is_leader_and_person_sort_key():
    worker = Person(5, "Рабочий", "07", "01", 83, 4, "41", None, None, 1)
    staff = Person(10, "Инженер", "07", "30", 12, None, "90", None, None, 2)
    leader_low = Person(20, "Мастер", "07", "01", 5, None, "90", None, None, 13)
    leader_high = Person(30, "Начальник", "07", "30", 6, None, "90", None, None, 3)
    manual_leader = Person(25, "Безкода", "07", "30", None, None, "90", None, None, None)

    assert not is_leader_person(worker, "Слесарь")
    assert not is_leader_person(staff, "Инженер")
    assert is_leader_person(leader_low)
    assert is_leader_person(leader_high)
    assert is_leader_person(manual_leader, "Начальник участка")
    assert not is_leader_person(manual_leader, "Слесарь-ремонтник")

    ordered = sorted(
        [(worker, "Слесарь"), (leader_high, "Начальник"), (staff, "Инженер"), (leader_low, "Мастер")],
        key=lambda item: person_sort_key(item[0], item[1]),
    )
    assert [p.tn for p, _ in ordered] == [20, 30, 5, 10]


def test_read_people_reads_category(dbf_dir):
    assert read_people(dbf_dir)[0].category_code == 2  # person_row: KATEG=2


def test_read_people_by_tns_and_without_contracts(tmp_path):
    write_dbf(
        tmp_path / "LSCHET.DBF",
        LSCHET_FIELDS,
        [
            person_row(1, "А Б", no="07"),
            person_row(2, "В Г", no="40"),  # договор ГПХ
            person_row(3, "Д Е", no="18"),
        ],
    )
    assert [p.tn for p in read_people(tmp_path, tns=[3, 2])] == [2, 3]
    assert [p.tn for p in read_people(tmp_path, exclude_contracts=True)] == [1, 3]


def test_missing_or_empty_kalend_gives_no_norms(dbf_dir):
    (dbf_dir / "KALEND.DBF").write_bytes(b"")
    assert read_norms(dbf_dir, 2026) == {}
    (dbf_dir / "KALEND.DBF").unlink()
    assert read_norms(dbf_dir, 2026) == {}


def test_empty_required_file_is_a_clear_error(tmp_path):
    (tmp_path / "LSCHET.DBF").write_bytes(b"")
    with pytest.raises(ValueError, match="пуст"):
        read_people(tmp_path)


def test_department_title_with_empty_section():
    from tabeli.dbf_reader import department_title

    deps = {("18", ""): "Автоколонна", ("07", "00"): "Цех №7", ("07", "01"): "1-я см."}
    assert department_title(deps, "18") == "Автоколонна"
    assert department_title(deps, "07") == "Цех №7"
    assert department_title(deps, "07", "01") == "1-я см."
    assert department_title(deps, "99") == "подразделение 99"
    assert department_title(deps, "07", override="Своё") == "Своё"
