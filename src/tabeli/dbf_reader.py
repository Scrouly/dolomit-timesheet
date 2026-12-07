"""Чтение DBF-файлов старой системы (только чтение, ничего не изменяется).

Читаем четыре файла: LSCHET (люди), OTDEL (подразделения), DOLGN (должности),
KALEND (нормы часов по кодам графиков).

Защита персональных данных: в LSCHET есть паспортные данные, адреса и оклады.
Наружу отдаются только поля из PERSON_FIELDS; всё остальное из записи сразу
отбрасывается и никуда не сохраняется.
"""

from __future__ import annotations

import calendar
from collections.abc import Iterator
from dataclasses import dataclass
from datetime import date
from pathlib import Path

from dbfread import DBF

ENCODING = "cp866"

# Единственные поля LSCHET, которые программа имеет право читать.
PERSON_FIELDS = ("TN", "FIO", "NO", "UCH", "SHDOLGN", "RAZR", "PR_DN", "DNRAB", "DATA_UVL")


@dataclass(frozen=True, slots=True)
class Person:
    """Сотрудник (только разрешённые поля)."""

    tn: int  # табельный номер — главный идентификатор (ФИО для сопоставления не годится)
    fio: str
    no: str  # подразделение (цех)
    uch: str  # участок
    position_code: int | None  # SHDOLGN
    grade: int | None  # разряд
    schedule_code: str  # PR_DN — код графика
    hired: date | None
    dismissed: date | None


@dataclass(frozen=True, slots=True)
class Norm:
    """Норма месяца для кода графика (KALEND)."""

    hours: float
    work_days: int | None


def _open(folder: str | Path, name: str) -> DBF:
    folder = Path(folder)
    wanted = name.lower()
    path = None
    if folder.is_dir():
        path = next((p for p in folder.iterdir() if p.name.lower() == wanted), None)
    if path is None:
        raise FileNotFoundError(f"Не найден файл {name} в папке {folder}")
    return DBF(path, encoding=ENCODING, ignore_missing_memofile=True, char_decode_errors="replace")


def _text(value: object) -> str:
    return "" if value is None else str(value).strip()


def _int(value: object) -> int | None:
    return None if value is None else int(value)


def iter_people(folder: str | Path) -> Iterator[Person]:
    """Все сотрудники из LSCHET (удалённые записи пропускаются)."""
    for record in _open(folder, "LSCHET.DBF"):
        tn = _int(record.get("TN"))
        if tn is None:
            continue
        yield Person(
            tn=tn,
            fio=_text(record.get("FIO")),
            no=_text(record.get("NO")),
            uch=_text(record.get("UCH")),
            position_code=_int(record.get("SHDOLGN")),
            grade=_int(record.get("RAZR")),
            schedule_code=_text(record.get("PR_DN")),
            hired=record.get("DNRAB"),
            dismissed=record.get("DATA_UVL"),
        )


def read_people(folder: str | Path, no: str | None = None, uch: str | None = None) -> list[Person]:
    """Сотрудники, при необходимости только одного подразделения и/или участка."""
    return [
        person
        for person in iter_people(folder)
        if (no is None or person.no == no) and (uch is None or person.uch == uch)
    ]


def read_departments(folder: str | Path) -> dict[tuple[str, str], str]:
    """(подразделение, участок) -> название."""
    return {
        (_text(r.get("NO")), _text(r.get("UCH"))): _text(r.get("ONAMED"))
        for r in _open(folder, "OTDEL.DBF")
    }


def read_positions(folder: str | Path) -> dict[int, str]:
    """Код должности -> название."""
    positions: dict[int, str] = {}
    for record in _open(folder, "DOLGN.DBF"):
        code = _int(record.get("DSHIFR"))
        if code is not None:
            positions[code] = _text(record.get("DNAME"))
    return positions


def read_norms(folder: str | Path, year: int) -> dict[str, dict[int, Norm]]:
    """Код графика -> {месяц: норма} за указанный год.

    Месяцы без нормы пропускаются; код, у которого нет ни одного месяца, не создаётся.
    Если год в календаре ещё не заполнен, результат пуст.
    """
    norms: dict[str, dict[int, Norm]] = {}
    for record in _open(folder, "KALEND.DBF"):
        if _int(record.get("GOD")) != year:
            continue
        hours = record.get("FOND_CH")
        month = _int(record.get("MES"))
        if hours is None or month is None:
            continue
        code = _text(record.get("PR_DN"))
        norms.setdefault(code, {})[month] = Norm(float(hours), _int(record.get("KOL_RD")))
    return norms


def worked_in_period(person: Person, start: date, end: date) -> bool:
    """Был ли человек в штате хотя бы один день периода [start, end].

    Принят не позже конца периода и (не уволен или уволен не раньше начала периода).
    Если даты приёма нет, нижней границы нет.
    """
    if person.hired is not None and person.hired > end:
        return False
    return not (person.dismissed is not None and person.dismissed < start)


def worked_in_month(person: Person, year: int, month: int) -> bool:
    last_day = calendar.monthrange(year, month)[1]
    return worked_in_period(person, date(year, month, 1), date(year, month, last_day))
