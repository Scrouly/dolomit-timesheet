"""Чтение DBF-файлов старой системы (только чтение, ничего не изменяется).

Читаем четыре файла: LSCHET (люди), OTDEL (подразделения), DOLGN (должности),
KALEND (нормы часов по кодам графиков; необязателен).

Защита персональных данных: в LSCHET есть паспортные данные, адреса и оклады.
Наружу отдаются только поля из PERSON_FIELDS; всё остальное из записи сразу
отбрасывается и никуда не сохраняется.
"""

from __future__ import annotations

import calendar
from collections.abc import Iterable, Iterator
from dataclasses import dataclass
from datetime import date
from pathlib import Path

from dbfread import DBF

ENCODING = "cp866"
CONTRACT_DEPARTMENT = "40"  # подразделение 40 («Договора» ГПХ, должность «*»)

# Единственные поля LSCHET, которые программа имеет право читать.
PERSON_FIELDS = (
    "TN",
    "FIO",
    "NO",
    "UCH",
    "SHDOLGN",
    "RAZR",
    "PR_DN",
    "DNRAB",
    "DATA_UVL",
    "KATEG",
)

_LEADER_CATEGORIES = frozenset({3, 13})
_STAFF_CATEGORIES = frozenset({2, 11, 12})
_LEADER_POSITION_KEYWORDS = (
    "руководител",
    "директор",
    "начальник",
    "заведующ",
    "мастер",
    "заместител",
    "главн",
)


def category_letter(category_code: int | None) -> str:
    """Буквенный код категории для колонки «Категория» табеля: «Р» (руководитель) или «С» (специалист)."""
    if category_code in _LEADER_CATEGORIES:
        return "Р"
    if category_code in _STAFF_CATEGORIES:
        return "С"
    return ""


def is_leader_person(person: Person | None, position_name: str = "") -> bool:
    """Относится ли сотрудник к руководителям («Р» в LSCHET или руководящая должность)."""
    if person is not None and person.category_code is not None:
        return person.category_code in _LEADER_CATEGORIES
    pos = position_name.strip().lower()
    return any(word in pos for word in _LEADER_POSITION_KEYWORDS)


def person_sort_key(person: Person, position_name: str = "") -> tuple[int, int]:
    """Ключ сортировки: сначала все руководители (по ТН), затем остальные сотрудники (по ТН)."""
    return (0 if is_leader_person(person, position_name) else 1, person.tn)


@dataclass(frozen=True, slots=True)
class Person:
    """Сотрудник (только разрешённые поля)."""

    tn: int  # табельный номер — главный идентификатор (ФИО для сопоставления не годится)
    fio: str
    no: str  # подразделение (цех)
    uch: str  # участок
    position_code: int | None  # SHDOLGN
    grade: int | None  # разряд (RAZR)
    schedule_code: str  # PR_DN — код графика
    hired: date | None
    dismissed: date | None
    category_code: int | None = None  # KATEG (не ПДн: код категории Р/С)

    @property
    def category(self) -> str:
        """«Р» (руководитель), «С» (специалист/служащий) или пустая строка."""
        return category_letter(self.category_code)


@dataclass(frozen=True, slots=True)
class Norm:
    """Норма месяца для кода графика (KALEND)."""

    hours: float
    work_days: int | None


def _open(folder: str | Path, name: str, *, required: bool = True) -> DBF | None:
    folder = Path(folder)
    wanted = name.lower()
    path = None
    if folder.is_dir():
        path = next((p for p in folder.iterdir() if p.name.lower() == wanted), None)
    if path is None:
        if not required:
            return None
        raise FileNotFoundError(f"Не найден файл {name} в папке {folder}")
    if path.stat().st_size == 0:
        if not required:
            return None
        raise ValueError(f"Файл {path.name} в папке {folder} пуст (0 байт)")
    return DBF(path, encoding=ENCODING, ignore_missing_memofile=True, char_decode_errors="replace")


def _text(value: object) -> str:
    return "" if value is None else str(value).strip()


def _int(value: object) -> int | None:
    return None if value is None else int(value)


def iter_people(folder: str | Path) -> Iterator[Person]:
    """Все сотрудники из LSCHET (удалённые записи пропускаются)."""
    table = _open(folder, "LSCHET.DBF", required=True)
    assert table is not None
    for record in table:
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
            category_code=_int(record.get("KATEG")),
        )


def read_people(
    folder: str | Path,
    no: str | None = None,
    uch: str | None = None,
    *,
    tns: Iterable[int] | None = None,
    exclude_contracts: bool = False,
) -> list[Person]:
    """Сотрудники с необязательным отбором по цеху, участку, списку ТН и исключением ГПХ (NO=40)."""
    wanted_tns = set(tns) if tns is not None else None
    return [
        person
        for person in iter_people(folder)
        if (no is None or person.no == no)
        and (uch is None or person.uch == uch)
        and (wanted_tns is None or person.tn in wanted_tns)
        and (not exclude_contracts or person.no != CONTRACT_DEPARTMENT)
    ]


def read_departments(folder: str | Path) -> dict[tuple[str, str], str]:
    """(подразделение, участок) -> название."""
    table = _open(folder, "OTDEL.DBF", required=True)
    assert table is not None
    return {
        (_text(r.get("NO")), _text(r.get("UCH"))): _text(r.get("ONAMED"))
        for r in table
    }


def department_title(
    departments: dict[tuple[str, str], str],
    no: str | None,
    uch: str | None = None,
    override: str | None = None,
) -> str:
    """Название подразделения из OTDEL (учитывает пустой UCH='' и UCH='00' у цехов)."""
    if override:
        return override
    if not no:
        return "Выбранный список работников"
    for key in ((no, uch), (no, ""), (no, "00")):
        if key[1] is not None and departments.get(key):
            return departments[key]
    return f"подразделение {no}"


def read_positions(folder: str | Path) -> dict[int, str]:
    """Код должности -> название."""
    table = _open(folder, "DOLGN.DBF", required=True)
    assert table is not None
    positions: dict[int, str] = {}
    for record in table:
        code = _int(record.get("DSHIFR"))
        if code is not None:
            positions[code] = _text(record.get("DNAME"))
    return positions


def read_norms(folder: str | Path, year: int) -> dict[str, dict[int, Norm]]:
    """Код графика -> {месяц: норма} за указанный год.

    Если файл KALEND.DBF отсутствует, пуст (0 байт) или год ещё не заполнен,
    возвращается пустой словарь (программа работает штатно без автоподсказок).
    """
    table = _open(folder, "KALEND.DBF", required=False)
    if table is None:
        return {}
    norms: dict[str, dict[int, Norm]] = {}
    for record in table:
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
