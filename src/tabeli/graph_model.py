"""Единая модель графика работы.

График состоит из бригад (строк в месяце). У каждой бригады для каждого месяца
хранится список дней. День — это либо часы работы (с необязательными ночными
часами), либо код выходного (``В``, ``Вд``) или другой буквенный код, либо пустая
ячейка.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

OFF_CODES = frozenset({"В", "Вд"})

MONTH_NAMES = (
    "январь", "февраль", "март", "апрель", "май", "июнь",
    "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь",
)  # fmt: skip


@dataclass(frozen=True, slots=True)
class Day:
    """Один день одной бригады."""

    code: str | None = None
    hours: float | None = None
    night: float | None = None

    @property
    def is_empty(self) -> bool:
        return self.code is None and self.hours is None

    @property
    def is_work(self) -> bool:
        return self.hours is not None and self.hours > 0

    @property
    def is_off(self) -> bool:
        return self.code in OFF_CODES


@dataclass(slots=True)
class Brigade:
    """Одна строка графика (бригада) на протяжении года."""

    number: int
    months: dict[int, tuple[Day, ...]] = field(default_factory=dict)
    # откуда взято: месяц -> (строка смен, строка ночных или None); для диагностики
    source_rows: dict[int, tuple[int, int | None]] = field(default_factory=dict)

    def hours(self, month: int) -> float:
        """Сумма часов смен за месяц (ночные часы в неё не входят)."""
        return sum(d.hours for d in self.months[month] if d.hours is not None)

    def night_hours(self, month: int) -> float:
        return sum(d.night for d in self.months[month] if d.night is not None)

    def work_days(self, month: int) -> int:
        return sum(1 for d in self.months[month] if d.is_work)

    def off_days(self, month: int) -> int:
        return sum(1 for d in self.months[month] if d.is_off)


@dataclass(slots=True)
class Graph:
    """График работы: название, год и бригады."""

    name: str
    year: int
    source: Path
    sheet: str
    brigades: tuple[Brigade, ...] = ()
    description: str = ""
    period: str | None = None
    warnings: list[str] = field(default_factory=list)


@dataclass(slots=True)
class FileResult:
    """Результат разбора xlsx-файла: найденные графики и пропущенные листы."""

    graphs: list[Graph] = field(default_factory=list)
    skipped: list[tuple[str, str]] = field(default_factory=list)  # (лист, причина)
