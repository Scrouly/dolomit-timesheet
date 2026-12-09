"""Единая модель графика работы.

График состоит из бригад (строк в месяце). У каждой бригады для каждого месяца
хранится список дней. День — это либо часы работы (с необязательными ночными
часами), либо код выходного (``В``, ``Вд``) или специального отпуска (``ОЖ``),
либо другой буквенный код, либо пустая ячейка.
"""

from __future__ import annotations

import calendar
import re
from dataclasses import dataclass, field
from pathlib import Path

OFF_CODES = frozenset({"В", "Вд"})
SCHEDULE_CODES = frozenset({"В", "Вд", "ОЖ"})

_BASE_GRAPH_NAME_RE = re.compile(r"\d+(?:\.\d+)?(?:_\d+)?")
_SECONDARY_MARKERS = (
    "оператив",
    "операт.",
    "опер.деж",
    "опер. деж",
    "дежур",
    "с февраля",
    "с марта",
    "с апреля",
    "январь 202",
)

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
    first_day_col: int = 2


@dataclass(slots=True)
class FileResult:
    """Результат разбора xlsx-файла: найденные графики и пропущенные листы."""

    graphs: list[Graph] = field(default_factory=list)
    skipped: list[tuple[str, str]] = field(default_factory=list)  # (лист, причина)


def schedule_tier(graph: Graph) -> int:
    """Приоритет графика при одинаковых нормах часов (0 — базовый заводской, 1 — буквенный,
    2 — оперативное дежурство / временный / с середины года)."""
    haystack = f"{graph.source.stem} {graph.description}".lower()
    if any(marker in haystack for marker in _SECONDARY_MARKERS):
        return 2
    if _BASE_GRAPH_NAME_RE.fullmatch(graph.name) or graph.name.lower() == "календарь":
        return 0
    return 1


def make_ozh_graph(year: int) -> Graph:
    """Встроенный график «ОЖ» (отпуск по уходу за ребёнком до 3 лет: код «ОЖ» во все дни года)."""
    brigade = Brigade(number=1)
    for month in range(1, 13):
        days_in_month = calendar.monthrange(year, month)[1]
        brigade.months[month] = tuple(Day(code="ОЖ") for _ in range(days_in_month))
    return Graph(
        name="ОЖ",
        year=year,
        source=Path("ОЖ.xlsx"),
        sheet="ОЖ",
        brigades=(brigade,),
        description="Социальный отпуск по уходу за ребёнком до 3 лет",
    )
