"""Подсказки: какому графику и бригаде соответствует код графика из DBF.

Норма часов в KALEND (FOND_CH) для кода графика равна сумме часов строки графика за
месяц. Сравниваем помесячные нормы кода с суммами часов каждой бригады каждого графика.

Два уровня подсказки:

* ``UNIQUE`` — совпали ВСЕ сравниваемые месяцы (допуск 0,5 ч) ровно у одной строки
  (с учётом приоритета базовых заводских графиков над оперативным дежурством и
  индивидуальными буквенными графиками при одинаковых нормах);
* ``PROBABLE`` — точного совпадения нет, но одна строка совпала почти во всех месяцах и
  заметно лучше остальных (так выглядят графики «по 115 ч»: отдельные месяцы отличаются
  от нормы на целые смены). Такую подсказку нужно подтвердить глазами.

Это только ПОДСКАЗКА. Календарь в DBF может быть неточным или ещё не заполненным
(на новый год он появляется позже графиков), поэтому окончательное назначение
всегда за человеком, а сохранённое назначение главнее любой подсказки.
"""

from __future__ import annotations

from collections.abc import Iterable, Mapping
from dataclasses import dataclass

from tabeli.dbf_reader import Norm
from tabeli.graph_model import Brigade, Graph, schedule_tier

TOLERANCE_HOURS = 0.5  # допуск при сравнении месячной нормы и суммы часов бригады
MIN_MONTHS = 3  # меньше месяцев сравнивать нельзя: совпадение будет случайным

# Условия для уровня PROBABLE
FUZZY_MIN_MONTHS = 8  # сравнивать нужно не меньше стольких месяцев
FUZZY_MIN_MATCHED = 8  # из них должно совпасть не меньше стольких …
FUZZY_MIN_SHARE = 2 / 3  # … и не меньше такой доли
FUZZY_MIN_LEAD = 2  # лидер опережает второе место не меньше чем на столько месяцев

UNIQUE = "unique"  # совпала ровно одна строка графика
PROBABLE = "probable"  # одна строка совпала почти полностью и явно лучше остальных
AMBIGUOUS = "ambiguous"  # точно совпало несколько разных строк одного уровня приоритета
NONE = "none"  # подходящей строки нет
NO_CALENDAR = "no_calendar"  # в календаре нет данных для сравнения


@dataclass(frozen=True, slots=True)
class Candidate:
    """Строка графика, подходящая под код."""

    graph_name: str
    sheet: str
    source: str  # имя файла
    brigade: int


@dataclass(frozen=True, slots=True)
class Suggestion:
    status: str
    candidates: tuple[Candidate, ...] = ()
    months_compared: int = 0
    mismatched_months: tuple[int, ...] = ()  # месяцы, где норма и график расходятся


@dataclass(frozen=True, slots=True)
class _Row:
    candidate: Candidate
    brigade: Brigade
    tier: int
    compared: tuple[int, ...]
    mismatched: tuple[int, ...]

    @property
    def matched(self) -> int:
        return len(self.compared) - len(self.mismatched)


def _daily_fingerprint(brigade: Brigade) -> tuple:
    return tuple(
        tuple((d.code, d.hours, d.night) for d in brigade.months[m]) for m in sorted(brigade.months)
    )


def _graph_sort_key(graph: Graph) -> tuple[int, bool]:
    return (schedule_tier(graph), "копия" in graph.source.stem.lower())


def _unique_rows(graphs: Iterable[Graph]) -> list[tuple[Candidate, Brigade, int]]:
    """Бригады всех графиков; среди одноимённых с одинаковыми месячными часами
    первым берётся основной график (а не «оперативное дежурство» или «Копия …»)."""
    ordered_graphs = sorted(graphs, key=_graph_sort_key)
    seen: set[tuple] = set()
    rows: list[tuple[Candidate, Brigade, int]] = []
    for graph in ordered_graphs:
        tier = schedule_tier(graph)
        for brigade in graph.brigades:
            key = (
                graph.name,
                brigade.number,
                tuple(round(brigade.hours(m), 2) for m in sorted(brigade.months)),
            )
            if key in seen:
                continue
            seen.add(key)
            candidate = Candidate(graph.name, graph.sheet, graph.source.name, brigade.number)
            rows.append((candidate, brigade, tier))
    return rows


def _compare(
    candidate: Candidate, brigade: Brigade, tier: int, usable: Mapping[int, float]
) -> _Row:
    compared = tuple(sorted(set(brigade.months) & set(usable)))
    mismatched = tuple(m for m in compared if abs(brigade.hours(m) - usable[m]) > TOLERANCE_HOURS)
    return _Row(candidate, brigade, tier, compared, mismatched)


def _resolve_exact(exact: list[_Row]) -> list[_Row]:
    """При совпадении нескольких графиков предпочесть базовый заводской график (tier 0)
    специализированным буквенным/дежурным, а полные подневные дубликаты схлопнуть."""
    best_tier = min(row.tier for row in exact)
    preferred = [row for row in exact if row.tier == best_tier]
    if len(preferred) <= 1:
        return preferred
    # Если все кандидаты лучшего уровня по дням и ночным полностью идентичны
    # (например, «1» из 1.xlsx и встроенный лист «календарь»), предпочитаем числовой номер.
    # Схлопываем только встроенный «календарь», а разные номера графиков с одинаковыми
    # днями остаются неоднозначными — выбирает человек.
    fingerprints = {_daily_fingerprint(row.brigade) for row in preferred}
    if len(fingerprints) == 1:
        named = [r for r in preferred if r.candidate.graph_name.lower() != "календарь"]
        if named and len(named) < len(preferred):
            return named
    return preferred


def suggest_for_norms(norms: Mapping[int, Norm], graphs: Iterable[Graph]) -> Suggestion:
    """Подсказка для одного кода: его нормы по месяцам против всех бригад всех графиков."""
    usable = {month: n.hours for month, n in norms.items() if n.hours and n.hours > 0}
    if len(usable) < MIN_MONTHS:
        return Suggestion(NO_CALENDAR)

    rows = [
        row
        for candidate, brigade, tier in _unique_rows(graphs)
        if len((row := _compare(candidate, brigade, tier, usable)).compared) >= MIN_MONTHS
    ]
    if not rows:
        return Suggestion(NONE)

    exact = [row for row in rows if not row.mismatched]
    if exact:
        resolved = _resolve_exact(exact)
        status = UNIQUE if len(resolved) == 1 else AMBIGUOUS
        return Suggestion(
            status,
            tuple(row.candidate for row in resolved),
            months_compared=max(len(row.compared) for row in resolved),
        )

    ranked = sorted(rows, key=lambda row: (-row.matched, len(row.mismatched), row.tier))
    best = ranked[0]
    runner_up = ranked[1].matched if len(ranked) > 1 else 0
    compared = len(best.compared)
    if (
        compared >= FUZZY_MIN_MONTHS
        and best.matched >= FUZZY_MIN_MATCHED
        and best.matched >= FUZZY_MIN_SHARE * compared
        and best.matched - runner_up >= FUZZY_MIN_LEAD
    ):
        return Suggestion(
            PROBABLE,
            (best.candidate,),
            months_compared=compared,
            mismatched_months=best.mismatched,
        )
    return Suggestion(NONE, months_compared=max(len(row.compared) for row in rows))


def autofill_candidate(suggestion: Suggestion) -> Candidate | None:
    """Что подставить в назначение автоматически.

    Только точное однозначное совпадение. «Вероятно», «неоднозначно» и «нет подсказки»
    остаются «не определено»: человек назначает график и бригаду сам.
    """
    if suggestion.status == UNIQUE and len(suggestion.candidates) == 1:
        return suggestion.candidates[0]
    return None


def suggest_all(
    norms_by_code: Mapping[str, Mapping[int, Norm]], graphs: Iterable[Graph]
) -> dict[str, Suggestion]:
    """Подсказки для всех кодов графиков."""
    graph_list = list(graphs)
    return {code: suggest_for_norms(norms, graph_list) for code, norms in norms_by_code.items()}
