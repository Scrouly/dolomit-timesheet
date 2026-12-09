"""Тесты подсказок: код графика из DBF -> строка графика по нормам часов."""

from __future__ import annotations

from pathlib import Path

from tabeli.dbf_reader import Norm
from tabeli.graph_model import Brigade, Day, Graph
from tabeli.suggest import (
    AMBIGUOUS,
    NO_CALENDAR,
    NONE,
    PROBABLE,
    UNIQUE,
    suggest_all,
    suggest_for_norms,
)


def make_graph(name: str, brigades: dict[int, list[float]], source: str = "f.xlsx") -> Graph:
    """График, у которого сумма часов бригады по месяцам равна заданным числам."""
    built = []
    for number, hours in brigades.items():
        brigade = Brigade(number=number)
        for month, value in enumerate(hours, start=1):
            brigade.months[month] = (Day(hours=value), Day(code="В"))
        built.append(brigade)
    return Graph(name=name, year=2026, source=Path(source), sheet="Лист1", brigades=tuple(built))


def norms_of(hours: list[float]) -> dict[int, Norm]:
    return {month: Norm(value, None) for month, value in enumerate(hours, start=1)}


YEAR_A = [161, 149.5, 165, 168.5, 184, 176.5, 180, 172.5, 172.5, 161, 172.5, 161]
YEAR_B = [165, 145.5, 161, 184, 176.5, 168.5, 176.5, 180, 172.5, 172.5, 161, 161]
YEAR_C = [154, 154, 183, 172, 165, 176, 165, 165, 184, 165, 165, 176]


def test_unique_match():
    graphs = [make_graph("2.1", {1: YEAR_A, 2: YEAR_B}), make_graph("4", {1: YEAR_C})]
    result = suggest_for_norms(norms_of(YEAR_B), graphs)
    assert result.status == UNIQUE
    (candidate,) = result.candidates
    assert (candidate.graph_name, candidate.brigade) == ("2.1", 2)
    assert result.months_compared == 12


def test_tolerance_is_half_an_hour():
    graphs = [make_graph("2.1", {1: YEAR_A})]
    near = [h + 0.5 for h in YEAR_A]
    far = [h + 0.6 for h in YEAR_A]
    assert suggest_for_norms(norms_of(near), graphs).status == UNIQUE
    assert suggest_for_norms(norms_of(far), graphs).status == NONE


def test_ambiguous_when_two_different_graphs_match():
    graphs = [make_graph("2.1", {1: YEAR_A}), make_graph("7.7", {3: YEAR_A})]
    result = suggest_for_norms(norms_of(YEAR_A), graphs)
    assert result.status == AMBIGUOUS
    assert {(c.graph_name, c.brigade) for c in result.candidates} == {("2.1", 1), ("7.7", 3)}


def test_identical_sheets_from_different_files_are_not_ambiguous():
    graphs = [
        make_graph("2_1", {1: YEAR_A}, source="Табель_7.xlsx"),
        make_graph("2_1", {1: YEAR_A}, source="Табель_Диспетчера.xlsx"),
    ]
    result = suggest_for_norms(norms_of(YEAR_A), graphs)
    assert result.status == UNIQUE
    assert len(result.candidates) == 1


def test_no_match():
    graphs = [make_graph("2.1", {1: YEAR_A})]
    assert suggest_for_norms(norms_of(YEAR_C), graphs).status == NONE


def test_no_calendar_when_norms_missing_or_too_short():
    graphs = [make_graph("2.1", {1: YEAR_A})]
    assert suggest_for_norms({}, graphs).status == NO_CALENDAR
    assert suggest_for_norms(norms_of(YEAR_A[:2]), graphs).status == NO_CALENDAR


def test_quarter_graph_is_compared_on_its_months_only():
    quarter = make_graph("2г", {1: YEAR_A[:3]})
    result = suggest_for_norms(norms_of(YEAR_A), [quarter])
    assert result.status == UNIQUE
    assert result.months_compared == 3


def test_partially_filled_calendar_is_compared_on_common_months():
    graphs = [make_graph("2.1", {1: YEAR_A, 2: YEAR_B})]
    result = suggest_for_norms(norms_of(YEAR_A[:4]), graphs)
    assert result.status == UNIQUE
    assert result.months_compared == 4


def test_zero_norm_month_is_skipped():
    graphs = [make_graph("2.1", {1: YEAR_A})]
    norms = norms_of(YEAR_A)
    norms[5] = Norm(0.0, 0)
    result = suggest_for_norms(norms, graphs)
    assert result.status == UNIQUE
    assert result.months_compared == 11


def test_suggest_all_returns_result_per_code():
    graphs = [make_graph("2.1", {1: YEAR_A})]
    result = suggest_all({"41": norms_of(YEAR_A), "99": norms_of(YEAR_C)}, graphs)
    assert result["41"].status == UNIQUE
    assert result["99"].status == NONE


def test_accepts_one_shot_iterables():
    graphs = (make_graph("2.1", {1: YEAR_A}) for _ in range(1))
    assert suggest_for_norms(norms_of(YEAR_C), graphs).status == NONE


def _shifted(hours: list[float], months: list[int], delta: float = 11.5) -> list[float]:
    return [h + delta if m in months else h for m, h in enumerate(hours, start=1)]


def test_probable_when_a_few_months_differ():
    # в графике «по 115 ч» отдельные месяцы отличаются от нормы на целые смены
    graphs = [make_graph("2.2", {1: YEAR_A, 2: YEAR_B})]
    result = suggest_for_norms(norms_of(_shifted(YEAR_A, [4, 10])), graphs)
    assert result.status == PROBABLE
    (candidate,) = result.candidates
    assert (candidate.graph_name, candidate.brigade) == ("2.2", 1)
    assert result.months_compared == 12
    assert result.mismatched_months == (4, 10)


def test_exact_match_beats_probable():
    graphs = [make_graph("2.2", {1: YEAR_A})]
    result = suggest_for_norms(norms_of(YEAR_A), graphs)
    assert result.status == UNIQUE
    assert result.mismatched_months == ()


def test_not_probable_when_too_many_months_differ():
    graphs = [make_graph("2.2", {1: YEAR_A})]
    result = suggest_for_norms(norms_of(_shifted(YEAR_A, [1, 2, 3, 4, 5])), graphs)
    assert result.status == NONE


def test_not_probable_when_leader_is_not_clear():
    graphs = [make_graph("2.2", {1: YEAR_A}), make_graph("2.3", {1: YEAR_A})]
    result = suggest_for_norms(norms_of(_shifted(YEAR_A, [4, 10])), graphs)
    assert result.status == NONE


def test_not_probable_when_runner_up_is_close():
    # вторая строка совпадает с нормой почти так же хорошо — лидера нет
    close = _shifted(YEAR_A, [1])
    graphs = [make_graph("2.2", {1: YEAR_A, 2: close})]
    result = suggest_for_norms(norms_of(_shifted(YEAR_A, [4, 10])), graphs)
    assert result.status == NONE


def test_quarter_graph_is_never_probable():
    quarter = make_graph("2г", {1: YEAR_A[:3]})
    result = suggest_for_norms(norms_of(_shifted(YEAR_A, [2])), [quarter])
    assert result.status == NONE


def test_only_exact_unique_suggestion_is_autofilled():
    from tabeli.suggest import autofill_candidate

    graphs = [make_graph("2.2", {1: YEAR_A, 2: YEAR_B})]
    unique = suggest_for_norms(norms_of(YEAR_A), graphs)
    probable = suggest_for_norms(norms_of(_shifted(YEAR_A, [4, 10])), graphs)
    ambiguous = suggest_for_norms(
        norms_of(YEAR_A), [make_graph("2.1", {1: YEAR_A}), make_graph("7.7", {3: YEAR_A})]
    )
    none = suggest_for_norms(norms_of(YEAR_C), graphs)
    no_calendar = suggest_for_norms({}, graphs)

    candidate = autofill_candidate(unique)
    assert candidate is not None and (candidate.graph_name, candidate.brigade) == ("2.2", 1)
    # «вероятно», «неоднозначно», «нет» — человек назначает сам, они остаются «не определено»
    assert probable.status == PROBABLE
    for suggestion in (probable, ambiguous, none, no_calendar):
        assert autofill_candidate(suggestion) is None


# ------------------------------------------------------------------ приоритет базовых графиков


def test_base_graph_beats_lettered_and_duty_variants():
    graphs = [
        make_graph("2.1", {1: YEAR_A}, source="2.1 - оперативное дежурство.xlsx"),
        make_graph("1б", {1: YEAR_A}, source="1б.xlsx"),
        make_graph("2.1", {1: YEAR_A}, source="2.1.xlsx"),
    ]
    result = suggest_for_norms(norms_of(YEAR_A), graphs)
    assert result.status == UNIQUE
    (candidate,) = result.candidates
    assert (candidate.graph_name, candidate.source) == ("2.1", "2.1.xlsx")


def test_lettered_beats_duty_when_no_base():
    graphs = [
        make_graph("1м", {1: YEAR_A}, source="1м.xlsx"),
        make_graph("7", {1: YEAR_A}, source="7 оперативное дежурство.xlsx"),
    ]
    result = suggest_for_norms(norms_of(YEAR_A), graphs)
    assert result.status == UNIQUE and result.candidates[0].graph_name == "1м"


def test_builtin_calendar_collapses_into_numbered_graph():
    graphs = [make_graph("календарь", {1: YEAR_A}), make_graph("1", {1: YEAR_A}, source="1.xlsx")]
    result = suggest_for_norms(norms_of(YEAR_A), graphs)
    assert result.status == UNIQUE and result.candidates[0].graph_name == "1"


def test_copy_file_does_not_replace_main_graph():
    from tabeli.graph_model import schedule_tier

    main = make_graph("4", {1: YEAR_C}, source="4.xlsx")
    copy = make_graph("4", {1: YEAR_C}, source="Копия 4.xlsx")
    result = suggest_for_norms(norms_of(YEAR_C), [copy, main])
    assert result.status == UNIQUE and result.candidates[0].source == "4.xlsx"
    assert schedule_tier(main) == schedule_tier(copy) == 0
