"""Проверка на настоящих DBF. Запускается только если задана TABELI_DBF_DIR.

    set TABELI_DBF_DIR=D:\\dbf        (Windows)
    python -m pytest tests/test_real_dbf.py

Настоящие DBF содержат персональные данные и в репозиторий не кладутся.
"""

from __future__ import annotations

import os
from pathlib import Path

import pytest

from tabeli.dbf_reader import read_departments, read_norms, read_people, read_positions
from tabeli.graph_parser import load_graphs
from tabeli.suggest import PROBABLE, UNIQUE, suggest_all

DBF_DIR = os.environ.get("TABELI_DBF_DIR")
GRAPHS = Path(__file__).parent / "data" / "graphs"

pytestmark = pytest.mark.skipif(not DBF_DIR, reason="не задана TABELI_DBF_DIR")


def test_people_departments_positions_are_readable():
    people = read_people(DBF_DIR)
    assert len(people) > 1000
    assert all(p.tn > 0 for p in people)
    # в данных бывают единичные записи без ФИО — это особенность DBF, а не ошибка чтения
    assert sum(1 for p in people if not p.fio) <= 5
    assert read_departments(DBF_DIR)
    assert read_positions(DBF_DIR)


def test_codes_of_known_graphs_are_suggested():
    graphs = load_graphs([GRAPHS], year=2026)
    result = suggest_all(read_norms(DBF_DIR, 2026), graphs)

    def pick(code):
        suggestion = result[code]
        (candidate,) = suggestion.candidates
        return suggestion.status, candidate.graph_name, candidate.brigade

    # точные совпадения
    assert pick("41") == (UNIQUE, "2.1", 1)
    assert pick("42") == (UNIQUE, "2.1", 2)
    assert pick("46") == (UNIQUE, "2.1", 3)
    assert pick("47") == (UNIQUE, "2.1", 4)
    assert pick("43") == (UNIQUE, "4", 1)
    assert pick("44") == (UNIQUE, "4", 2)
    assert pick("08") == (UNIQUE, "1а", 1)
    assert pick("09") == (UNIQUE, "1а", 2)
    # смены Цеха 7 — график 2.2 с «особыми» месяцами: подсказка вероятная
    assert pick("90") == (PROBABLE, "2.2", 1)
    assert pick("93") == (PROBABLE, "2.2", 2)
    assert pick("95") == (PROBABLE, "2.2", 3)
    assert pick("97") == (PROBABLE, "2.2", 4)
