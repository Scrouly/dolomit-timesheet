"""Сверка с настоящими табелями. Запускается только если задана TABELI_SAMPLES_DIR.

    set TABELI_SAMPLES_DIR=D:\\образцы
    python -m pytest tests/test_real_samples.py

Образцы содержат фамилии и в репозиторий не кладутся.
"""

from __future__ import annotations

import os
from pathlib import Path

import pytest

from lo_helper import needs_libreoffice
from sample_compare import compare_sample

SAMPLES = os.environ.get("TABELI_SAMPLES_DIR")
pytestmark = [
    needs_libreoffice,
    pytest.mark.skipif(not SAMPLES, reason="не задана TABELI_SAMPLES_DIR"),
]

FILES = [
    "26Табель_7.xlsx",
    "26Табель_Диспетчера.xlsx",
    "26Табель_ОГЭ.xlsx",
    "26Табель_Юридический.xlsx",
]


def find_sample(name: str) -> Path:
    for path in Path(SAMPLES).glob("*.xlsx"):
        if path.name.replace(" ", "_") == name:
            return path
    pytest.skip(f"нет файла {name} в {SAMPLES}")


@pytest.mark.parametrize("name", FILES)
def test_days_and_totals_match_the_sample(name):
    problems = compare_sample(find_sample(name))
    assert problems["дни"] == []  # все дни всех людей за все 12 месяцев совпали
    assert problems["итоги"] == []  # итоги с одинаковым смыслом совпали
    # сознательные расхождения: «дни явок» у сменщиков (0 в образце) и учёт Вд в «выходных»
    for line in problems["различия по замыслу"]:
        assert ("дни явок" in line and "образец 0.0" in line) or "выходные" in line, line
