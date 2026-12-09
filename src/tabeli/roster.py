"""Гибкий отбор списка работников для конкретного файла табеля или ведомости.

Позволяет:
* прочитать состав людей (список табельных номеров в порядке следования) из уже готового
  .xlsx табеля или ведомости;
* отобрать сотрудников из DBF по фильтрам (цех, участок, категория Р/С, список ТН,
  должность) с автоматическим исключением договоров ГПХ (NO=40) по умолчанию.
"""

from __future__ import annotations

from collections.abc import Iterable, Mapping
from datetime import date
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from tabeli.dbf_reader import (
    CONTRACT_DEPARTMENT,
    Person,
    person_sort_key,
    read_people,
    worked_in_period,
)

_SKIP_SHEETS = frozenset({"условные обозначения", "графики", "списки", "календарь", "ож", "вр"})
_PREFERRED_SHEETS = ("Таб", "Вед")


def _find_tn_column(ws: Worksheet) -> tuple[int, int] | None:
    """Найти (строка_шапки, колонка_ТН) по ячейке с текстом «Табельный №» / «Табельный номер»."""
    max_r = min(ws.max_row, 25)
    max_c = min(ws.max_column, 8)
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            value = ws.cell(r, c).value
            if isinstance(value, str) and "табельный" in value.lower():
                return r, c
    return None


def _parse_tn(value: object) -> int | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value if value > 0 else None
    if isinstance(value, float) and value.is_integer() and value > 0:
        return int(value)
    if isinstance(value, str):
        text = value.strip()
        if text.isdigit() and int(text) > 0:
            return int(text)
    return None


def read_tns_from_xlsx(path: str | Path, *, sheet: str | None = None) -> list[int]:
    """Извлечь упорядоченный список уникальных ТН из готового .xlsx табеля или ведомости.

    Скрытые резервные строки игнорируются; порядок работников из файла сохраняется.
    """
    path = Path(path)
    wb = load_workbook(path, data_only=True)
    candidates: list[Worksheet] = []
    if sheet is not None:
        if sheet not in wb.sheetnames:
            raise ValueError(f"В файле {path.name} нет листа «{sheet}»")
        candidates.append(wb[sheet])
    else:
        for preferred in _PREFERRED_SHEETS:
            if preferred in wb.sheetnames and wb[preferred].sheet_state == "visible":
                candidates.append(wb[preferred])
        for ws in wb.worksheets:
            if (
                ws.sheet_state == "visible"
                and ws not in candidates
                and ws.title.strip().lower() not in _SKIP_SHEETS
            ):
                candidates.append(ws)

    chosen_ws: Worksheet | None = None
    found_pos: tuple[int, int] | None = None
    for ws in candidates:
        pos = _find_tn_column(ws)
        if pos is not None:
            chosen_ws, found_pos = ws, pos
            break
    if chosen_ws is None or found_pos is None:
        raise ValueError(f"В файле {path.name} не найдена колонка «Табельный №»")

    header_row, tn_col = found_pos
    tns: list[int] = []
    seen: set[int] = set()
    for r in range(header_row + 1, chosen_ws.max_row + 1):
        if chosen_ws.row_dimensions[r].hidden:
            continue
        tn = _parse_tn(chosen_ws.cell(r, tn_col).value)
        if tn is not None and tn not in seen:
            seen.add(tn)
            tns.append(tn)
    return tns


def select_people_for_book(
    dbf_folder: str | Path,
    *,
    year: int,
    no: str | None = None,
    uch: str | None = None,
    category: str | None = None,
    position_query: str | None = None,
    positions: Mapping[int, str] | None = None,
    tns: Iterable[int] | None = None,
    from_xlsx: str | Path | None = None,
    include_contracts: bool = False,
    include_inactive: bool = False,
) -> list[Person]:
    """Гибкий отбор сотрудников для конкретного файла табеля или ведомости.

    * Если задан ``from_xlsx`` или ``tns``, список берётся по этим ТН (при подгрузке
      из готовой книги можно сохранять даже тех, кто не работал в новом году,
      если ``include_inactive=True``; по умолчанию берутся работавшие в ``year``).
    * Итоговый список всегда отсортирован в 2 группы: сначала руководители (``Р``)
      по возрастанию ТН, затем остальные сотрудники по возрастанию ТН.
    * Договоры ГПХ (``NO == '40'``) исключаются по умолчанию, если пользователь явно не
      запросил ``no='40'`` или ``include_contracts=True``.
    """
    ordered_tns: list[int] | None = None
    if from_xlsx is not None:
        ordered_tns = read_tns_from_xlsx(from_xlsx)
    if tns is not None:
        explicit = list(dict.fromkeys(int(x) for x in tns))
        if ordered_tns is None:
            ordered_tns = explicit
        else:
            seen = set(ordered_tns)
            ordered_tns.extend(x for x in explicit if x not in seen)

    exclude_contracts = not include_contracts and no != CONTRACT_DEPARTMENT and ordered_tns is None
    raw = read_people(
        dbf_folder,
        no=no,
        uch=uch,
        tns=ordered_tns,
        exclude_contracts=exclude_contracts,
    )
    start, end = date(year, 1, 1), date(year, 12, 31)
    cat_norm = category.strip().upper() if category else None
    pos_norm = position_query.strip().lower() if position_query else None

    filtered: list[Person] = []
    for person in raw:
        if not include_inactive and not worked_in_period(person, start, end):
            continue
        if cat_norm and person.category != cat_norm:
            continue
        if pos_norm and positions is not None:
            pos_name = (positions.get(person.position_code or -1, "") or "").lower()
            if pos_norm not in pos_name:
                continue
        filtered.append(person)

    pos_map = positions or {}
    return sorted(
        filtered,
        key=lambda p: person_sort_key(p, pos_map.get(p.position_code or -1, "")),
    )
