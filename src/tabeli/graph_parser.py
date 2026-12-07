"""Разбор xlsx-графиков в единую модель (см. graph_model).

Структура исходных файлов:
* в колонке A — название месяца (январь … декабрь);
* в колонках B…AF — дни 1…31;
* под названием месяца идёт блок строк. Если бригад несколько, блок содержит строки
  каждой бригады; у части графиков под строкой смен стоит строка ночных часов.
"""

from __future__ import annotations

import calendar
import re
import sys
from collections import Counter
from collections.abc import Iterable
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from tabeli.graph_model import MONTH_NAMES, OFF_CODES, Brigade, Day, FileResult, Graph

FIRST_DAY_COL = 2  # колонка B
LAST_DAY_COL = 32  # колонка AF
TOTALS_COLS = range(33, 46)  # AG … AS: итоги, которые Excel посчитал в исходном файле
TITLE_SCAN_ROWS = 15
NIGHT_ROW_MAX_HOURS = 6  # в строке ночных часов значения не превышают 5,5

_OFF_NORMALISED = {code.lower(): code for code in OFF_CODES}
_TITLE_RE = re.compile(r"график\s+(?:работы\s+)?№?\s*(\S+)\s+на\s+(\d{4})", re.IGNORECASE)
_YEAR_RE = re.compile(r"\b(20\d{2})\b")
_PERIOD_RE = re.compile(r"уч[её]тный\s+период\s*[-–—]\s*([а-яё]+)", re.IGNORECASE)
_SKIP_TEXTS = ("открытое акционерное", "общество", "месяц", "утверждаю", "генеральный", "оао")


def parse_graph_file(path: str | Path, year: int | None = None) -> FileResult:
    """Разобрать все видимые листы файла. Скрытые и «не графики» пропускаются."""
    path = Path(path)
    workbook = load_workbook(path)
    result = FileResult()
    for ws in workbook.worksheets:
        if ws.sheet_state != "visible":
            result.skipped.append((ws.title, "лист скрыт"))
            continue
        month_rows = _find_month_rows(ws)
        if not month_rows:
            result.skipped.append((ws.title, "не найдено ни одного месяца"))
            continue
        result.graphs.append(_parse_sheet(ws, path, month_rows, year))
    if not result.graphs and not result.skipped:
        result.skipped.append(("", "в книге нет листов"))
    return result


def collect_xlsx_files(paths: Iterable[str | Path]) -> list[Path]:
    """Файлы .xlsx из списка путей; папки раскрываются (без временных ~$-файлов Excel)."""
    files: list[Path] = []
    for raw in paths:
        path = Path(raw)
        if path.is_dir():
            files.extend(sorted(p for p in path.glob("*.xlsx") if not p.name.startswith("~$")))
        else:
            files.append(path)
    return files


def load_graphs(paths: Iterable[str | Path], year: int | None = None) -> list[Graph]:
    """Все графики из файлов и папок. Файл, который не удалось разобрать, пропускается
    с сообщением в stderr, остальные продолжают читаться."""
    graphs: list[Graph] = []
    for path in collect_xlsx_files(paths):
        try:
            graphs.extend(parse_graph_file(path, year=year).graphs)
        except Exception as exc:
            print(f"Не удалось прочитать {path.name}: {exc}", file=sys.stderr)
    return graphs


# ---------------------------------------------------------------- поиск структуры


def _find_month_rows(ws: Worksheet) -> dict[int, int]:
    """Номер месяца -> строка, где в колонке A стоит его название (первое вхождение)."""
    rows: dict[int, int] = {}
    for r in range(1, ws.max_row + 1):
        value = ws.cell(r, 1).value
        if isinstance(value, str) and value.strip().lower() in MONTH_NAMES:
            month = MONTH_NAMES.index(value.strip().lower()) + 1
            rows.setdefault(month, r)
    return rows


def _block_size(month_rows: dict[int, int]) -> int:
    """Типичная высота блока месяца — самое частое расстояние между названиями месяцев."""
    ordered = sorted(month_rows.values())
    if len(ordered) < 2:
        return 1
    diffs = Counter(b - a for a, b in zip(ordered, ordered[1:], strict=False))
    return diffs.most_common(1)[0][0]


def _is_filler_row(ws: Worksheet, row: int) -> bool:
    """Пустая строка или повторная шапка с числами 1, 2, 3 … (разрыв страницы)."""
    values = [v for v in _row_values(ws, row) if v not in (None, "")]
    if not values:
        return True
    return all(
        isinstance(v, (int, float)) and not isinstance(v, bool) and v == i
        for i, v in enumerate(values, start=1)
    )


def _check_block_heights(
    ws: Worksheet, month_rows: dict[int, int], size: int, warnings: list[str]
) -> None:
    """Предупредить, если блок месяца короче обычного или в нём есть лишние строки.

    Лишние пустые строки и повторные шапки 1…31 — норма и предупреждения не дают.
    """
    ordered = sorted(month_rows.items(), key=lambda item: item[1])
    for (month, top), (_next_month, next_top) in zip(ordered, ordered[1:], strict=False):
        gap = next_top - top
        name = MONTH_NAMES[month - 1]
        if gap < size:
            warnings.append(
                f"блок месяца «{name}» короче обычного ({gap} строк вместо {size}); "
                "данные следующего месяца могут быть прочитаны неверно"
            )
        elif gap > size:
            extra = [r for r in range(top + size, next_top) if not _is_filler_row(ws, r)]
            if extra:
                warnings.append(
                    f"в блоке месяца «{name}» лишние строки с данными: {extra}; они не прочитаны"
                )


def _read_title(
    ws: Worksheet, first_month_row: int
) -> tuple[str | None, int | None, str, str | None]:
    """Название графика, год, описание и учётный период из шапки листа."""
    name = year = None
    description: list[str] = []
    period = None
    title_row = None
    for r in range(1, min(TITLE_SCAN_ROWS, first_month_row - 1) + 1):
        for c in range(1, 11):
            value = ws.cell(r, c).value
            if not isinstance(value, str):
                continue
            match = _TITLE_RE.search(value)
            if match and name is None:
                name, year, title_row = match.group(1), int(match.group(2)), r
    for r in range(1, first_month_row):
        value = ws.cell(r, 1).value
        if not isinstance(value, str):
            continue
        text = " ".join(value.split())
        if not text or text.lower().startswith(_SKIP_TEXTS) or r == title_row:
            continue
        if _TITLE_RE.search(text):
            continue
        match = _PERIOD_RE.search(text)
        if match and period is None:
            period = match.group(1).lower()
        description.append(text)
    if year is None:
        for r in range(1, min(TITLE_SCAN_ROWS, first_month_row)):
            value = ws.cell(r, 1).value
            if isinstance(value, str) and (match := _YEAR_RE.search(value)):
                year = int(match.group(1))
                break
    return name, year, " | ".join(description), period


# ---------------------------------------------------------------- разбор значений


def _read_cell(value: object, warnings: list[str], where: str) -> tuple[float | None, str | None]:
    """Значение ячейки дня -> (часы, код)."""
    if value is None or isinstance(value, bool):
        return None, None
    if isinstance(value, (int, float)):
        return float(value), None
    text = str(value).strip()
    if not text:
        return None, None
    if text.startswith("="):
        warnings.append(f"{where}: в ячейке формула «{text}», значение не прочитано")
        return None, None
    try:
        return float(text.replace(",", ".")), None
    except ValueError:
        pass
    code = _OFF_NORMALISED.get(text.lower(), text)
    if code not in OFF_CODES:
        warnings.append(f"{where}: неизвестный код «{code}»")
    return None, code


def _is_shift_row(values: list[object]) -> bool | None:
    """True — строка смен, False — строка ночных, None — пустая строка."""
    has_value = False
    for value in values:
        if value is None or (isinstance(value, str) and not value.strip()):
            continue
        has_value = True
        if isinstance(value, str):
            try:
                number = float(value.strip().replace(",", "."))
            except ValueError:
                return True  # текстовый код (В, Вд, …) бывает только в строках смен
            if number > NIGHT_ROW_MAX_HOURS:
                return True
        elif isinstance(value, (int, float)) and value > NIGHT_ROW_MAX_HOURS:
            return True
    return False if has_value else None


def _row_values(ws: Worksheet, row: int) -> list[object]:
    return [ws.cell(row, c).value for c in range(FIRST_DAY_COL, LAST_DAY_COL + 1)]


def _classify_offsets(ws: Worksheet, month_rows: dict[int, int], size: int) -> list[bool]:
    """Для каждого смещения в блоке: True — строка смен, False — строка ночных/пустая."""
    flags = [True]  # смещение 0 (строка с названием месяца) — всегда смены
    for offset in range(1, size):
        shift = night = 0
        for first in month_rows.values():
            kind = _is_shift_row(_row_values(ws, first + offset))
            if kind is True:
                shift += 1
            elif kind is False:
                night += 1
        flags.append(shift > night)
    return flags


# ---------------------------------------------------------------- разбор листа


def _parse_sheet(ws: Worksheet, path: Path, month_rows: dict[int, int], year: int | None) -> Graph:
    warnings: list[str] = []
    first_row = min(month_rows.values())
    title_name, title_year, description, period = _read_title(ws, first_row)
    if year is None:
        year = title_year
    if year is None:
        raise ValueError(
            f"{path.name}, лист «{ws.title}»: не удалось определить год графика; "
            "передайте year= явно"
        )
    name = title_name or ws.title

    size = _block_size(month_rows)
    _check_block_heights(ws, month_rows, size, warnings)
    shift_flags = _classify_offsets(ws, month_rows, size)
    shift_offsets = [o for o, is_shift in enumerate(shift_flags) if is_shift]

    brigades: list[Brigade] = []
    for index, shift_offset in enumerate(shift_offsets):
        next_shift = shift_offsets[index + 1] if index + 1 < len(shift_offsets) else size
        night_offsets = list(range(shift_offset + 1, next_shift))
        if len(night_offsets) > 1:
            warnings.append(
                f"бригада {index + 1}: между строками смен {len(night_offsets)} вспомогательных "
                "строк, использована первая"
            )
        night_offset = night_offsets[0] if night_offsets else None
        brigade = Brigade(number=index + 1)
        for month in sorted(month_rows):
            top = month_rows[month]
            _read_month(
                ws,
                brigade,
                month,
                year,
                top + shift_offset,
                top + night_offset if night_offset is not None else None,
                warnings,
            )
        brigades.append(brigade)

    return Graph(
        name=name,
        year=year,
        source=path,
        sheet=ws.title,
        brigades=tuple(brigades),
        description=description,
        period=period,
        warnings=warnings,
    )


def _read_month(
    ws: Worksheet,
    brigade: Brigade,
    month: int,
    year: int,
    shift_row: int,
    night_row: int | None,
    warnings: list[str],
) -> None:
    month_name = MONTH_NAMES[month - 1]
    days_in_month = calendar.monthrange(year, month)[1]
    where = f"бригада {brigade.number}, {month_name}"
    days: list[Day] = []
    empty = 0
    for day in range(1, days_in_month + 1):
        col = FIRST_DAY_COL + day - 1
        hours, code = _read_cell(ws.cell(shift_row, col).value, warnings, f"{where}, {day}-е число")
        night = None
        if night_row is not None:
            night, night_code = _read_cell(
                ws.cell(night_row, col).value, warnings, f"{where}, ночные, {day}-е число"
            )
            if night_code is not None:
                warnings.append(f"{where}, {day}-е число: в строке ночных текст «{night_code}»")
        if hours is None and code is None:
            empty += 1
        elif night is not None and not (hours and hours > 0):
            warnings.append(f"{where}, {day}-е число: ночные часы указаны в день без смены")
        days.append(Day(code=code, hours=hours, night=night))
    if empty:
        warnings.append(f"{where}: пустых дней — {empty}")
    extra = [
        d
        for d in range(days_in_month + 1, 32)
        if ws.cell(shift_row, FIRST_DAY_COL + d - 1).value not in (None, "")
    ]
    if extra:
        warnings.append(
            f"{where}: значения в ячейках {extra[0]}–{extra[-1]}-го числа, "
            f"а в месяце {days_in_month} дн. — они проигнорированы"
        )
    brigade.months[month] = tuple(days)
    brigade.source_rows[month] = (shift_row, night_row)


# ---------------------------------------------------------------- сверка итогов


def check_totals(graph: Graph) -> list[str]:
    """Сверить посчитанные часы с итогом, который Excel сохранил в исходном файле.

    Возвращает список расхождений. Если в файле нет сохранённых чисел (файл не
    пересчитывался), строка пропускается.
    """
    workbook = load_workbook(graph.source, data_only=True)
    ws = workbook[graph.sheet]
    problems: list[str] = []
    for brigade in graph.brigades:
        for month, (shift_row, _night_row) in brigade.source_rows.items():
            computed = brigade.hours(month)
            cached = [
                v
                for c in TOTALS_COLS
                if isinstance(v := ws.cell(shift_row, c).value, (int, float))
                and not isinstance(v, bool)
            ]
            if cached and not any(abs(v - computed) < 0.01 for v in cached):
                problems.append(
                    f"бригада {brigade.number}, {MONTH_NAMES[month - 1]}: "
                    f"посчитано {computed:g} ч, в файле {sorted(set(cached))}"
                )
    return problems
