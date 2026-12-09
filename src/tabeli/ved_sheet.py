"""Лист «Вед» — ведомость учёта выработки и заработной платы (3 заводских шаблона).

На каждого работника отводится блок из 3 строк:
* 1-я строка блока (``r``)     — дни 1–10 (колонки H…Q);
* 2-я строка блока (``r + 1``) — дни 11–20 (H…Q) и подсчёт **дней** явок, выходных, простоев и неявок;
* 3-я строка блока (``r + 2``) — дни 21–31 (H…R) и подсчёт **часов** («Всего отработано» и др.).

Поддерживаются 3 заводских варианта шаблона (выбираются пользователем):
* ``standard``  — повременно-ремонтная ведомость (большинство цехов);
* ``piecework`` — сдельно-повременная ведомость с КТУ и КД (Цех №7);
* ``drivers``   — водительская ведомость (автоколонна, классность).

Ячейки дней ссылаются напрямую на отдельные вкладки графиков
(``=IF($AC$10=1,...,IF($AC$10=12,...))``), без служебных таблиц справа от ведомости.
Колонки доплат за ночные и праздничные часы, сдельные расценки, премии и КТУ оставляются
пустыми для ручного ввода и автоматически суммируются нижними строками «ИТОГО».
"""

from __future__ import annotations

from collections.abc import Mapping
from copy import copy
from dataclasses import dataclass

from openpyxl.styles import Border, Font, Side
from openpyxl.utils import get_column_letter as col_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.worksheet import Worksheet

from tabeli.graph_sheet import day_if_formula
from tabeli.tab_sheet import MONTH_NAMES_RU

VED_STANDARD = "standard"
VED_PIECEWORK = "piecework"
VED_DRIVERS = "drivers"
VED_VARIANTS = (VED_STANDARD, VED_PIECEWORK, VED_DRIVERS)

VED_VARIANT_TITLES: dict[str, str] = {
    VED_STANDARD: "Повременно-ремонтная (стандартная)",
    VED_PIECEWORK: "Сдельно-повременная с КТУ и КД (Цех №7)",
    VED_DRIVERS: "Водительская (автоколонна, классность)",
}

FIRST_PERSON_ROW = 15
RESERVE_BLOCKS = 5  # скрытые пустые блоки под списком людей
DAY_COL_FIRST = 8  # H (H..Q = 10 дней, R = 31-е число)
PROTO_BLOCK = 15  # 15, 16, 17
PROTO_SUM_DAYS = 18
PROTO_SUM_HOURS = 19
PROTO_SIGN_ROLE = 21
PROTO_SIGN_HINT = 22

_BOTTOM_LINE = Border(bottom=Side(style="thin", color="000000"))
_SIGN_FONT = Font(name="Times New Roman", size=10)
_HINT_FONT = Font(name="Times New Roman", size=8, italic=True)


@dataclass(frozen=True, slots=True)
class VedPerson:
    """Блок работника в ведомости (3 строки)."""

    tn: int
    fio: str
    position: str
    graph_label: str  # подпись графика или имя листа (пусто — график не назначен)
    grade: int | str | None = None  # разряд или «6//1» (разряд/классность у водителей)
    work_description: str = ""  # «Выполненная работа» (колонка G, необязательно)
    tariff: float | None = None  # «Часовая тарифная ставка» (колонка F, необязательно)


@dataclass(frozen=True, slots=True)
class _VariantSpec:
    template_name: str
    template_cols: int  # включая узкую колонку-разделитель справа
    month_input_coord: str
    month_cell: str
    month_name_coord: str
    year_coord: str
    year_cell: str
    cal_days_coord: str
    last_print_col: str
    c_worked: str
    c_off: str
    c_idle: str
    c_study: str
    c_vacation: str
    c_unpaid: str
    c_absent: str
    c_study_leave: str
    c_sick: str
    sum_cols: tuple[int, ...]


VARIANT_SPECS: dict[str, _VariantSpec] = {
    VED_STANDARD: _VariantSpec(
        template_name="ved_standard_template.xlsx",
        template_cols=41,  # A..AO
        month_input_coord="AC10",
        month_cell="$AC$10",
        month_name_coord="T4",
        year_coord="V4",
        year_cell="$V$4",
        cal_days_coord="AE10",
        last_print_col="AN",
        c_worked="S",
        c_off="V",
        c_idle="W",
        c_study="X",
        c_vacation="Y",
        c_unpaid="Z",
        c_absent="AA",
        c_study_leave="AB",
        c_sick="AC",
        sum_cols=(*range(19, 30), *range(32, 41)),  # S..AC и AF..AN
    ),
    VED_PIECEWORK: _VariantSpec(
        template_name="ved_piecework_template.xlsx",
        template_cols=50,  # A..AX
        month_input_coord="AD10",
        month_cell="$AD$10",
        month_name_coord="AA4",
        year_coord="AE4",
        year_cell="$AE$4",
        cal_days_coord="AL10",
        last_print_col="AW",
        c_worked="S",
        c_off="W",
        c_idle="X",
        c_study="Y",
        c_vacation="Z",
        c_unpaid="AA",
        c_absent="AB",
        c_study_leave="AC",
        c_sick="AD",
        sum_cols=(*range(19, 31), *range(39, 48)),  # S..AD и AM..AU
    ),
    VED_DRIVERS: _VariantSpec(
        template_name="ved_drivers_template.xlsx",
        template_cols=39,  # A..AM
        month_input_coord="AC10",
        month_cell="$AC$10",
        month_name_coord="T4",
        year_coord="V4",
        year_cell="$V$4",
        cal_days_coord="AE10",
        last_print_col="AL",
        c_worked="S",
        c_off="V",
        c_idle="W",
        c_study="X",
        c_vacation="Y",
        c_unpaid="Z",
        c_absent="AA",
        c_study_leave="AB",
        c_sick="AC",
        sum_cols=(*range(19, 30), *range(32, 39)),  # S..AC и AF..AL
    ),
}


def get_variant_spec(variant: str) -> _VariantSpec:
    if variant not in VARIANT_SPECS:
        allowed = ", ".join(VED_VARIANTS)
        raise ValueError(f"Неизвестный шаблон ведомости «{variant}» (допустимы: {allowed})")
    return VARIANT_SPECS[variant]


def _capture(ws: Worksheet, row: int, cols: int):
    styles = [copy(ws.cell(row, c)._style) for c in range(1, cols + 1)]
    return styles, ws.row_dimensions[row].height


def _apply(ws: Worksheet, row: int, proto) -> None:
    styles, height = proto
    for col, style in enumerate(styles, start=1):
        ws.cell(row, col)._style = copy(style)
    ws.row_dimensions[row].height = height


def _count(rng: str, code: str) -> str:
    return f'COUNTIF({rng},"{code}")'


def _write_signatures(
    ws: Worksheet,
    start_row: int,
    *,
    author_name: str,
    head_name: str,
    role_proto,
    hint_proto,
) -> int:
    """Записать блок подписей ведомости («Составил», «Руководитель», «Проверил», «Бухгалтер»)."""
    rows = [start_row, start_row + 1, start_row + 3, start_row + 4, start_row + 6, start_row + 7]
    for r in (rows[0], rows[2], rows[4]):
        _apply(ws, r, role_proto)
    for r in (rows[1], rows[3], rows[5]):
        _apply(ws, r, hint_proto)

    # Строка 1: Составил / Руководитель структурного подразделения
    r1, h1 = rows[0], rows[1]
    ws.cell(r1, 1, "Ведомость составил").font = _SIGN_FONT
    for c in range(5, 9):
        ws.cell(r1, c).border = _BOTTOM_LINE
    ws.cell(h1, 5, "подпись").font = _HINT_FONT
    ws.cell(r1, 10, author_name or None).font = _SIGN_FONT
    for c in range(10, 16):
        ws.cell(r1, c).border = _BOTTOM_LINE
    ws.cell(h1, 10, "И.О.Фамилия").font = _HINT_FONT

    ws.cell(r1, 18, "Руководитель структурного подразделения").font = _SIGN_FONT
    for c in range(27, 32):
        ws.cell(r1, c).border = _BOTTOM_LINE
    ws.cell(h1, 27, "подпись").font = _HINT_FONT
    ws.cell(r1, 33, head_name or None).font = _SIGN_FONT
    for c in range(33, 39):
        ws.cell(r1, c).border = _BOTTOM_LINE
    ws.cell(h1, 33, "И.О.Фамилия").font = _HINT_FONT

    # Строка 2: Проверил / Инженер по нормированию труда, экономист по труду
    r2, h2 = rows[2], rows[3]
    ws.cell(r2, 1, "Проверил").font = _SIGN_FONT
    for c in range(5, 9):
        ws.cell(r2, c).border = _BOTTOM_LINE
    ws.cell(h2, 5, "подпись").font = _HINT_FONT
    for c in range(10, 16):
        ws.cell(r2, c).border = _BOTTOM_LINE
    ws.cell(h2, 10, "И.О.Фамилия").font = _HINT_FONT

    ws.cell(r2, 18, "Инженер по нормированию труда, экономист по труду").font = _SIGN_FONT
    for c in range(27, 32):
        ws.cell(r2, c).border = _BOTTOM_LINE
    ws.cell(h2, 27, "подпись").font = _HINT_FONT
    for c in range(33, 39):
        ws.cell(r2, c).border = _BOTTOM_LINE
    ws.cell(h2, 33, "И.О.Фамилия").font = _HINT_FONT

    # Строка 3: Бухгалтер
    r3, h3 = rows[4], rows[5]
    ws.cell(r3, 18, "Бухгалтер").font = _SIGN_FONT
    for c in range(27, 32):
        ws.cell(r3, c).border = _BOTTOM_LINE
    ws.cell(h3, 27, "подпись").font = _HINT_FONT
    for c in range(33, 39):
        ws.cell(r3, c).border = _BOTTOM_LINE
    ws.cell(h3, 33, "И.О.Фамилия").font = _HINT_FONT
    return h3


def _init_ved_block(
    ws: Worksheet,
    r: int,
    m: int,
    b: int,
    *,
    spec: VedVariantSpec,
    variant: str,
    protos: Mapping[int, tuple],
    hidden: bool,
) -> None:
    """Оформляет 3-строчный блок работника (или скрытый резерв) и формулы итогов."""
    rng = f"$H{r}:$R{b}"
    _apply(ws, r, protos[PROTO_BLOCK])
    _apply(ws, m, protos[PROTO_BLOCK + 1])
    _apply(ws, b, protos[PROTO_BLOCK + 2])
    for row in (r, m, b):
        ws.row_dimensions[row].hidden = hidden

    # объединения анкетных колонок на 3 строки (A:B — табельный №, C..G — по одной колонке)
    ws.merge_cells(f"A{r}:B{b}")
    for col in ("C", "D", "E", "F", "G"):
        ws.merge_cells(f"{col}{r}:{col}{b}")

    # итоги дней (строка m = r + 1) и часов (строка b = r + 2)
    ws[f"{spec.c_worked}{m}"] = f'=COUNTIF({rng},">0")'
    ws[f"{spec.c_worked}{b}"] = f"=SUM({rng})"
    ws[f"{spec.c_off}{m}"] = f"={_count(rng, 'В')}+{_count(rng, 'Вд')}"
    ws[f"{spec.c_idle}{m}"] = f"={_count(rng, 'П')}"
    ws[f"{spec.c_study}{m}"] = f"={_count(rng, 'У')}"
    ws[f"{spec.c_vacation}{m}"] = f"={_count(rng, 'О')}"
    ws[f"{spec.c_unpaid}{m}"] = f"={_count(rng, 'ОТ')}"
    ws[f"{spec.c_absent}{m}"] = f"={_count(rng, 'ПР')}"
    ws[f"{spec.c_study_leave}{m}"] = f"={_count(rng, 'УО')}+{_count(rng, 'ОУ')}"
    ws[f"{spec.c_sick}{m}"] = f"={_count(rng, 'Б')}"

    # специфичные автоформулы выбранного варианта ведомости
    if variant == VED_PIECEWORK:
        ws[f"T{b}"] = f"=S{b}"  # «сдельно» по умолчанию = всего отработанных часов
    elif variant == VED_DRIVERS:
        ws[f"T{b}"] = f"=S{b}-U{b}"  # «повременно» = всего часов минус ремонт
        ws[f"AJ{b}"] = f"=T{b}"  # «классность» = часы повременно (на линии)


def write_ved_sheet(
    ws: Worksheet,
    people: list[VedPerson],
    *,
    variant: str,
    department: str,
    year: int,
    month: int,
    master_line: str = "",
    head_name: str = "",
    author_name: str = "",
    label_to_sheet: Mapping[str, str],
    reserve_blocks: int = RESERVE_BLOCKS,
) -> None:
    spec = get_variant_spec(variant)
    proto_rows = (
        PROTO_BLOCK,
        PROTO_BLOCK + 1,
        PROTO_BLOCK + 2,
        PROTO_SUM_DAYS,
        PROTO_SUM_HOURS,
        PROTO_SIGN_ROLE,
        PROTO_SIGN_HINT,
    )
    protos = {r: _capture(ws, r, spec.template_cols) for r in proto_rows}
    ws.delete_rows(FIRST_PERSON_ROW, ws.max_row - FIRST_PERSON_ROW + 1)

    # ---- шапка (строки 1..14)
    ws["A6"] = department
    ws["A8"] = master_line or head_name or None
    ws[spec.year_coord] = year
    ws[spec.year_coord].number_format = '0" г."'
    ws[spec.month_input_coord] = month
    months = ",".join(f'"{name}"' for name in MONTH_NAMES_RU)
    ws[spec.month_name_coord] = f"=CHOOSE({spec.month_cell},{months})"
    ws[spec.cal_days_coord] = f"=DAY(DATE({spec.year_cell},{spec.month_cell}+1,0))"

    # числа месяца в шапке — настоящие числа (1..10 в R12, 11..20 в R13, 21..31 в R14)
    for d in range(1, 11):
        ws.cell(12, DAY_COL_FIRST + d - 1, d)
    for d in range(11, 21):
        ws.cell(13, DAY_COL_FIRST + d - 11, d)
    for d in range(21, 32):
        ws.cell(14, DAY_COL_FIRST + d - 21, d)

    # ---- люди и скрытый резерв (по 3 строки на каждого)
    first_row = FIRST_PERSON_ROW
    reserve_count = max(reserve_blocks, 0)
    for index, person in enumerate(people):
        r = first_row + 3 * index  # дни 1..10
        m = r + 1  # дни 11..20 + итоги ДНЕЙ
        b = r + 2  # дни 21..31 + итоги ЧАСОВ
        _init_ved_block(ws, r, m, b, spec=spec, variant=variant, protos=protos, hidden=False)

        ws[f"A{r}"] = person.tn
        ws[f"C{r}"] = person.fio
        ws[f"D{r}"] = person.position
        ws[f"E{r}"] = person.grade if person.grade not in (None, "") else None
        ws[f"F{r}"] = person.tariff
        ws[f"G{r}"] = person.work_description or None

        # дни месяца 1..31 в сетке 10 + 10 + 11 прямой формулой с отдельной вкладки графика
        sheet_name = label_to_sheet.get(person.graph_label, "") if person.graph_label else ""
        for d in range(1, 32):
            if d <= 10:
                d_row, d_col = r, DAY_COL_FIRST + d - 1
            elif d <= 20:
                d_row, d_col = m, DAY_COL_FIRST + d - 11
            else:
                d_row, d_col = b, DAY_COL_FIRST + d - 21
            ws.cell(d_row, d_col).value = (
                day_if_formula(spec.month_cell, sheet_name, d) if sheet_name else None
            )

    for res_offset in range(reserve_count):
        total_index = len(people) + res_offset
        r = first_row + 3 * total_index
        _init_ved_block(
            ws, r, r + 1, r + 2, spec=spec, variant=variant, protos=protos, hidden=True
        )

    # ---- строки ИТОГО (отдельно для строк дней r+1 и строк часов r+2) и подписи
    total_blocks = len(people) + reserve_count
    last_row = first_row + 3 * total_blocks - 1
    sum_days_row = max(last_row + 1, first_row)
    sum_hours_row = sum_days_row + 1
    _apply(ws, sum_days_row, protos[PROTO_SUM_DAYS])
    _apply(ws, sum_hours_row, protos[PROTO_SUM_HOURS])
    ws.merge_cells(f"O{sum_days_row}:R{sum_days_row}")
    ws[f"O{sum_days_row}"] = "ИТОГО"
    if total_blocks > 0:
        for col in spec.sum_cols:
            letter = col_letter(col)
            col_rng = f"{letter}${first_row}:{letter}${last_row}"
            ws.cell(
                sum_days_row,
                col,
                f"=SUMPRODUCT(--(MOD(ROW({col_rng})-{first_row},3)=1),{col_rng})",
            )
            ws.cell(
                sum_hours_row,
                col,
                f"=SUMPRODUCT(--(MOD(ROW({col_rng})-{first_row},3)=2),{col_rng})",
            )

    last_sign_row = _write_signatures(
        ws,
        sum_hours_row + 2,
        author_name=author_name,
        head_name=head_name,
        role_proto=protos[PROTO_SIGN_ROLE],
        hint_proto=protos[PROTO_SIGN_HINT],
    )

    # ---- проверка ввода месяца
    month_validation = DataValidation(
        type="whole", operator="between", formula1="1", formula2="12", showErrorMessage=True,
        errorTitle="Месяц", error="Номер месяца — число от 1 до 12.",
    )  # fmt: skip
    month_validation.add(spec.month_input_coord)
    ws.add_data_validation(month_validation)

    # ---- печать
    ws.print_area = f"A1:{spec.last_print_col}{last_sign_row}"
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
