"""Этап 5: одиночный и пакетный импорт готовых Excel-книг («Таб» и «Вед»).

Позволяет загрузить как отдельные файлы, так и целую папку с подпапками (~80 книг),
автоматически определяя вид шаблона (``tab``, ``ved_standard``, ``ved_piecework``,
``ved_drivers``), порядок ТН, «часов в день», разряд/классность, шапку/подписи и
назначенные графики/бригады (в том числе из старых формул вида ``='2_1'!$B$12``).
"""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence
from dataclasses import replace
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from tabeli.assignments import (
    BOOK_TAB,
    BOOK_VED_DRIVERS,
    BOOK_VED_PIECEWORK,
    BOOK_VED_STANDARD,
    BookProfile,
    ProfileMember,
    ProfileStore,
    to_portable_path,
)
from tabeli.dbf_reader import Person, is_leader_person, read_people
from tabeli.graph_model import Brigade, Graph
from tabeli.graph_parser import parse_graph_file
from tabeli.graph_sheet import LabelEntry, graph_label_table
from tabeli.roster import _find_tn_column, _parse_tn
from tabeli.tab_sheet import DEFAULT_HEAD_TITLE

_SKIP_SHEET_NAMES = frozenset(
    {"графики", "списки", "условные обозначения", "календарь", "ож", "гр_ож", "вр"}
)
_MONTH_ONLY_RE = re.compile(r"^\d{1,2}$")
_SHEET_REF_RE = re.compile(
    r"(?:'([^']+)'|([A-Za-zА-Яа-яЁё0-9_.\-()]+))!\$?[A-Z]+\$?(\d+)"
)
_SHEET_BRIGADE_UNDERSCORE_RE = re.compile(r"^(.+?)_(\d+)$")
_SHEET_BRIGADE_JOINED_RE = re.compile(r"^(\d+(?:\.\d+)?[а-яё]+?)(\d+)$", re.IGNORECASE)
_HPD_MULT_RE = re.compile(r"\*(\d+(?:[.,]\d+)?)")
_SLASH_NAME_RE = re.compile(r"/\s*([^/_]{2,}?)\s*/")


def detect_book_kind(ws: Worksheet) -> str | None:
    """Определить вид книги по шапке листа ('tab', 'ved_standard', 'ved_piecework', 'ved_drivers')."""
    top_texts: list[str] = []
    for r in range(1, min(ws.max_row, 14) + 1):
        for c in range(1, min(ws.max_column, 12) + 1):
            val = ws.cell(r, c).value
            if isinstance(val, str) and val.strip():
                top_texts.append(val.strip().lower())
    top_joined = " ".join(top_texts)

    b4 = str(ws["B4"].value or "").strip().lower()
    a11 = str(ws["A11"].value or "").strip().lower()
    if "вредных условиях" in top_joined:
        return None
    if "табель учета рабочего" in top_joined or "табель учёта рабочего" in top_joined or "табельный" in b4:
        if "ведомость" not in str(ws["E3"].value or "").lower():
            return BOOK_TAB

    if "ведомость" in top_joined or "табельный" in a11:
        col_headers = " ".join(
            str(ws.cell(r, c).value).strip().lower()
            for r in range(10, min(ws.max_row, 15) + 1)
            for c in range(1, min(ws.max_column, 55) + 1)
            if isinstance(ws.cell(r, c).value, str)
        )
        if "сдельн" in col_headers or "кту" in col_headers:
            return BOOK_VED_PIECEWORK
        if "классн" in col_headers:
            return BOOK_VED_DRIVERS
        return BOOK_VED_STANDARD
    return None


def find_master_sheet(wb: Workbook) -> tuple[Worksheet, str] | None:
    """Найти шаблонный лист («Таб» / «Вед», в том числе если вкладка переименована)."""
    preferred: list[Worksheet] = []
    for name in ("Таб", "Вед"):
        if name in wb.sheetnames and wb[name].sheet_state == "visible":
            preferred.append(wb[name])
    others = [
        ws
        for ws in wb.worksheets
        if ws.sheet_state == "visible"
        and ws not in preferred
        and ws.title.strip().lower() not in _SKIP_SHEET_NAMES
        and not _MONTH_ONLY_RE.match(ws.title.strip())
    ]
    # Если переименованных шаблонных нет среди preferred, проверим остальные видимые (даже если числовые)
    fallback = [
        ws
        for ws in wb.worksheets
        if ws.sheet_state == "visible" and ws not in preferred and ws not in others
    ]
    for ws in [*preferred, *others, *fallback]:
        kind = detect_book_kind(ws)
        if kind is not None:
            return ws, kind
    return None


def _brigade_fingerprint(brigade: Brigade) -> tuple:
    return tuple(
        (m, tuple((d.code, d.hours, d.night) for d in brigade.months[m]))
        for m in sorted(brigade.months)
    )


def _brigade_days_only(brigade: Brigade) -> tuple:
    return tuple(
        (m, tuple((d.code, d.hours) for d in brigade.months[m]))
        for m in sorted(brigade.months)
    )


def _header_col(ws: Worksheet, header_rows: tuple[int, ...], needle: str) -> int | None:
    needle = needle.lower()
    for r in header_rows:
        for c in range(1, ws.max_column + 1):
            val = ws.cell(r, c).value
            if isinstance(val, str) and needle in val.lower():
                return c
    return None


def _match_sheet_ref_to_label(
    sheet_name: str,
    row_num: int,
    *,
    embedded_by_sheet: Mapping[str, Graph],
    entries: Sequence[LabelEntry],
) -> str:
    """Сопоставить ссылку на лист старой книги (например '2_1'!$B$12) с подписью из ``entries``."""
    known_labels = {e.label for e in entries}
    lowered = sheet_name.strip().lower()

    # 1. Точное совпадение со встроенным листом той же книги -> сопоставление по данным
    emb = embedded_by_sheet.get(lowered)
    if emb is not None and emb.brigades:
        chosen_brigade: Brigade | None = None
        for b in emb.brigades:
            if any(shift_row == row_num for shift_row, _ in b.source_rows.values()):
                chosen_brigade = b
                break
        if chosen_brigade is None and len(emb.brigades) == 1:
            chosen_brigade = emb.brigades[0]
        if chosen_brigade is not None:
            fp_full = _brigade_fingerprint(chosen_brigade)
            for e in entries:
                if _brigade_fingerprint(e.brigade) == fp_full:
                    return e.label
            fp_days = _brigade_days_only(chosen_brigade)
            for e in entries:
                if _brigade_days_only(e.brigade) == fp_days:
                    return e.label

    # 2. Специальные имена листов: ОЖ, гр_ОЖ, календарь
    if lowered in ("ож", "гр_ож"):
        for e in entries:
            if e.graph.name.upper() == "ОЖ":
                return e.label
    if lowered == "календарь":
        for name in ("1", "календарь"):
            if name in known_labels:
                return name
        for e in entries:
            if e.graph.name == "1" and len(e.graph.brigades) == 1:
                return e.label

    # 3. Шаблоны имён листов <график>_<бригада> или <график><бригада> (напр. 2_1, 4.2_2, 3б1)
    for pattern in (_SHEET_BRIGADE_UNDERSCORE_RE, _SHEET_BRIGADE_JOINED_RE):
        match = pattern.match(sheet_name.strip())
        if match:
            g_name, b_str = match.group(1).strip(), int(match.group(2))
            for e in entries:
                if e.graph.name.lower() == g_name.lower() and e.brigade.number == b_str:
                    return e.label

    # 4. Лист назван прямо по имени вкладки в entries или однобригадного графика (напр. 1б, 2л, 2_1 (b))
    for e in entries:
        if e.sheet_name.lower() == lowered:
            return e.label
    if sheet_name.strip() in known_labels:
        return sheet_name.strip()
    for e in entries:
        if e.graph.name.lower() == lowered and len(e.graph.brigades) == 1:
            return e.label
    return ""


def _label_from_day_formula(
    formula: object,
    *,
    embedded_by_sheet: Mapping[str, Graph],
    entries: Sequence[LabelEntry],
) -> str:
    if not isinstance(formula, str) or not formula.startswith("="):
        return ""
    for match in _SHEET_REF_RE.finditer(formula):
        sheet_name = (match.group(1) or match.group(2) or "").strip()
        row_num = int(match.group(3))
        if not sheet_name or sheet_name.lower() in ("графики", "списки"):
            continue
        label = _match_sheet_ref_to_label(
            sheet_name, row_num, embedded_by_sheet=embedded_by_sheet, entries=entries
        )
        if label:
            return label
    return ""


def _extract_hours_per_day(ws: Worksheet, row: int, hpd_col: int | None) -> float:
    if hpd_col is not None:
        raw = ws.cell(row, hpd_col).value
        if isinstance(raw, (int, float)) and 0 < float(raw) <= 24:
            return float(raw)
    # В старых табелях множитель часов за день неявки лежит в X..AF строки r+1 (напр. =X7*7.5)
    for c in range(23, min(ws.max_column, 35) + 1):
        val = ws.cell(row + 1, c).value
        if isinstance(val, str) and "*" in val:
            match = _HPD_MULT_RE.search(val)
            if match:
                num = float(match.group(1).replace(",", "."))
                if 0 < num <= 24:
                    return num
    return 8.0


def _clean_sign_name(text: object) -> str:
    if not isinstance(text, str):
        return ""
    s = text.strip().replace("_", "").strip()
    if not s or set(s) <= {"/", " ", "-"} or "фамилия" in s.lower() or "подпись" in s.lower():
        return ""
    match = _SLASH_NAME_RE.search(s)
    cleaned = match.group(1) if match else s
    return " ".join(cleaned.split())


def _tab_row_role_and_name(ws: Worksheet, row_idx: int) -> tuple[str, str]:
    role = ""
    for c in range(1, min(ws.max_column, 12) + 1):
        val = ws.cell(row_idx, c).value
        if not isinstance(val, str):
            continue
        s = " ".join(val.replace("_", "").split())
        if not s or set(s) <= {"/", " ", "-"} or s.startswith("/"):
            continue
        low = s.lower()
        if any(skip in low for skip in ("подпись", "и.о.фамилия", "сумма в ")):
            continue
        role = s
        break

    name = ""
    for c in range(13, min(ws.max_column, 42) + 1):
        val = ws.cell(row_idx, c).value
        if not isinstance(val, str):
            continue
        if "/" in val or re.search(r"[А-ЯЁ]\.[А-ЯЁ]\.", val):
            cand = _clean_sign_name(val)
            if cand:
                name = cand
                break
    return role, name


def _extract_tab_signatures(ws: Worksheet) -> tuple[str, str, str, tuple[tuple[str, str], ...]]:
    sum_row: int | None = None
    last_emp_row: int | None = None
    for r in range(7, ws.max_row + 1):
        row_text = " ".join(str(ws.cell(r, c).value or "") for c in range(1, 7)).lower()
        if "сумма в часах" in row_text or "сумма в днях" in row_text:
            sum_row = r
        if _parse_tn(ws.cell(r, 2).value) is not None:
            last_emp_row = r

    start_r = (
        (sum_row + 1)
        if sum_row is not None
        else ((last_emp_row + 1) if last_emp_row is not None else 7)
    )
    raw_signers: list[tuple[str, str]] = []
    r = start_r
    while r <= ws.max_row:
        role, name = _tab_row_role_and_name(ws, r)
        if role or name:
            if r + 1 <= ws.max_row:
                next_role, next_name = _tab_row_role_and_name(ws, r + 1)
                if role and next_role and next_role[0].islower():
                    role = f"{role} {next_role}"
                    if not name:
                        name = next_name
                    r += 1
            raw_signers.append((role, name))
        r += 1

    author = ""
    others: list[tuple[str, str]] = []
    for role, name in raw_signers:
        if "составил" in role.lower():
            if not author:
                author = name
        else:
            others.append((role, name))

    if others:
        first_role, head_name = others[0]
        head_title = "" if first_role.lower() == DEFAULT_HEAD_TITLE.lower() else first_role
        extra_signers = tuple((role, nm) for role, nm in others[1:] if role or nm)
    else:
        head_title, head_name, extra_signers = "", "", ()
    return head_title, head_name, author, extra_signers


def _extract_header_and_signatures(
    ws: Worksheet, kind: str
) -> tuple[str, str, str, str, str, tuple[tuple[str, str], ...]]:
    """Вернуть (department, master_line, head_title, head_name, author_name, extra_signers)."""
    if kind == BOOK_TAB:
        dept = str(ws["A2"].value or "").strip()
        dept = re.sub(r"^Наименование структурного подразделения\s*", "", dept, flags=re.I).strip()
        head_title, head, author, extra_signers = _extract_tab_signatures(ws)
        return dept, "", head_title, head, author, extra_signers

    dept = ""
    master = ""
    for r in range(5, 11):
        val = str(ws.cell(r, 1).value or "").strip()
        low = val.lower()
        if "структурного подразделения" in low and not dept:
            above = str(ws.cell(r - 1, 1).value or "").strip()
            if (
                above
                and "ведомость" not in above.lower()
                and "учёта выработки" not in above.lower()
            ):
                dept = above
        elif "должность" in low and "фамилия" in low and not master:
            above = str(ws.cell(r - 1, 1).value or "").strip()
            if above and "структурного подразделения" not in above.lower() and above != dept:
                master = above
    if not dept:
        raw_a6 = str(ws["A6"].value or "").strip()
        if raw_a6 and "структурного подразделения" not in raw_a6.lower():
            dept = raw_a6
        else:
            raw_a7 = str(ws["A7"].value or "").strip()
            dept = re.sub(
                r"^Наименование структурного подразделения\s*", "", raw_a7, flags=re.I
            ).strip()
    if not master:
        raw_a8 = str(ws["A8"].value or "").strip()
        if raw_a8 and not ("должность" in raw_a8.lower() and "фамилия" in raw_a8.lower()):
            master = raw_a8
    author, head = "", ""
    for r in range(15, ws.max_row + 1):
        a_val = str(ws.cell(r, 1).value or "").strip().lower()
        if "составил" in a_val:
            for c in range(2, min(ws.max_column, 15) + 1):
                cand = _clean_sign_name(ws.cell(r, c).value)
                if cand:
                    author = cand
                    break
            for c in range(20, min(ws.max_column, 42) + 1):
                cand = _clean_sign_name(ws.cell(r, c).value)
                if cand:
                    head = cand
                    break
            break
    return dept, master, "", head, author, ()


def _read_embedded_graphs(path: Path, year: int) -> dict[str, Graph]:
    try:
        parsed = parse_graph_file(path, year=year).graphs
    except Exception:
        return {}
    return {g.sheet.lower(): g for g in parsed if g.sheet.lower() not in ("таб", "вед")}


def import_book_profile(
    xlsx_path: str | Path,
    *,
    year: int,
    graphs: Sequence[Graph],
    base_dir: str | Path | None = None,
    dbf_people: Mapping[int, Person] | None = None,
) -> BookProfile:
    """Импортировать структуру, людей и назначения графиков из готового ``.xlsx`` файла."""
    path = Path(xlsx_path)
    wb = load_workbook(path, data_only=False)
    found = find_master_sheet(wb)
    if found is None:
        raise ValueError(f"В файле {path.name} не найден лист «Таб» или «Вед»")
    ws, kind = found

    tn_pos = _find_tn_column(ws)
    if tn_pos is None:
        raise ValueError(f"На листе «{ws.title}» файла {path.name} не найдена колонка «Табельный №»")
    header_row, tn_col = tn_pos

    is_tab = kind == BOOK_TAB
    day1_col = 7 if is_tab else 8

    label_col = _header_col(ws, (4,) if is_tab else (11,), "график / бригада")
    hpd_col = _header_col(ws, (4,), "часов в день") if is_tab else None

    entries = graph_label_table(list(graphs))
    known_labels = {e.label for e in entries}
    embedded_by_sheet = _read_embedded_graphs(path, year) if label_col is None else {}

    member_rows: list[tuple[ProfileMember, bool]] = []
    seen_tns: set[int] = set()
    for r in range(header_row + 1, ws.max_row + 1):
        if ws.row_dimensions[r].hidden:
            continue
        if str(ws.cell(r, 15).value or "").strip().upper() == "ИТОГО":
            break
        if "сумма в " in str(ws.cell(r, 1).value or "").strip().lower():
            break
        tn = _parse_tn(ws.cell(r, tn_col).value)
        if tn is None or tn in seen_tns:
            continue
        seen_tns.add(tn)

        person = dbf_people.get(tn) if dbf_people else None
        pos_text = str(ws.cell(r, 4).value or "").strip()
        cat_text = str(ws.cell(r, 6).value or "").strip().upper() if is_tab else ""
        is_leader = is_leader_person(person, pos_text) or (is_tab and person is None and cat_text == "Р")

        label = ""
        if label_col is not None:
            raw_lbl = ws.cell(r, label_col).value
            if isinstance(raw_lbl, str) and raw_lbl.strip():
                candidate = raw_lbl.strip()
                label = candidate if (not known_labels or candidate in known_labels) else ""
        if not label:
            label = _label_from_day_formula(
                ws.cell(r, day1_col).value,
                embedded_by_sheet=embedded_by_sheet,
                entries=entries,
            )

        hpd = _extract_hours_per_day(ws, r, hpd_col) if is_tab else 8.0
        raw_grade = ws.cell(r, 5).value  # колонка E
        grade_override = ""
        if raw_grade not in (None, ""):
            grade_str = str(raw_grade).strip()
            dbf_grade = str(person.grade) if (person and person.grade is not None) else ""
            if grade_str != dbf_grade:
                grade_override = grade_str

        work_desc = str(ws.cell(r, 7).value or "").strip() if not is_tab else ""
        tariff_val = ws.cell(r, 6).value if not is_tab else None
        tariff = float(tariff_val) if isinstance(tariff_val, (int, float)) else None

        member_rows.append(
            (
                ProfileMember(
                    tn=tn,
                    position_order=len(member_rows),
                    graph_label=label,
                    hours_per_day=hpd,
                    grade_override=grade_override,
                    work_description=work_desc,
                    tariff=tariff,
                ),
                is_leader,
            )
        )

    members = [
        replace(m, position_order=idx)
        for idx, (m, _) in enumerate(
            sorted(member_rows, key=lambda item: (0 if item[1] else 1, item[0].tn))
        )
    ]

    dept, master, head_title, head, author, extra_signers = _extract_header_and_signatures(
        ws, kind
    )
    no_filter, uch_filter = "", ""
    if dbf_people and members:
        found_people = [dbf_people[m.tn] for m in members if m.tn in dbf_people]
        if found_people:
            nos = {p.no for p in found_people if p.no}
            uchs = {p.uch for p in found_people if p.uch}
            if len(nos) == 1:
                no_filter = next(iter(nos))
                if len(uchs) == 1:
                    uch_filter = next(iter(uchs))

    stored_path = to_portable_path(path, base_dir) if base_dir is not None else path.name
    with_ozh = ("ОЖ" in {g.name.upper() for g in graphs}) or any(
        m.graph_label == "ОЖ" for m in members
    )
    return BookProfile(
        year=year,
        name=path.stem,
        kind=kind,
        output_path=stored_path,
        department=dept,
        no_filter=no_filter,
        uch_filter=uch_filter,
        master_line=master,
        head_title=head_title,
        head_name=head,
        author_name=author,
        extra_signers=extra_signers,
        with_ozh=with_ozh,
        members=tuple(members),
    )


def _should_skip_xlsx(path: Path) -> bool:
    stem = path.stem.lower()
    if path.name.startswith("~$") or "_backup_" in stem:
        return True
    if "протокол" in stem or "вредност" in stem or stem.endswith("вр"):
        return True
    low_parts = [p.lower() for p in path.parts]
    return any(p.startswith("график") or p == "templates" for p in low_parts)


def import_books_folder(
    folder: str | Path,
    *,
    store: ProfileStore,
    year: int,
    graphs: Sequence[Graph],
    dbf_folder: str | Path | None = None,
) -> tuple[list[BookProfile], list[tuple[Path, str]]]:
    """Пакетно импортировать все книги «Таб» и «Вед» из ``folder`` (с подпапками) в SQLite."""
    root = Path(folder)
    dbf_people: Mapping[int, Person] | None = (
        {p.tn: p for p in read_people(dbf_folder)} if dbf_folder is not None else None
    )
    imported: list[BookProfile] = []
    skipped: list[tuple[Path, str]] = []

    for path in sorted(root.rglob("*.xlsx")):
        if _should_skip_xlsx(path):
            continue
        try:
            profile = import_book_profile(
                path, year=year, graphs=graphs, base_dir=root, dbf_people=dbf_people
            )
            saved = store.upsert_profile(profile)
            imported.append(replace(saved))
        except Exception as exc:
            skipped.append((path, str(exc)))
    return imported, skipped
