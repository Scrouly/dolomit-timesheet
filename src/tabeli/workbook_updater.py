"""Этап 6: безопасное обновление существующих книг и перенос на новый год.

При обновлении существующей книги:
1. Находит шаблонный лист («Таб» / «Вед», даже если вкладка переименована) и считывает
   ручные правки графика / «часов в день» / классности, сделанные в Excel.
2. Показывает изменения в ``LSCHET.DBF``: принятых в цех, уволенных и переведённых в другой
   цех (чтобы никого не удалить молча).
3. Создаёт резервную копию ``*_backup_YYYYMMDD_HHMMSS.xlsx`` и пересобирает **только**
   мастер-лист и листы «графики» / «списки». Месячные вкладки (``'01'..'12'``) и листы
   вредности (``'вр'``) остаются полностью нетронутыми.
"""

from __future__ import annotations

import re
import shutil
from collections.abc import Iterable, Mapping, Sequence
from copy import copy
from dataclasses import dataclass, replace
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.worksheet import Worksheet

from tabeli.assignments import (
    BOOK_TAB,
    BookProfile,
    ProfileMember,
    ProfileStore,
    build_book_from_profile,
    effective_graphs,
    sort_profile_members,
    to_portable_path,
)
from tabeli.dbf_reader import (
    CONTRACT_DEPARTMENT,
    Person,
    person_sort_key,
    read_departments,
    read_norms,
    read_people,
    read_positions,
    worked_in_period,
)
from tabeli.graph_model import Graph
from tabeli.graph_sheet import graph_label_table, select_book_entries, write_schedule_sheets
from tabeli.make_tab import resolve_graph_label
from tabeli.suggest import suggest_all
from tabeli.xlsx_importer import detect_book_kind, find_master_sheet, import_book_profile


@dataclass(frozen=True, slots=True)
class ManualMemberEdit:
    """Отличие параметров работника в Excel по сравнению с сохранённым профилем."""

    tn: int
    graph_label: str
    hours_per_day: float
    grade_override: str
    work_description: str


@dataclass(frozen=True, slots=True)
class UpdatePlan:
    """Предварительный план обновления существующей книги .xlsx."""

    xlsx_path: Path
    master_sheet_name: str
    kind: str
    profile: BookProfile
    excel_edits: tuple[ManualMemberEdit, ...]
    newly_hired: tuple[Person, ...]
    dismissed: tuple[Person, ...]
    transferred: tuple[Person, ...]
    preserved_sheets: tuple[str, ...]


@dataclass(frozen=True, slots=True)
class RolloverReport:
    """Сводка переноса профилей на следующий год."""

    profiles_copied: int
    members_kept: int
    members_dismissed: int
    schedules_kept: int
    schedules_reassigned: int
    schedules_unassigned: int


def _copy_worksheet_contents(src: Worksheet, dst: Worksheet) -> None:
    """Полностью скопировать ячейки, стили (в таблицу стилей dst), объединения и настройки."""
    if dst.max_row > 0:
        for merged in list(dst.merged_cells.ranges):
            dst.unmerge_cells(str(merged))
        dst.delete_rows(1, dst.max_row)
    dst.data_validations.dataValidation.clear()

    for r_idx, row in enumerate(src.iter_rows(min_row=1, max_row=src.max_row, max_col=src.max_column), start=1):
        for c_idx, sc in enumerate(row, start=1):
            dc = dst.cell(r_idx, c_idx, value=sc.value)
            if sc.has_style:
                dc.font = copy(sc.font)
                dc.fill = copy(sc.fill)
                dc.border = copy(sc.border)
                dc.alignment = copy(sc.alignment)
                dc.number_format = sc.number_format
                dc.protection = copy(sc.protection)

    for rng in src.merged_cells.ranges:
        dst.merge_cells(str(rng))

    for r_idx, dim in src.row_dimensions.items():
        if dim.height is not None:
            dst.row_dimensions[r_idx].height = dim.height
        dst.row_dimensions[r_idx].hidden = dim.hidden

    for col_key, dim in src.column_dimensions.items():
        if dim.width is not None:
            dst.column_dimensions[col_key].width = dim.width
        dst.column_dimensions[col_key].hidden = dim.hidden

    for dv in src.data_validations.dataValidation:
        new_dv = DataValidation(
            type=dv.type,
            formula1=dv.formula1,
            formula2=dv.formula2,
            allow_blank=dv.allow_blank,
            operator=dv.operator,
            showErrorMessage=dv.showErrorMessage,
            errorTitle=dv.errorTitle,
            error=dv.error,
        )
        new_dv.add(str(dv.sqref))
        dst.add_data_validation(new_dv)

    dst.freeze_panes = src.freeze_panes
    if src.print_area:
        # Заменяем префикс старого имени листа в print_area, если openpyxl добавил имя
        area = re.sub(r"^[^!]+!", "", str(src.print_area))
        dst.print_area = area
    if src.sheet_properties.pageSetUpPr is not None:
        dst.sheet_properties.pageSetUpPr = PageSetupProperties(
            fitToPage=src.sheet_properties.pageSetUpPr.fitToPage
        )
    dst.page_setup.fitToWidth = src.page_setup.fitToWidth
    dst.page_setup.fitToHeight = src.page_setup.fitToHeight
    dst.page_setup.orientation = src.page_setup.orientation
    dst.page_setup.paperSize = src.page_setup.paperSize


def _matches_filter(person: Person, no_filter: str, uch_filter: str) -> bool:
    if no_filter and person.no != no_filter:
        return False
    if uch_filter and person.uch != uch_filter:
        return False
    return True


def _is_schedule_sheet(ws: Worksheet, master_title: str) -> bool:
    """Является ли вкладка справочной вкладкой графика (которую можно перегенерировать)."""
    if ws.title == master_title:
        return False
    low = ws.title.strip().lower()
    if low in ("графики", "списки", "календарь", "ож", "гр_ож"):
        return True
    if low == "условные обозначения" or low.startswith("вр") or low.isdigit():
        return False
    if detect_book_kind(ws) is not None:
        return False
    col_a = [str(ws.cell(r, 1).value or "").strip().lower() for r in range(1, min(ws.max_row, 15) + 1)]
    return "январь" in col_a and any(m in col_a for m in ("месяц", "февраль"))


def inspect_workbook_for_update(
    xlsx_path: str | Path,
    *,
    year: int,
    dbf_folder: str | Path,
    graphs: Sequence[Graph],
    profile: BookProfile | None = None,
    store: ProfileStore | None = None,
    people_by_tn: Mapping[int, Person] | None = None,
) -> UpdatePlan:
    """Проанализировать существующую книгу и DBF перед обновлением (ничего не записывает)."""
    path = Path(xlsx_path)
    wb = load_workbook(path, data_only=False)
    found = find_master_sheet(wb)
    if found is None:
        raise ValueError(f"В файле {path.name} не найден шаблонный лист «Таб» или «Вед»")
    master_ws, kind = found

    if people_by_tn is None:
        people_by_tn = {p.tn: p for p in read_people(dbf_folder)}

    excel_profile = import_book_profile(
        path,
        year=year,
        graphs=graphs,
        base_dir=store.base_dir if store is not None else path.parent,
        dbf_people=people_by_tn,
    )

    stored_profile = profile
    if stored_profile is None and store is not None:
        rel = to_portable_path(path, store.base_dir)
        stored_profile = store.get_profile_by_path(year, rel) or store.get_profile_by_path(
            year, path.name
        )

    if stored_profile is not None:
        base_members = {m.tn: m for m in stored_profile.members}
        merged_profile = replace(
            stored_profile,
            kind=kind,
            department=excel_profile.department or stored_profile.department,
            master_line=excel_profile.master_line or stored_profile.master_line,
            head_title=excel_profile.head_title or stored_profile.head_title,
            head_name=excel_profile.head_name or stored_profile.head_name,
            author_name=excel_profile.author_name or stored_profile.author_name,
            extra_signers=excel_profile.extra_signers or stored_profile.extra_signers,
            members=excel_profile.members,
        )
    else:
        base_members = {}
        merged_profile = excel_profile

    excel_edits: list[ManualMemberEdit] = []
    for em in excel_profile.members:
        bm = base_members.get(em.tn)
        if bm is None:
            if em.graph_label or em.hours_per_day != 8.0 or em.grade_override or em.work_description:
                excel_edits.append(
                    ManualMemberEdit(
                        em.tn, em.graph_label, em.hours_per_day, em.grade_override, em.work_description
                    )
                )
        elif (
            (em.graph_label and em.graph_label != bm.graph_label)
            or abs(em.hours_per_day - bm.hours_per_day) > 1e-6
            or em.grade_override != bm.grade_override
            or em.work_description != bm.work_description
        ):
            excel_edits.append(
                ManualMemberEdit(
                    em.tn, em.graph_label, em.hours_per_day, em.grade_override, em.work_description
                )
            )

    member_tns = [m.tn for m in excel_profile.members]
    member_tn_set = set(member_tns)

    dismissed: list[Person] = []
    transferred: list[Person] = []
    for tn in member_tns:
        person = people_by_tn.get(tn)
        if person is None:
            continue
        if person.dismissed is not None:
            dismissed.append(person)
        elif merged_profile.no_filter and not _matches_filter(
            person, merged_profile.no_filter, merged_profile.uch_filter
        ):
            transferred.append(person)

    newly_hired: list[Person] = []
    if merged_profile.no_filter:
        start, end = date(year, 1, 1), date(year, 12, 31)
        for person in sorted(
            people_by_tn.values(),
            key=person_sort_key,
        ):
            if person.tn in member_tn_set or person.no == CONTRACT_DEPARTMENT:
                continue
            if person.dismissed is not None or not worked_in_period(person, start, end):
                continue
            if _matches_filter(person, merged_profile.no_filter, merged_profile.uch_filter):
                newly_hired.append(person)

    schedule_sheets = {ws.title for ws in wb.worksheets if _is_schedule_sheet(ws, master_ws.title)}
    preserved = tuple(
        name
        for name in wb.sheetnames
        if name != master_ws.title and name not in schedule_sheets
    )
    return UpdatePlan(
        xlsx_path=path,
        master_sheet_name=master_ws.title,
        kind=kind,
        profile=merged_profile,
        excel_edits=tuple(excel_edits),
        newly_hired=tuple(newly_hired),
        dismissed=tuple(dismissed),
        transferred=tuple(transferred),
        preserved_sheets=preserved,
    )


def apply_workbook_update(
    plan: UpdatePlan,
    *,
    dbf_folder: str | Path,
    graphs: Sequence[Graph],
    store: ProfileStore | None = None,
    add_tns: Iterable[int] = (),
    remove_tns: Iterable[int] = (),
    sync_excel_edits: bool = True,
    create_backup: bool = True,
    month: int | None = None,
) -> Path | None:
    """Обновить мастер-лист и справочные листы, сохранив вкладки месяцев и вредности.

    Возвращает путь к созданной резервной копии (или ``None``).
    """
    path = plan.xlsx_path
    backup_path: Path | None = None
    if create_backup:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = path.with_name(f"{path.stem}_backup_{stamp}{path.suffix}")
        shutil.copy2(path, backup_path)

    remove_set = set(remove_tns)
    edits_by_tn = {e.tn: e for e in plan.excel_edits} if sync_excel_edits else {}

    updated_members: list[ProfileMember] = []
    seen_tns: set[int] = set()
    for member in plan.profile.members:
        if member.tn in remove_set:
            continue
        edit = edits_by_tn.get(member.tn)
        if edit is not None:
            member = replace(
                member,
                graph_label=edit.graph_label or member.graph_label,
                hours_per_day=edit.hours_per_day,
                grade_override=edit.grade_override or member.grade_override,
                work_description=edit.work_description or member.work_description,
            )
        updated_members.append(replace(member, position_order=len(updated_members)))
        seen_tns.add(member.tn)

    for tn in add_tns:
        if tn not in seen_tns and tn not in remove_set:
            updated_members.append(ProfileMember(tn=tn, position_order=len(updated_members)))
            seen_tns.add(tn)

    people_by_tn = {p.tn: p for p in read_people(dbf_folder)}
    positions = read_positions(dbf_folder)
    updated_members = sort_profile_members(updated_members, people_by_tn, positions)

    new_profile = replace(plan.profile, members=tuple(updated_members))
    if store is not None:
        new_profile = store.upsert_profile(new_profile, sync_assignments=sync_excel_edits)

    # Определим текущий номер месяца на мастер-листе, если явно не передан
    wb = load_workbook(path, data_only=False)
    master_ws = wb[plan.master_sheet_name]
    if month is None:
        raw_month = master_ws["AB3"].value if plan.kind == BOOK_TAB else (
            master_ws["AD10"].value if "piecework" in plan.kind else master_ws["AC10"].value
        )
        month = int(raw_month) if isinstance(raw_month, (int, float)) and 1 <= int(raw_month) <= 12 else 1

    fresh_wb = build_book_from_profile(
        new_profile,
        dbf_folder=dbf_folder,
        graphs=graphs,
        store=store,
        month=month,
        people_by_tn=people_by_tn,
        positions=positions,
    )
    fresh_master = fresh_wb["Таб"] if plan.kind == BOOK_TAB else fresh_wb["Вед"]

    used_graphs = effective_graphs(graphs, year=new_profile.year, with_ozh=new_profile.with_ozh)
    entries = graph_label_table(used_graphs)
    book_entries = select_book_entries(
        entries,
        [m.graph_label for m in new_profile.members],
        new_profile.extra_graphs,
    )

    # Удаляем прежние вкладки графиков (не трогая 'условные обозначения', '01'..'12', 'вр')
    old_schedules = [ws.title for ws in wb.worksheets if _is_schedule_sheet(ws, plan.master_sheet_name)]
    for title in old_schedules:
        if title in wb.sheetnames:
            del wb[title]

    preserved_tail = [
        name
        for name in wb.sheetnames
        if name not in (plan.master_sheet_name, "условные обозначения")
    ]
    new_graph_sheets = write_schedule_sheets(wb, book_entries, new_profile.year)

    # Обновляем мастер-лист на месте, не трогая '01'..'12' и 'вр'
    _copy_worksheet_contents(fresh_master, master_ws)

    desired = [
        *(["условные обозначения"] if "условные обозначения" in wb.sheetnames else []),
        *new_graph_sheets,
        plan.master_sheet_name,
        *[s for s in preserved_tail if s not in new_graph_sheets],
    ]
    wb._sheets = [wb[name] for name in desired if name in wb.sheetnames]  # noqa: SLF001
    wb.active = wb.sheetnames.index(plan.master_sheet_name)
    wb.save(path)
    return backup_path


def _rename_year_prefix(text: str, from_year: int, to_year: int) -> str:
    """Переименовать префикс года в имени/пути книги: 26Табель -> 27Табель, 2026 -> 2027."""
    from_2 = str(from_year)[-2:]
    to_2 = str(to_year)[-2:]
    out = re.sub(
        rf"(^|[\\/])({re.escape(from_2)})(?=(?:[А-ЯЁA-Za-z]|_))",
        rf"\g<1>{to_2}",
        text,
    )
    out = out.replace(str(from_year), str(to_year))
    return out


def rollover_profiles_to_year(
    store: ProfileStore,
    *,
    from_year: int,
    to_year: int,
    dbf_folder: str | Path,
    new_graphs: Sequence[Graph],
) -> RolloverReport:
    """Перенести все профили книг с ``from_year`` на ``to_year`` (с автозаменой 26->27 и отсевом уволенных)."""
    source_profiles = store.list_profiles(from_year)
    if not source_profiles:
        return RolloverReport(0, 0, 0, 0, 0, 0)

    people_by_tn = {p.tn: p for p in read_people(dbf_folder)}
    norms = read_norms(dbf_folder, to_year)
    old_assignments = store.get_assignments(from_year)
    new_year_start = date(to_year, 1, 1)

    copied = 0
    kept = 0
    dismissed_cnt = 0
    sched_kept = 0
    sched_reassigned = 0
    sched_unassigned = 0

    for src in source_profiles:
        used_graphs = effective_graphs(new_graphs, year=to_year, with_ozh=src.with_ozh)
        entries = graph_label_table(used_graphs)
        known_labels = {e.label for e in entries}
        suggestions = suggest_all(norms, used_graphs)

        new_members: list[ProfileMember] = []
        for member in src.members:
            person = people_by_tn.get(member.tn)
            if person is not None and person.dismissed is not None and person.dismissed < new_year_start:
                dismissed_cnt += 1
                continue

            kept += 1
            desired_label = member.graph_label or (
                old_assignments[member.tn].graph_label if member.tn in old_assignments else ""
            )
            if desired_label and desired_label in known_labels:
                final_label = desired_label
                sched_kept += 1
            elif person is not None:
                auto = resolve_graph_label(person.schedule_code, suggestions, entries)
                if auto:
                    final_label = auto
                    sched_reassigned += 1
                else:
                    final_label = ""
                    sched_unassigned += 1
            else:
                final_label = ""
                sched_unassigned += 1

            new_members.append(
                replace(member, position_order=len(new_members), graph_label=final_label)
            )

        new_profile = BookProfile(
            year=to_year,
            name=_rename_year_prefix(src.name, from_year, to_year),
            kind=src.kind,
            output_path=_rename_year_prefix(src.output_path, from_year, to_year),
            department=src.department,
            no_filter=src.no_filter,
            uch_filter=src.uch_filter,
            master_line=src.master_line,
            head_title=src.head_title,
            head_name=src.head_name,
            author_name=src.author_name,
            extra_signers=src.extra_signers,
            with_ozh=src.with_ozh,
            extra_graphs=src.extra_graphs,
            members=tuple(new_members),
        )
        store.upsert_profile(new_profile)
        copied += 1

    return RolloverReport(
        profiles_copied=copied,
        members_kept=kept,
        members_dismissed=dismissed_cnt,
        schedules_kept=sched_kept,
        schedules_reassigned=sched_reassigned,
        schedules_unassigned=sched_unassigned,
    )
