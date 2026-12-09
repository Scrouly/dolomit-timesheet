"""Этап 5: портативное хранилище профилей книг и назначений графиков (SQLite).

База данных ``tabeli.db`` хранится в выбранной рабочей папке (рядом с программой
или в папке года), а пути к книгам и папкам сохраняются относительными
(``to_portable_path`` / ``from_portable_path``) — удобно для переноса и общей папки.
"""

from __future__ import annotations

import json
import os
import sqlite3
from collections.abc import Iterable, Mapping, Sequence
from contextlib import closing, contextmanager
from dataclasses import dataclass, replace
from pathlib import Path

from openpyxl import Workbook

from tabeli.dbf_reader import (
    Person,
    department_title,
    is_leader_person,
    read_departments,
    read_norms,
    read_people,
    read_positions,
)
from tabeli.graph_model import Graph, make_ozh_graph
from tabeli.graph_sheet import LabelEntry, find_label_entry, graph_label_table
from tabeli.make_tab import resolve_graph_label
from tabeli.suggest import PROBABLE, Suggestion, suggest_all
from tabeli.ved_sheet import VED_DRIVERS, VED_PIECEWORK, VED_STANDARD, VedPerson
from tabeli.workbook_builder import TabPerson, build_tab_workbook, build_ved_workbook

BOOK_TAB = "tab"
BOOK_VED_STANDARD = "ved_standard"
BOOK_VED_PIECEWORK = "ved_piecework"
BOOK_VED_DRIVERS = "ved_drivers"
BOOK_KINDS = (BOOK_TAB, BOOK_VED_STANDARD, BOOK_VED_PIECEWORK, BOOK_VED_DRIVERS)

BOOK_KIND_TITLES: dict[str, str] = {
    BOOK_TAB: "Табель («Таб»)",
    BOOK_VED_STANDARD: "Ведомость («Вед») — повременно-ремонтная",
    BOOK_VED_PIECEWORK: "Ведомость («Вед») — сдельная с КТУ и КД (Цех №7)",
    BOOK_VED_DRIVERS: "Ведомость («Вед») — водительская (классность)",
}

_KIND_TO_VED_VARIANT = {
    BOOK_VED_STANDARD: VED_STANDARD,
    BOOK_VED_PIECEWORK: VED_PIECEWORK,
    BOOK_VED_DRIVERS: VED_DRIVERS,
}


def ved_variant_of(kind: str) -> str | None:
    """Вариант листа «Вед» по виду профиля книги (или None для «Таб»)."""
    return _KIND_TO_VED_VARIANT.get(kind)


def to_portable_path(target: str | Path, base_dir: str | Path) -> str:
    """Преобразовать путь в относительный от ``base_dir`` (если он на том же диске)."""
    target_path = Path(target)
    base_path = Path(base_dir).resolve()
    resolved = target_path.resolve() if target_path.is_absolute() else (base_path / target_path).resolve()
    try:
        rel = os.path.relpath(resolved, base_path)
    except ValueError:
        return str(resolved)
    return str(Path(rel))


def from_portable_path(stored: str, base_dir: str | Path) -> Path:
    """Восстановить путь относительно ``base_dir``, если он сохранён как относительный."""
    path = Path(stored)
    if path.is_absolute():
        return path
    return (Path(base_dir).resolve() / path).resolve()


@dataclass(frozen=True, slots=True)
class ProfileMember:
    """Участник книги в сохранённом порядке."""

    tn: int
    position_order: int = 0
    graph_label: str = ""
    hours_per_day: float = 8.0
    grade_override: str = ""
    work_description: str = ""
    tariff: float | None = None


@dataclass(frozen=True, slots=True)
class BookProfile:
    """Профиль выходной Excel-книги (настройки шапки, шаблон и состав работников)."""

    year: int
    name: str
    kind: str
    output_path: str
    department: str = ""
    no_filter: str = ""
    uch_filter: str = ""
    master_line: str = ""
    head_title: str = ""
    head_name: str = ""
    author_name: str = ""
    extra_signers: tuple[tuple[str, str], ...] = ()
    with_ozh: bool = True
    extra_graphs: tuple[str, ...] = ()
    members: tuple[ProfileMember, ...] = ()
    profile_id: int | None = None

    def __post_init__(self) -> None:
        if self.kind not in BOOK_KINDS:
            raise ValueError(f"Неизвестный вид книги «{self.kind}» (допустимы: {BOOK_KINDS})")


@dataclass(frozen=True, slots=True)
class Assignment:
    """Постоянное назначение «работник → график / бригада» на год."""

    year: int
    tn: int
    graph_label: str
    hours_per_day: float = 8.0
    grade_override: str = ""
    source: str = "manual"


@dataclass(frozen=True, slots=True)
class AppSettings:
    """Последняя использованная конфигурация папок и параметров."""

    dbf_dir: str = ""
    graph_dirs: tuple[str, ...] = ()
    output_root: str = ""
    year: int = 2026
    month: int = 1
    theme: str = "light"


_SCHEMA = """
PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS settings (
    key TEXT PRIMARY KEY,
    value TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS assignments (
    year INTEGER NOT NULL,
    tn INTEGER NOT NULL,
    graph_label TEXT NOT NULL DEFAULT '',
    hours_per_day REAL NOT NULL DEFAULT 8.0,
    grade_override TEXT NOT NULL DEFAULT '',
    source TEXT NOT NULL DEFAULT 'manual',
    PRIMARY KEY (year, tn)
);

CREATE TABLE IF NOT EXISTS profiles (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    year INTEGER NOT NULL,
    name TEXT NOT NULL,
    kind TEXT NOT NULL,
    output_path TEXT NOT NULL,
    department TEXT NOT NULL DEFAULT '',
    no_filter TEXT NOT NULL DEFAULT '',
    uch_filter TEXT NOT NULL DEFAULT '',
    master_line TEXT NOT NULL DEFAULT '',
    head_title TEXT NOT NULL DEFAULT '',
    head_name TEXT NOT NULL DEFAULT '',
    author_name TEXT NOT NULL DEFAULT '',
    extra_signers TEXT NOT NULL DEFAULT '',
    with_ozh INTEGER NOT NULL DEFAULT 1,
    extra_graphs TEXT NOT NULL DEFAULT '',
    UNIQUE (year, output_path)
);

CREATE TABLE IF NOT EXISTS profile_members (
    profile_id INTEGER NOT NULL REFERENCES profiles(id) ON DELETE CASCADE,
    position_order INTEGER NOT NULL,
    tn INTEGER NOT NULL,
    graph_label TEXT NOT NULL DEFAULT '',
    hours_per_day REAL NOT NULL DEFAULT 8.0,
    grade_override TEXT NOT NULL DEFAULT '',
    work_description TEXT NOT NULL DEFAULT '',
    tariff REAL,
    PRIMARY KEY (profile_id, tn)
);
"""


class ProfileStore:
    """SQLite-хранилище профилей книг, состава работников и назначений графиков."""

    def __init__(self, db_path: str | Path) -> None:
        self.db_path = Path(db_path)
        self.base_dir = self.db_path.resolve().parent
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        with self._connect() as conn:
            conn.executescript(_SCHEMA)
            cols = {r["name"] for r in conn.execute("PRAGMA table_info(profiles)")}
            if "extra_graphs" not in cols:
                conn.execute("ALTER TABLE profiles ADD COLUMN extra_graphs TEXT NOT NULL DEFAULT ''")
            if "head_title" not in cols:
                conn.execute("ALTER TABLE profiles ADD COLUMN head_title TEXT NOT NULL DEFAULT ''")
            if "extra_signers" not in cols:
                conn.execute("ALTER TABLE profiles ADD COLUMN extra_signers TEXT NOT NULL DEFAULT ''")

    @contextmanager
    def _connect(self):
        with closing(sqlite3.connect(self.db_path)) as conn:
            conn.row_factory = sqlite3.Row
            conn.execute("PRAGMA foreign_keys = ON")
            with conn:
                yield conn

    # ------------------------------------------------------------------ настройки

    def save_settings(self, settings: AppSettings) -> None:
        raw_graphs = [to_portable_path(p, self.base_dir) for p in settings.graph_dirs if p]
        pairs = {
            "dbf_dir": to_portable_path(settings.dbf_dir, self.base_dir) if settings.dbf_dir else "",
            "graph_dirs": json.dumps(raw_graphs, ensure_ascii=False),
            "output_root": (
                to_portable_path(settings.output_root, self.base_dir) if settings.output_root else ""
            ),
            "year": str(settings.year),
            "month": str(settings.month),
            "theme": settings.theme or "light",
        }
        with self._connect() as conn:
            conn.executemany(
                "INSERT INTO settings(key, value) VALUES (?, ?) "
                "ON CONFLICT(key) DO UPDATE SET value = excluded.value",
                list(pairs.items()),
            )

    def load_settings(self) -> AppSettings:
        with self._connect() as conn:
            rows = {r["key"]: r["value"] for r in conn.execute("SELECT key, value FROM settings")}
        dbf_raw = rows.get("dbf_dir", "")
        out_raw = rows.get("output_root", "")
        graphs_raw = json.loads(rows["graph_dirs"]) if rows.get("graph_dirs") else []
        return AppSettings(
            dbf_dir=str(from_portable_path(dbf_raw, self.base_dir)) if dbf_raw else "",
            graph_dirs=tuple(str(from_portable_path(g, self.base_dir)) for g in graphs_raw),
            output_root=str(from_portable_path(out_raw, self.base_dir)) if out_raw else "",
            year=int(rows.get("year", 2026)),
            month=int(rows.get("month", 1)),
            theme=rows.get("theme", "light") or "light",
        )

    # ------------------------------------------------------------------ назначения графиков

    def set_assignment(
        self,
        year: int,
        tn: int,
        graph_label: str,
        *,
        hours_per_day: float = 8.0,
        grade_override: str = "",
        source: str = "manual",
    ) -> None:
        with self._connect() as conn:
            conn.execute(
                "INSERT INTO assignments(year, tn, graph_label, hours_per_day, grade_override, source) "
                "VALUES (?, ?, ?, ?, ?, ?) "
                "ON CONFLICT(year, tn) DO UPDATE SET "
                "graph_label=excluded.graph_label, hours_per_day=excluded.hours_per_day, "
                "grade_override=excluded.grade_override, source=excluded.source",
                (year, tn, graph_label, hours_per_day, grade_override, source),
            )

    def get_assignments(self, year: int) -> dict[int, Assignment]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT year, tn, graph_label, hours_per_day, grade_override, source "
                "FROM assignments WHERE year = ?",
                (year,),
            ).fetchall()
        return {
            int(r["tn"]): Assignment(
                year=int(r["year"]),
                tn=int(r["tn"]),
                graph_label=r["graph_label"],
                hours_per_day=float(r["hours_per_day"]),
                grade_override=r["grade_override"],
                source=r["source"],
            )
            for r in rows
        }

    # ------------------------------------------------------------------ профили книг

    def upsert_profile(self, profile: BookProfile, *, sync_assignments: bool = True) -> BookProfile:
        """Сохранить или обновить профиль книги и состав её участников."""
        extra_json = json.dumps(list(profile.extra_graphs), ensure_ascii=False)
        signers_json = json.dumps(
            [[r, n] for r, n in profile.extra_signers], ensure_ascii=False
        )
        with self._connect() as conn:
            if profile.profile_id is not None:
                conn.execute(
                    "UPDATE profiles SET year=?, name=?, kind=?, output_path=?, department=?, "
                    "no_filter=?, uch_filter=?, master_line=?, head_title=?, head_name=?, "
                    "author_name=?, extra_signers=?, with_ozh=?, extra_graphs=? WHERE id=?",
                    (
                        profile.year,
                        profile.name,
                        profile.kind,
                        profile.output_path,
                        profile.department,
                        profile.no_filter,
                        profile.uch_filter,
                        profile.master_line,
                        profile.head_title,
                        profile.head_name,
                        profile.author_name,
                        signers_json,
                        int(profile.with_ozh),
                        extra_json,
                        profile.profile_id,
                    ),
                )
                profile_id = profile.profile_id
            else:
                existing = conn.execute(
                    "SELECT id FROM profiles WHERE year=? AND output_path=?",
                    (profile.year, profile.output_path),
                ).fetchone()
                if existing is not None:
                    profile_id = int(existing["id"])
                    conn.execute(
                        "UPDATE profiles SET name=?, kind=?, department=?, no_filter=?, uch_filter=?, "
                        "master_line=?, head_title=?, head_name=?, author_name=?, extra_signers=?, "
                        "with_ozh=?, extra_graphs=? WHERE id=?",
                        (
                            profile.name,
                            profile.kind,
                            profile.department,
                            profile.no_filter,
                            profile.uch_filter,
                            profile.master_line,
                            profile.head_title,
                            profile.head_name,
                            profile.author_name,
                            signers_json,
                            int(profile.with_ozh),
                            extra_json,
                            profile_id,
                        ),
                    )
                else:
                    cur = conn.execute(
                        "INSERT INTO profiles(year, name, kind, output_path, department, "
                        "no_filter, uch_filter, master_line, head_title, head_name, author_name, "
                        "extra_signers, with_ozh, extra_graphs) "
                        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                        (
                            profile.year,
                            profile.name,
                            profile.kind,
                            profile.output_path,
                            profile.department,
                            profile.no_filter,
                            profile.uch_filter,
                            profile.master_line,
                            profile.head_title,
                            profile.head_name,
                            profile.author_name,
                            signers_json,
                            int(profile.with_ozh),
                            extra_json,
                        ),
                    )
                    assert cur.lastrowid is not None
                    profile_id = int(cur.lastrowid)

            conn.execute("DELETE FROM profile_members WHERE profile_id = ?", (profile_id,))
            seen_tns: set[int] = set()
            normalized_members: list[ProfileMember] = []
            for idx, member in enumerate(profile.members):
                if member.tn in seen_tns:
                    continue
                seen_tns.add(member.tn)
                clean = ProfileMember(
                    tn=member.tn,
                    position_order=len(normalized_members),
                    graph_label=member.graph_label,
                    hours_per_day=member.hours_per_day,
                    grade_override=member.grade_override,
                    work_description=member.work_description,
                    tariff=member.tariff,
                )
                normalized_members.append(clean)
                conn.execute(
                    "INSERT INTO profile_members(profile_id, position_order, tn, graph_label, "
                    "hours_per_day, grade_override, work_description, tariff) "
                    "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                    (
                        profile_id,
                        clean.position_order,
                        clean.tn,
                        clean.graph_label,
                        clean.hours_per_day,
                        clean.grade_override,
                        clean.work_description,
                        clean.tariff,
                    ),
                )
                if sync_assignments and clean.graph_label:
                    conn.execute(
                        "INSERT INTO assignments(year, tn, graph_label, hours_per_day, "
                        "grade_override, source) VALUES (?, ?, ?, ?, ?, ?) "
                        "ON CONFLICT(year, tn) DO UPDATE SET "
                        "graph_label=excluded.graph_label, "
                        "hours_per_day=excluded.hours_per_day, "
                        "grade_override=CASE WHEN excluded.grade_override<>'' "
                        "THEN excluded.grade_override ELSE assignments.grade_override END, "
                        "source=excluded.source",
                        (
                            profile.year,
                            clean.tn,
                            clean.graph_label,
                            clean.hours_per_day,
                            clean.grade_override,
                            "profile",
                        ),
                    )

        return BookProfile(
            year=profile.year,
            name=profile.name,
            kind=profile.kind,
            output_path=profile.output_path,
            department=profile.department,
            no_filter=profile.no_filter,
            uch_filter=profile.uch_filter,
            master_line=profile.master_line,
            head_title=profile.head_title,
            head_name=profile.head_name,
            author_name=profile.author_name,
            extra_signers=profile.extra_signers,
            with_ozh=profile.with_ozh,
            extra_graphs=profile.extra_graphs,
            members=tuple(normalized_members),
            profile_id=profile_id,
        )

    def _hydrate_profile(self, conn: sqlite3.Connection, row: sqlite3.Row) -> BookProfile:
        pid = int(row["id"])
        mrows = conn.execute(
            "SELECT tn, position_order, graph_label, hours_per_day, grade_override, "
            "work_description, tariff FROM profile_members WHERE profile_id=? ORDER BY position_order",
            (pid,),
        ).fetchall()
        members = tuple(
            ProfileMember(
                tn=int(m["tn"]),
                position_order=int(m["position_order"]),
                graph_label=m["graph_label"],
                hours_per_day=float(m["hours_per_day"]),
                grade_override=m["grade_override"],
                work_description=m["work_description"],
                tariff=float(m["tariff"]) if m["tariff"] is not None else None,
            )
            for m in mrows
        )
        raw_extra = row["extra_graphs"] if "extra_graphs" in row.keys() else ""
        extra_graphs = tuple(json.loads(raw_extra)) if raw_extra else ()
        raw_signers = row["extra_signers"] if "extra_signers" in row.keys() else ""
        extra_signers = (
            tuple((str(pair[0]), str(pair[1])) for pair in json.loads(raw_signers) if len(pair) >= 2)
            if raw_signers
            else ()
        )
        return BookProfile(
            profile_id=pid,
            year=int(row["year"]),
            name=row["name"],
            kind=row["kind"],
            output_path=row["output_path"],
            department=row["department"],
            no_filter=row["no_filter"],
            uch_filter=row["uch_filter"],
            master_line=row["master_line"],
            head_title=row["head_title"] if "head_title" in row.keys() else "",
            head_name=row["head_name"],
            author_name=row["author_name"],
            extra_signers=extra_signers,
            with_ozh=bool(row["with_ozh"]),
            extra_graphs=extra_graphs,
            members=members,
        )

    def get_profile(self, profile_id: int) -> BookProfile | None:
        with self._connect() as conn:
            row = conn.execute("SELECT * FROM profiles WHERE id = ?", (profile_id,)).fetchone()
            return self._hydrate_profile(conn, row) if row is not None else None

    def get_profile_by_path(self, year: int, output_path: str) -> BookProfile | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM profiles WHERE year = ? AND output_path = ?",
                (year, output_path),
            ).fetchone()
            return self._hydrate_profile(conn, row) if row is not None else None

    def list_profiles(self, year: int | None = None) -> list[BookProfile]:
        with self._connect() as conn:
            if year is None:
                rows = conn.execute("SELECT * FROM profiles ORDER BY year, output_path, name").fetchall()
            else:
                rows = conn.execute(
                    "SELECT * FROM profiles WHERE year = ? ORDER BY output_path, name",
                    (year,),
                ).fetchall()
            return [self._hydrate_profile(conn, r) for r in rows]

    def delete_profile(self, profile_id: int) -> None:
        with self._connect() as conn:
            conn.execute("DELETE FROM profiles WHERE id = ?", (profile_id,))


# ------------------------------------------------------------------ разрешение расписаний и сборка


def resolve_member_schedule(
    member: ProfileMember,
    person: Person | None,
    assignments: Mapping[int, Assignment],
    suggestions: Mapping[str, Suggestion],
    entries: Sequence[LabelEntry],
) -> tuple[str, str]:
    """Определить подпись графика для участника и статус ('assigned'|'unique'|'probable'|'none').

    Приоритет:
    1) явный выбор в самом профиле книги;
    2) глобальное назначение за год из таблицы ``assignments``;
    3) точная автоподсказка по ``KALEND.DBF`` (``UNIQUE``).
    """
    if member.graph_label:
        matched = find_label_entry(entries, member.graph_label)
        if matched is not None:
            return matched.label, "assigned"
    global_item = assignments.get(member.tn)
    if global_item and global_item.graph_label:
        matched = find_label_entry(entries, global_item.graph_label)
        if matched is not None:
            return matched.label, "assigned"
    if person is None:
        return "", "none"
    label = resolve_graph_label(person.schedule_code, dict(suggestions), list(entries))
    if label:
        return label, "unique"
    suggestion = suggestions.get(person.schedule_code)
    if suggestion and suggestion.status == PROBABLE:
        return "", "probable"
    return "", "none"


def effective_graphs(graphs: Sequence[Graph], *, year: int, with_ozh: bool) -> list[Graph]:
    """Подготовить список графиков (при ``with_ozh=True`` добавляется встроенный «ОЖ»)."""
    out = list(graphs)
    if with_ozh and not any(g.name.upper() == "ОЖ" for g in out):
        out.append(make_ozh_graph(year))
    return out


def sort_profile_members(
    members: Iterable[ProfileMember],
    people_by_tn: Mapping[int, Person],
    positions: Mapping[int, str] | None = None,
) -> list[ProfileMember]:
    """Упорядочить участников: сначала руководители (по ТН), затем остальные (по ТН)."""
    pos_map = positions or {}

    def _key(member: ProfileMember) -> tuple[int, int]:
        person = people_by_tn.get(member.tn)
        pos_name = (
            pos_map.get(person.position_code, "")
            if (person and person.position_code is not None)
            else ""
        )
        return (0 if is_leader_person(person, pos_name) else 1, member.tn)

    return [replace(m, position_order=idx) for idx, m in enumerate(sorted(members, key=_key))]


def build_book_from_profile(
    profile: BookProfile,
    *,
    dbf_folder: str | Path,
    graphs: Sequence[Graph],
    store: ProfileStore | None = None,
    month: int = 1,
    people_by_tn: Mapping[int, Person] | None = None,
    positions: Mapping[int, str] | None = None,
    departments: Mapping[tuple[str, str], str] | None = None,
    norms: Mapping[str, Mapping[int, object]] | None = None,
) -> Workbook:
    """Собрать Excel-книгу («Таб» или «Вед») по профилю книги."""
    if people_by_tn is None:
        people_by_tn = {p.tn: p for p in read_people(dbf_folder)}
    if positions is None:
        positions = read_positions(dbf_folder)
    if departments is None:
        departments = read_departments(dbf_folder)
    if norms is None:
        norms = read_norms(dbf_folder, profile.year)

    used_graphs = effective_graphs(graphs, year=profile.year, with_ozh=profile.with_ozh)
    entries = graph_label_table(used_graphs)
    suggestions = suggest_all(norms, used_graphs)  # type: ignore[arg-type]
    assignments = store.get_assignments(profile.year) if store is not None else {}
    sorted_members = sort_profile_members(profile.members, people_by_tn, positions)

    dept = profile.department or department_title(
        dict(departments),
        profile.no_filter or None,
        profile.uch_filter or None,
    )

    if profile.kind == BOOK_TAB:
        tab_rows: list[TabPerson] = []
        for member in sorted_members:
            person = people_by_tn.get(member.tn)
            label, _ = resolve_member_schedule(member, person, assignments, suggestions, entries)
            fio = person.fio if person else f"ТН {member.tn}"
            pos = (
                positions.get(person.position_code, "")
                if (person and person.position_code)
                else ""
            )
            qual = member.grade_override or (str(person.grade) if (person and person.grade) else "")
            cat = person.category if person else ""
            tab_rows.append(
                TabPerson(
                    tn=member.tn,
                    fio=fio,
                    position=pos,
                    graph_label=label,
                    hours_per_day=member.hours_per_day,
                    qualification=qual,
                    category=cat,
                )
            )
        return build_tab_workbook(
            used_graphs,
            tab_rows,
            department=dept,
            year=profile.year,
            month=month,
            head_name=profile.head_name,
            head_title=profile.head_title,
            author_name=profile.author_name,
            extra_signers=profile.extra_signers,
            extra_graphs=profile.extra_graphs,
        )

    variant = ved_variant_of(profile.kind)
    assert variant is not None
    ved_rows: list[VedPerson] = []
    for member in sorted_members:
        person = people_by_tn.get(member.tn)
        label, _ = resolve_member_schedule(member, person, assignments, suggestions, entries)
        fio = person.fio if person else f"ТН {member.tn}"
        pos = positions.get(person.position_code, "") if (person and person.position_code) else ""
        grade: int | str | None = (
            member.grade_override
            if member.grade_override
            else (person.grade if person else None)
        )
        ved_rows.append(
            VedPerson(
                tn=member.tn,
                fio=fio,
                position=pos,
                graph_label=label,
                grade=grade,
                work_description=member.work_description,
                tariff=member.tariff,
            )
        )
    return build_ved_workbook(
        used_graphs,
        ved_rows,
        variant=variant,
        department=dept,
        year=profile.year,
        month=month,
        master_line=profile.master_line,
        head_name=profile.head_name,
        author_name=profile.author_name,
        extra_graphs=profile.extra_graphs,
    )


def generate_all_profiles(
    store: ProfileStore,
    *,
    year: int,
    output_root: str | Path,
    dbf_folder: str | Path,
    graphs: Sequence[Graph],
    month: int = 1,
) -> list[Path]:
    """Сформировать и сохранить в ``output_root`` все книги за указанный год."""
    profiles = store.list_profiles(year)
    if not profiles:
        return []
    root = Path(output_root)
    people_by_tn = {p.tn: p for p in read_people(dbf_folder)}
    positions = read_positions(dbf_folder)
    departments = read_departments(dbf_folder)
    norms = read_norms(dbf_folder, year)

    written: list[Path] = []
    for profile in profiles:
        wb = build_book_from_profile(
            profile,
            dbf_folder=dbf_folder,
            graphs=graphs,
            store=store,
            month=month,
            people_by_tn=people_by_tn,
            positions=positions,
            departments=departments,
            norms=norms,
        )
        rel = Path(profile.output_path)
        target = rel if rel.is_absolute() else root / rel
        target.parent.mkdir(parents=True, exist_ok=True)
        wb.save(target)
        written.append(target)
    return written
