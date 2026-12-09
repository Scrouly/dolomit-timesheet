"""Тесты этапа 5: одиночный и пакетный импорт готовых книг .xlsx («Таб» и 3 видов «Вед»)."""

from __future__ import annotations

import pytest
from openpyxl import Workbook, load_workbook

from conftest import MONTH_NAMES
from dbf_factory import LSCHET_FIELDS, person_row, write_dbf
from tabeli.assignments import (
    BOOK_TAB,
    BOOK_VED_DRIVERS,
    BOOK_VED_PIECEWORK,
    BOOK_VED_STANDARD,
    ProfileStore,
    VedPerson,
    build_book_from_profile,
    TabPerson,
)
from tabeli.workbook_builder import build_tab_workbook, build_ved_workbook
from tabeli.xlsx_importer import detect_book_kind, find_master_sheet, import_book_profile, import_books_folder
from test_tab_book import SHIFT_1, SHIFT_2, five_day, make_graph


@pytest.fixture(scope="module")
def graphs():
    return [
        make_graph("1", {1: five_day}),
        make_graph("2.1", {1: SHIFT_1, 2: SHIFT_2}),
    ]


def test_import_new_format_tab_and_ved_roundtrip(tmp_path, graphs):
    tab_path = tmp_path / "sub" / "26Табель цех7.xlsx"
    tab_path.parent.mkdir()
    wb = build_tab_workbook(
        graphs,
        [
            TabPerson(101, "Первый Тест", "инженер", "1", hours_per_day=7.5),
            TabPerson(102, "Второй Тест", "мастер", "2.1 / бригада 2"),
        ],
        department="Цех №7",
        year=2026,
        month=3,
        head_title="Главный механик",
        head_name="А.Б.Вовов",
        author_name="В.Г.Дедов",
        extra_signers=[("Заместитель", "Е.Е.Замов")],
    )
    # Имитируем переименование вкладки «Таб» -> «Мастер»
    wb["Таб"].title = "Мастер"
    wb.save(tab_path)

    loaded_wb = load_workbook(tab_path)
    found = find_master_sheet(loaded_wb)
    assert found is not None and found[1] == BOOK_TAB and found[0].title == "Мастер"

    profile = import_book_profile(tab_path, year=2026, graphs=graphs, base_dir=tmp_path)
    assert profile.kind == BOOK_TAB
    assert profile.output_path == "sub\\26Табель цех7.xlsx" or profile.output_path == "sub/26Табель цех7.xlsx"
    assert profile.department == "Цех №7"
    assert profile.head_title == "Главный механик" and profile.head_name == "А.Б.Вовов"
    assert profile.author_name == "В.Г.Дедов"
    assert profile.extra_signers == (("Заместитель", "Е.Е.Замов"),)
    assert [(m.tn, m.graph_label, m.hours_per_day) for m in profile.members] == [
        (102, "2.1 / бригада 2", 8.0),
        (101, "1", 7.5),
    ]

    store = ProfileStore(tmp_path / "tab_sig.db")
    saved = store.upsert_profile(profile)
    reloaded = store.get_profile(saved.profile_id)
    assert reloaded is not None
    assert reloaded.head_title == "Главный механик"
    assert reloaded.author_name == "В.Г.Дедов"
    assert reloaded.extra_signers == (("Заместитель", "Е.Е.Замов"),)


def _make_legacy_tab_with_old_formulas(path):
    """Старый заводской табель с формулами ='2.1_2'!$B$12, *7.5 и листом 'календарь'."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Таб"
    ws["D1"] = "ТАБЕЛЬ УЧЕТА РАБОЧЕГО ВРЕМЕНИ"
    ws["A2"] = "Наименование структурного подразделения   Цех 7 ИТР"
    ws["B4"] = "Табельный №"
    ws["C4"] = "Фамилия, имя, отчество"
    ws["B7"], ws["C7"], ws["E7"] = 301, "Первый А.Б.", 4
    ws["G7"] = "=IF($AB$3=1,календарь!$B$12,календарь!$B$13)"
    ws["X8"] = "=X7*7.5"
    ws["B9"], ws["C9"] = 302, "Второй В.Г."
    ws["G9"] = "=IF($AB$3=1,'2.1_2'!$B$13,'2.1_2'!$B$14)"
    ws["C12"] = "Руководитель структурного подразделения"
    ws["Z12"] = "/ И.О.Директор /"
    # Встроенный лист 'календарь' совпадает по данным с графиком "1"
    cal = wb.create_sheet("календарь")
    cal["A8"] = "ГРАФИК работы №1 на 2026 год"
    for d in range(1, 32):
        cal.cell(11, 1 + d, d)
    for m in range(1, 13):
        cal.cell(11 + m, 1, MONTH_NAMES[m - 1])
        for idx, day in enumerate(five_day(m)):
            cal.cell(11 + m, 2 + idx, day)
    wb.save(path)


def test_import_legacy_formulas_and_embedded_calendar(tmp_path, graphs):
    path = tmp_path / "26Табель старый.xlsx"
    _make_legacy_tab_with_old_formulas(path)
    profile = import_book_profile(path, year=2026, graphs=graphs)
    assert profile.kind == BOOK_TAB
    assert profile.department == "Цех 7 ИТР" and profile.head_name == "И.О.Директор"
    assert profile.members[0].tn == 301
    assert profile.members[0].graph_label == "1"  # сопоставился лист 'календарь'
    assert profile.members[0].hours_per_day == 7.5
    assert profile.members[1].tn == 302
    assert profile.members[1].graph_label == "2.1 / бригада 2"  # распознан шаблон '2.1_2'


@pytest.mark.parametrize(
    ("variant", "expected_kind"),
    [("standard", BOOK_VED_STANDARD), ("piecework", BOOK_VED_PIECEWORK), ("drivers", BOOK_VED_DRIVERS)],
)
def test_detect_ved_variants_and_import_folder(tmp_path, graphs, variant, expected_kind):
    books = tmp_path / "books"
    (books / "Цех 7").mkdir(parents=True)
    (books / "Графики 2026").mkdir(parents=True)
    dbf = tmp_path / "dbf"
    dbf.mkdir()
    write_dbf(
        dbf / "LSCHET.DBF",
        LSCHET_FIELDS,
        [person_row(501, "Рабочий Тест", no="07", uch="01", RAZR=5)],
    )

    file_path = books / "Цех 7" / f"26Ведомость {variant}.xlsx"
    wb = build_ved_workbook(
        graphs,
        [VedPerson(501, "Рабочий Тест", "водитель", "2.1 / бригада 1", grade="6//1")],
        variant=variant,
        department="Автоколонна",
        year=2026,
        month=5,
        master_line="Мастер, А.А.Мастеров",
        head_name="Б.Б.Начальник",
        author_name="В.В.Табельщик",
    )
    wb.save(file_path)
    assert detect_book_kind(load_workbook(file_path)["Вед"]) == expected_kind

    # Временный файл ~$ и backup должны игнорироваться
    (books / "Цех 7" / "~$26Ведомость.xlsx").write_text("lock")
    (books / "Цех 7" / "26Ведомость_backup_20260101.xlsx").write_bytes(file_path.read_bytes())
    # Мусорная книга без табеля попадает в skipped
    Workbook().save(books / "other.xlsx")

    store = ProfileStore(tmp_path / "tabeli.db")
    imported, skipped = import_books_folder(books, store=store, year=2026, graphs=graphs, dbf_folder=dbf)
    assert len(imported) == 1
    assert len(skipped) == 1 and skipped[0][0].name == "other.xlsx"

    prof = imported[0]
    assert prof.kind == expected_kind
    assert prof.no_filter == "07" and prof.uch_filter == "01"
    assert prof.master_line == "Мастер, А.А.Мастеров"
    assert prof.author_name == "В.В.Табельщик" and prof.head_name == "Б.Б.Начальник"
    assert prof.members[0].graph_label == "2.1 / бригада 1"
    assert prof.members[0].grade_override == "6//1"  # в DBF RAZR=5, а в книге '6//1'


def test_import_tab_two_line_signatures_and_ved_sostavil(tmp_path, graphs):
    tab_path = tmp_path / "26Табель УРГМО.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Таб"
    ws["D1"] = "ТАБЕЛЬ УЧЕТА РАБОЧЕГО ВРЕМЕНИ"
    ws["A2"] = "Наименование структурного подразделения   УРГМО"
    ws["B4"] = "Табельный №"
    ws["B7"], ws["C7"] = 401, "Первый А.Б."
    ws["A9"] = "Сумма в часах"
    ws["C11"] = 'Начальник карьера "Гралево"'
    ws["C12"], ws["AA12"] = "по добыче доломита", "/ Н.Н.Карьеров /"
    ws["C13"] = "Заместитель начальника карьера"
    ws["C14"], ws["AA14"] = "по ремонту", "/ З.З.Ремонтов /"
    ws["C15"], ws["AA15"] = "Табель составил", "/ С.С.Табельщик /"
    wb.save(tab_path)

    tab_prof = import_book_profile(tab_path, year=2026, graphs=graphs)
    assert tab_prof.head_title == 'Начальник карьера "Гралево" по добыче доломита'
    assert tab_prof.head_name == "Н.Н.Карьеров"
    assert tab_prof.extra_signers == (("Заместитель начальника карьера по ремонту", "З.З.Ремонтов"),)
    assert tab_prof.author_name == "С.С.Табельщик"

    ved_path = tmp_path / "26Ведомость АХУ.xlsx"
    vwb = Workbook()
    vws = vwb.active
    vws.title = "Вед"
    vws["E2"] = "ВЕДОМОСТЬ"
    vws["A6"] = "АХУ"
    vws["A11"] = "Табельный №"
    vws["A15"], vws["C15"] = 401, "Первый А.Б."
    vws["O18"] = "ИТОГО"
    vws["A20"], vws["H20"] = "Составил", "В.В.Писарь"
    vws["Q20"], vws["AF20"] = "Руководитель структурного подразделения", "Б.Б.Глава"
    vwb.save(ved_path)

    ved_prof = import_book_profile(ved_path, year=2026, graphs=graphs)
    assert ved_prof.author_name == "В.В.Писарь" and ved_prof.head_name == "Б.Б.Глава"


def test_import_shifted_ved_section_headers_and_skip_aux_files(tmp_path, graphs):
    # Ведомость со строкой-подзаголовком «КПП №1» на строке 15, работники с 16-й (шаг сдвинут)
    books = tmp_path / "books"
    books.mkdir()
    ved_path = books / "26Ведомость СО контролеры.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Вед"
    ws["E3"] = "ВЕДОМОСТЬ"
    ws["A5"] = "Служба охраны"
    ws["A6"] = "Наименование структурного подразделения"
    ws["A7"] = "Начальник СО, И.И.Охранов"
    ws["A8"] = "Должность, Фамилия И.О."
    ws["A10"] = "Табельный №"
    ws["A15"] = "КПП №1"
    ws["A16"], ws["C16"] = 325, "Контролёр А.Б."
    ws["H16"] = "=IF($AC$10=1,календарь!$B$5,календарь!$B$6)"
    ws["O19"] = "ИТОГО"
    wb.save(ved_path)

    # Файлы вредности и протоколы должны пропускаться пакетным импортом
    vr_wb = Workbook()
    vr_ws = vr_wb.active
    vr_ws.title = "Таб"
    vr_ws["A1"] = "ТАБЕЛЬ УЧЕТА РАБОЧЕГО ВРЕМЕНИ ВО ВРЕДНЫХ УСЛОВИЯХ ТРУДА"
    assert detect_book_kind(vr_ws) is None
    vr_wb.save(books / "26Табель цех7 вредность.xlsx")
    Workbook().save(books / "26Протокол цех7.xlsx")
    Workbook().save(books / "26Табель 7вр.xlsx")

    prof = import_book_profile(ved_path, year=2026, graphs=graphs)
    assert prof.department == "Служба охраны"
    assert prof.master_line == "Начальник СО, И.И.Охранов"
    assert [(m.tn, m.graph_label) for m in prof.members] == [(325, "1")]

    store = ProfileStore(tmp_path / "skip.db")
    imported, skipped = import_books_folder(books, store=store, year=2026, graphs=graphs)
    assert [p.name for p in imported] == ["26Ведомость СО контролеры"]
    assert skipped == []
