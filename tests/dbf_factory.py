"""Минимальный писатель dBase III для тестов (настоящие DBF с ПДн в репозиторий не кладём)."""

from __future__ import annotations

import struct
from datetime import date
from pathlib import Path

Field = tuple[str, str, int, int]  # имя, тип (C/N/D), длина, знаков после запятой

LSCHET_FIELDS: list[Field] = [
    ("TN", "N", 5, 0),
    ("NO", "C", 2, 0),
    ("UCH", "C", 2, 0),
    ("FIO", "C", 45, 0),
    ("SHDOLGN", "N", 5, 0),
    ("KATEG", "N", 2, 0),
    ("DNRAB", "D", 8, 0),
    ("PR_DN", "C", 2, 0),
    ("RAZR", "N", 2, 0),
    ("DATA_UVL", "D", 8, 0),
    ("STAVKA", "N", 4, 2),
    # поле, которого программа читать не должна (имитация паспортных данных)
    ("PASPORT", "C", 12, 0),
]
OTDEL_FIELDS: list[Field] = [("NO", "C", 2, 0), ("UCH", "C", 2, 0), ("ONAMED", "C", 50, 0)]
DOLGN_FIELDS: list[Field] = [("DSHIFR", "N", 5, 0), ("DNAME", "C", 35, 0)]
KALEND_FIELDS: list[Field] = [
    ("GOD", "N", 4, 0),
    ("MES", "N", 2, 0),
    ("PR_DN", "C", 2, 0),
    ("FOND_CH", "N", 6, 2),
    ("KOL_RD", "N", 2, 0),
    ("GRAFIK", "C", 31, 0),
]


def _encode(value: object, ftype: str, length: int, decimals: int) -> bytes:
    if ftype == "C":
        return str(value or "").encode("cp866").ljust(length)[:length]
    if ftype == "D":
        text = value.strftime("%Y%m%d") if isinstance(value, date) else ""
        return text.encode("ascii").ljust(length)
    if ftype == "N":
        if value is None:
            return b" " * length
        text = f"{value:.{decimals}f}" if decimals else str(int(value))
        return text.encode("ascii").rjust(length)
    raise ValueError(ftype)


def write_dbf(
    path: Path,
    fields: list[Field],
    rows: list[dict],
    deleted: frozenset[int] = frozenset(),
) -> Path:
    record_len = 1 + sum(length for _, _, length, _ in fields)
    header_len = 32 + 32 * len(fields) + 1
    today = date.today()
    out = bytearray()
    out += struct.pack(
        "<BBBBIHH20x", 0x03, today.year - 1900, today.month, today.day,
        len(rows), header_len, record_len,
    )  # fmt: skip
    for name, ftype, length, decimals in fields:
        out += struct.pack(
            "<11sc4xBB14x", name.encode("ascii").ljust(11, b"\0"), ftype.encode(), length, decimals
        )
    out += b"\r"
    for index, row in enumerate(rows):
        out += b"*" if index in deleted else b" "
        for name, ftype, length, decimals in fields:
            out += _encode(row.get(name), ftype, length, decimals)
    out += b"\x1a"
    path.write_bytes(bytes(out))
    return path


def person_row(tn, fio="Иванов Иван Иванович", no="07", uch="01", code="90", **extra):
    row = {
        "TN": tn, "FIO": fio, "NO": no, "UCH": uch, "SHDOLGN": 83, "KATEG": 2,
        "DNRAB": date(2010, 3, 1), "PR_DN": code, "RAZR": 4, "DATA_UVL": None,
        "STAVKA": 1.0, "PASPORT": "MP1234567",
    }  # fmt: skip
    row.update(extra)
    return row
