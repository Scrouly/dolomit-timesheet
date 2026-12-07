"""Пересчёт книги в LibreOffice (headless): получаем значения формул без Excel."""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

SOFFICE = shutil.which("soffice") or shutil.which("libreoffice")
needs_libreoffice = pytest.mark.skipif(SOFFICE is None, reason="не найден LibreOffice (soffice)")


def recalculate(workbook: Workbook):
    """Сохранить книгу, пересчитать в LibreOffice и вернуть книгу со значениями формул."""
    with tempfile.TemporaryDirectory() as tmp:
        source = Path(tmp) / "book.xlsx"
        workbook.save(source)
        out_dir = Path(tmp) / "out"
        subprocess.run(
            [SOFFICE, "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML",
             "--outdir", str(out_dir), str(source)],
            check=True, capture_output=True, timeout=180,
        )  # fmt: skip
        return load_workbook(out_dir / "book.xlsx", data_only=True)


def value(ws, coordinate: str):
    """Значение ячейки; пустая строка из формулы считается пустой ячейкой."""
    cell = ws[coordinate].value
    return None if cell == "" else cell


def recalculate_many(workbooks: dict[str, Workbook]) -> dict[str, Workbook]:
    """То же для пачки книг за один запуск LibreOffice (быстрее, чем по одной)."""
    with tempfile.TemporaryDirectory() as tmp:
        src_dir, out_dir = Path(tmp) / "src", Path(tmp) / "out"
        src_dir.mkdir()
        paths = []
        for name, wb in workbooks.items():
            path = src_dir / f"{name}.xlsx"
            wb.save(path)
            paths.append(str(path))
        subprocess.run(
            [SOFFICE, "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML",
             "--outdir", str(out_dir), *paths],
            check=True, capture_output=True, timeout=1800,
        )  # fmt: skip
        return {name: load_workbook(out_dir / f"{name}.xlsx", data_only=True) for name in workbooks}
