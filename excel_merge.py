"""Oson savat Excel fayllarini bitta faylga birlashtirish."""

from __future__ import annotations

from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import BinaryIO, Iterable

from openpyxl import Workbook, load_workbook

# frontend/src/utils/exportExcel.ts — IMPORT_HEADERS bilan bir xil
IMPORT_HEADERS = (
    "Количество",
    "Розничная цена",
    "Наименование",
    "Производитель",
    "Покупная цена с НДС (без скидки)",
    "Покупная цена (с НДС)",
    "Покупная цена (без НДС)",
    "Серия",
    "Срок годности",
    "ставка НДС",
    "Сумма поставки",
)

COLUMN_WIDTHS = (12, 14, 48, 22, 28, 22, 24, 12, 14, 12, 16)


def _normalize_cell(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _row_values(row: tuple[object, ...]) -> tuple[str, ...]:
    return tuple(_normalize_cell(c) for c in row)


def _is_header_row(row: tuple[object, ...]) -> bool:
    values = _row_values(row)
    if len(values) < len(IMPORT_HEADERS):
        return False
    return values[: len(IMPORT_HEADERS)] == IMPORT_HEADERS


def _read_data_rows(source: Path | BinaryIO) -> list[tuple[object, ...]]:
    wb = load_workbook(source, read_only=True, data_only=True)
    try:
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    if not rows:
        return []

    data: list[tuple[object, ...]] = []
    start = 1 if _is_header_row(rows[0]) else 0
    for row in rows[start:]:
        if not row or all(c is None or str(c).strip() == "" for c in row):
            continue
        data.append(row)
    return data


def merge_excel_sources(sources: Iterable[Path | BinaryIO]) -> bytes:
    """Bir nechta .xlsx dan bitta fayl (bytes) qaytaradi."""
    all_data: list[tuple[object, ...]] = []

    for source in sources:
        all_data.extend(_read_data_rows(source))

    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    ws.append(list(IMPORT_HEADERS))
    for row in all_data:
        ws.append(list(row))

    for idx, width in enumerate(COLUMN_WIDTHS, start=1):
        col_letter = ws.cell(row=1, column=idx).column_letter
        ws.column_dimensions[col_letter].width = width

    buffer = BytesIO()
    wb.save(buffer)
    wb.close()
    buffer.seek(0)
    return buffer.read()


def merged_filename(when: datetime | None = None) -> str:
    when = when or datetime.now()
    return when.strftime("%Y-%m-%d_%H-%M-%S_birlashtirilgan.xlsx")
