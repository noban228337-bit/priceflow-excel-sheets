"""Flexible Excel/CSV reader with automatic header detection and synonym column mapping."""

from __future__ import annotations

import csv
import re
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

COLUMN_SYNONYMS: dict[str, tuple[str, ...]] = {
    "sku": (
        "sku",
        "артикул",
        "код",
        "код товара",
        "арт",
        "арт.",
        "article",
        "part_no",
        "vendor_code",
    ),
    "name": (
        "name",
        "наименование",
        "товар",
        "название",
        "номенклатура",
        "product",
        "title",
        "позиция",
    ),
    "category": (
        "category",
        "категория",
        "группа",
        "раздел",
        "group",
        "type",
    ),
    "brand": (
        "brand",
        "бренд",
        "производитель",
        "марка",
        "manufacturer",
    ),
    "price": (
        "price",
        "цена",
        "прайс",
        "стоимость",
        "закупка",
        "опт",
        "цена опт",
        "прайс руб",
        "цена руб",
        "cost",
        "cost_rub",
    ),
    "currency": (
        "currency",
        "валюта",
        "вал",
        "curr",
    ),
    "stock": (
        "stock",
        "остаток",
        "остатки",
        "кол-во",
        "количество",
        "наличие",
        "qty",
        "quantity",
    ),
    "vat": (
        "vat",
        "ндс",
        "с ндс",
        "tax",
    ),
    "manager_phone": (
        "phone",
        "телефон",
        "контакт",
        "менеджер",
        "manager_phone",
        "тел",
    ),
}

_PUNCT_RE = re.compile(r"[^\w\sа-яА-ЯёЁ-]+")


def _normalize_header_cell(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).strip().lower().replace("ё", "е")
    text = _PUNCT_RE.sub(" ", text)
    return " ".join(text.split())


def resolve_columns(header_row: list[Any]) -> dict[str, int]:
    """Map canonical field names to 0-based column indices using synonym matching."""
    mapping: dict[str, int] = {}
    normalized_cells = [_normalize_header_cell(cell) for cell in header_row]

    for field, synonyms in COLUMN_SYNONYMS.items():
        # Pass 1: exact normalized match
        for idx, cell in enumerate(normalized_cells):
            if not cell or idx in mapping.values():
                continue
            if cell in synonyms:
                mapping[field] = idx
                break
        if field in mapping:
            continue
        # Pass 2: token/substring match for headers like "Прайс (руб)" or "Цена с НДС"
        for idx, cell in enumerate(normalized_cells):
            if not cell or idx in mapping.values():
                continue
            if any(syn in cell for syn in synonyms if len(syn) >= 3):
                mapping[field] = idx
                break

    return mapping


def detect_header_row(rows: list[list[Any]], max_scan: int = 15) -> tuple[int, dict[str, int]]:
    """Find the most likely header row index and resolved column map."""
    best_idx = 0
    best_map: dict[str, int] = {}
    best_score = -1

    for idx, row in enumerate(rows[:max_scan]):
        col_map = resolve_columns(row)
        score = len(col_map)
        if "sku" in col_map:
            score += 2
        if "price" in col_map:
            score += 2
        if score > best_score:
            best_score = score
            best_idx = idx
            best_map = col_map

    if "sku" not in best_map or "price" not in best_map:
        raise ValueError(
            f"Could not detect required columns ('sku', 'price') in first {max_scan} rows. "
            f"Found: {list(best_map.keys())}"
        )

    return best_idx, best_map


def _read_xlsx_rows(path: Path) -> list[list[Any]]:
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb.active
        return [list(row) for row in ws.iter_rows(values_only=True)]
    finally:
        wb.close()


def _read_csv_rows(path: Path) -> list[list[Any]]:
    raw_bytes = path.read_bytes()
    text: str | None = None
    for encoding in ("utf-8-sig", "utf-8", "cp1251"):
        try:
            text = raw_bytes.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw_bytes.decode("cp1251", errors="replace")

    sample = text[:2048]
    delimiter = ";"
    if sample.count(";") >= sample.count(",") and sample.count(";") >= sample.count("\t"):
        delimiter = ";"
    elif sample.count("\t") > sample.count(","):
        delimiter = "\t"
    else:
        delimiter = ","

    reader = csv.reader(text.splitlines(), delimiter=delimiter)
    return [row for row in reader]


def load_tabular_file(path: Path) -> tuple[int, dict[str, int], list[tuple[int, list[Any]]]]:
    """Load an .xlsx or .csv file and return (header_row_1based, col_map, numbered_data_rows)."""
    suffix = path.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        rows = _read_xlsx_rows(path)
    elif suffix in (".csv", ".tsv", ".txt"):
        rows = _read_csv_rows(path)
    else:
        raise ValueError(f"Unsupported file format: {path.suffix}")

    header_idx, col_map = detect_header_row(rows)
    data_rows: list[tuple[int, list[Any]]] = []
    for offset, row in enumerate(rows[header_idx + 1 :], start=header_idx + 2):
        if any(cell is not None and str(cell).strip() != "" for cell in row):
            data_rows.append((offset, row))

    return header_idx + 1, col_map, data_rows
