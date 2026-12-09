"""Generate realistic messy multi-supplier Excel & CSV price lists for demonstration and testing."""

from __future__ import annotations

import csv
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font


def generate_demo_inputs(input_dir: Path) -> dict[str, Path]:
    """Create 3 realistic dirty/baseline files: supplier_a_dirty.xlsx, supplier_b_dirty.csv, previous_catalog.xlsx."""
    input_dir.mkdir(parents=True, exist_ok=True)

    supplier_a_path = input_dir / "supplier_a_dirty.xlsx"
    supplier_b_path = input_dir / "supplier_b_dirty.csv"
    prev_catalog_path = input_dir / "previous_catalog.xlsx"

    # 1. Supplier A — messy Excel with merged title block in rows 1-3, mixed currencies, homoglyphs, duplicates, bad stocks
    wb_a = Workbook()
    ws_a = wb_a.active
    ws_a.title = "Прайс_Опт"
    ws_a.merge_cells("A1:H1")
    ws_a["A1"] = 'ООО "ТехноОпт Поставка" — Прайс-лист (действителен на текущую дату)'
    ws_a["A1"].font = Font(bold=True, size=12)
    ws_a["A2"] = "ИНН 7701234567 · Курсы пересчёта уточняйте у менеджера"
    ws_a.append([])  # Row 3 blank

    # Row 4: actual header
    ws_a.append(
        ["Артикул", "Наименование", "Категория", "Бренд", "Цена опт", "Валюта", "Наличие", "Телефон"]
    )
    rows_a = [
        # Cyrillic homoglyph 'АВ' instead of Latin 'AB', string price with spaces & comma
        ["АВ-1001", "  Монитор 27\" IPS 144Hz  ", "Электроника", "ViewTech", "18 490,00 ₽", "RUB", "в наличии", "89991112233"],
        # Duplicate of AB-1001 with worse price
        ["ab 1001", "Монитор 27\" IPS 144Hz", "Электроника", "ViewTech", "19 200 ₽", "RUB", "4", "+7 999 111-22-33"],
        # USD price
        ["AB-1002", "SSD NVMe 1TB PCIe 4.0", "Комплектующие", "DataCore", "$68.50", "USD", ">25", "9992223344"],
        # EUR price
        ["AB-1003", "Механическая клавиатура TKL", "Периферия", "KeyCraft", "€54,00", "EUR", "14", "8 (999) 333-44-55"],
        # Deliberate extra-zero typo anomaly (129 000 instead of 12 900)
        ["AB-1004", "Блок питания 750W 80+ Gold", "Комплектующие", "VoltMax", "129 000 ₽", "RUB", "6", "89994445566"],
        # Negative stock -> coerced to 0
        ["AB-1005", "USB-C Хаб 8-в-1 алюминий", "Аксессуары", "LinkPro", "2 150,50 руб.", "RUB", -3, "89995556677"],
        # Out of stock text
        ["AB-1006", "Веб-камера 4K автофокус", "Периферия", "OptiCam", "6 400 ₽", "RUB", "нет", "89995556677"],
        # Sharp price increase (>20% vs previous)
        ["AB-1007", "Оперативная память DDR5 32GB", "Комплектующие", "MemPeak", "11 900 ₽", "RUB", "18", "89995556677"],
        # Price drop vs previous
        ["AB-1008", "Беспроводная мышь Pro 26K", "Периферия", "KeyCraft", "3 850 ₽", "RUB", "32", "89995556677"],
        # Corrupted row with invalid price -> skipped & logged
        ["AB-BAD1", "Тестовая позиция без цены", "Аксессуары", "LinkPro", "уточняйте", "RUB", "5", ""],
        # New SKU
        ["AB-1009", "Кронштейн для монитора газлифт", "Аксессуары", "ViewTech", "3 290 ₽", "RUB", "в наличии (12)", "89991112233"],
        # Back in stock
        ["AB-1010", "Роутер Wi-Fi 6 AX3000", "Электроника", "NetWave", "5 600 ₽", "RUB", "9", "89991112233"],
    ]
    for r in rows_a:
        ws_a.append(r)
    wb_a.save(supplier_a_path)

    # 2. Supplier B — CP1251 CSV with ';' delimiter and different Russian headers
    rows_b = [
        ["Код товара", "Товар", "Группа", "Производитель", "Прайс (руб)", "Кол-во", "НДС", "Контакт"],
        ["AB-1001", "Монитор 27\" IPS 144Hz", "Электроника", "ViewTech", "17 950,00", "11", "с НДС", "+79161234567"],
        ["AB-1002", "SSD NVMe 1TB PCIe 4.0", "Комплектующие", "DataCore", "6 590,00", "19", "с НДС", "89161234567"],
        # Sane price for AB-1004 so reconciler picks Supplier B & flags Supplier A's extra-zero outlier!
        ["AB-1004", "Блок питания 750W 80+ Gold", "Комплектующие", "VoltMax", "8 950,00", "15", "с НДС", "89161234567"],
        ["AB-1005", "USB-C Хаб 8-в-1 алюминий", "Аксессуары", "LinkPro", "2 300,00", "22", "без НДС", "89161234567"],
        ["AB-1008", "Беспроводная мышь Pro 26K", "Периферия", "KeyCraft", "4 100,00", "7", "с НДС", "89161234567"],
        ["AB-1011", "Коврик для мыши XXL 900x400", "Аксессуары", "KeyCraft", "1 150,00", "40", "с НДС", "89161234567"],
        ["СВ-2001", "Наушники студийные закрытые", "Электроника", "SoundLab", "9 450,00", "8", "с НДС", "9161234567"],
    ]
    with supplier_b_path.open("w", encoding="cp1251", newline="") as f:
        writer = csv.writer(f, delimiter=";")
        writer.writerows(rows_b)

    # 3. Previous Catalog baseline (for realistic diff statuses)
    wb_prev = Workbook()
    ws_prev = wb_prev.active
    ws_prev.title = "Master_Catalog"
    ws_prev.append(["SKU", "Наименование", "Категория", "Закупка (₽)", "Остаток"])
    prev_rows = [
        ["AB-1001", "Монитор 27\" IPS 144Hz", "Электроника", 18000.0, 8],
        ["AB-1002", "SSD NVMe 1TB PCIe 4.0", "Комплектующие", 6200.0, 20],
        ["AB-1003", "Механическая клавиатура TKL", "Периферия", 5350.0, 12],
        ["AB-1004", "Блок питания 750W 80+ Gold", "Комплектующие", 8800.0, 10],
        ["AB-1005", "USB-C Хаб 8-в-1 алюминий", "Аксессуары", 2250.0, 15],
        ["AB-1006", "Веб-камера 4K автофокус", "Периферия", 6400.0, 5],
        ["AB-1007", "Оперативная память DDR5 32GB", "Комплектующие", 9500.0, 14],
        ["AB-1008", "Беспроводная мышь Pro 26K", "Периферия", 4600.0, 25],
        ["AB-1010", "Роутер Wi-Fi 6 AX3000", "Электроника", 5600.0, 0],
        ["AB-OLD9", "Устаревший кабель HDMI 1.4", "Аксессуары", 490.0, 3],
    ]
    for r in prev_rows:
        ws_prev.append(r)
    wb_prev.save(prev_catalog_path)

    return {
        "supplier_a": supplier_a_path,
        "supplier_b": supplier_b_path,
        "previous_catalog": prev_catalog_path,
    }
