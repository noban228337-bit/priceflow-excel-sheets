"""Comprehensive unit & integration tests for PriceFlow Engine."""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from priceflow.cleaner import (
    deduplicate_items,
    normalize_phone,
    normalize_sku,
    parse_price_and_currency,
    parse_stock,
)
from priceflow.cli import main as cli_main
from priceflow.demo_data import generate_demo_inputs
from priceflow.models import AuditEvent, CleanedItem, PipelineConfig, SupplierSource
from priceflow.pipeline import run_pipeline
from priceflow.reconciler import compute_retail_price
from priceflow.schema import detect_header_row, load_tabular_file, resolve_columns

# -------------------- Schema & Header Detection --------------------


def test_detect_header_row_skips_company_title_block() -> None:
    rows = [
        ["ООО ТехноОпт", None, None, None],
        ["ИНН 7701234567", None, None, None],
        [None, None, None, None],
        ["Артикул", "Наименование", "Цена опт", "Остаток"],
        ["AB-1001", "Товар 1", "1000", "5"],
    ]
    idx, col_map = detect_header_row(rows)
    assert idx == 3
    assert col_map["sku"] == 0
    assert col_map["name"] == 1
    assert col_map["price"] == 2
    assert col_map["stock"] == 3


def test_resolve_columns_supports_english_and_russian_synonyms() -> None:
    col_map = resolve_columns(["Код товара", "Товар", "Группа", "Прайс (руб)", "Кол-во", "Контакт"])
    assert set(col_map.keys()) == {"sku", "name", "category", "price", "stock", "manager_phone"}


def test_detect_header_row_raises_when_required_missing() -> None:
    with pytest.raises(ValueError, match="Could not detect required columns"):
        detect_header_row([["foo", "bar"], ["baz", "qux"]])


# -------------------- Cleaning & Normalization --------------------


@pytest.mark.parametrize(
    ("raw", "expected_sku", "expected_fixed"),
    [
        ("АВ-1001", "AB-1001", True),
        ("  ab 1001  ", "AB-1001", False),
        ("СВ_2001", "CB-2001", True),
        ("xy/99..01", "XY-99-01", False),
        ("", "", False),
    ],
)
def test_normalize_sku(raw: str, expected_sku: str, expected_fixed: bool) -> None:
    sku, fixed = normalize_sku(raw)
    assert sku == expected_sku
    assert fixed is expected_fixed


@pytest.mark.parametrize(
    ("raw_price", "raw_curr", "expected_rub", "expected_curr"),
    [
        ("12 450,50 ₽", "RUB", 12450.5, "RUB"),
        ("$100.00", None, 9250.0, "USD"),
        ("€50,00", "EUR", 5010.0, "EUR"),
        ("14.500,00 руб.", None, 14500.0, "RUB"),
        ("уточняйте", "RUB", None, "RUB"),
        (-500, "RUB", None, "RUB"),
    ],
)
def test_parse_price_and_currency(
    raw_price: object,
    raw_curr: str | None,
    expected_rub: float | None,
    expected_curr: str,
) -> None:
    rates = {"RUB": 1.0, "USD": 92.5, "EUR": 100.2}
    rub, _orig, curr = parse_price_and_currency(raw_price, raw_curr, rates)
    assert rub == expected_rub
    assert curr == expected_curr


@pytest.mark.parametrize(
    ("raw", "expected_stock", "has_warn"),
    [
        ("в наличии", 10, False),
        ("в наличии (12)", 12, False),
        (">25", 25, False),
        ("нет", 0, False),
        (-3, 0, True),
        ("-5 шт", 0, True),
        ("неизвестно", 0, True),
    ],
)
def test_parse_stock(raw: object, expected_stock: int, has_warn: bool) -> None:
    val, warn = parse_stock(raw)
    assert val == expected_stock
    assert (warn is not None) is has_warn


def test_normalize_phone_variants() -> None:
    assert normalize_phone("89991112233") == ("+7 (999) 111-22-33", True)
    assert normalize_phone("9991112233") == ("+7 (999) 111-22-33", True)
    assert normalize_phone("+7 (999) 111-22-33") == ("+7 (999) 111-22-33", False)


def test_deduplicate_items_best_price_and_max_stock() -> None:
    items = [
        CleanedItem("AB-1", "AB-1", "Item", "Cat", "Br", "SupA", 5000.0, 5000.0, "RUB", 3, True, "", 5),
        CleanedItem("AB-1", "ab 1", "Item", "Cat", "Br", "SupA", 4500.0, 4500.0, "RUB", 2, True, "", 6),
        CleanedItem("AB-1", "AB-1", "Item", "Cat", "Br", "SupA", 5200.0, 5200.0, "RUB", 20, True, "", 7),
    ]
    log_a: list[AuditEvent] = []
    res_price = deduplicate_items(items, "best_price", log_a)
    assert len(res_price) == 1
    assert res_price[0].price_rub == 4500.0
    assert any(e.code == "DUPLICATE_MERGED" for e in log_a)

    log_b: list[AuditEvent] = []
    res_stock = deduplicate_items(items, "max_stock", log_b)
    assert len(res_stock) == 1
    assert res_stock[0].stock == 20


def test_compute_retail_price_psychological_rounding() -> None:
    cfg = PipelineConfig()
    retail, markup = compute_retail_price(1000.0, "Электроника", cfg)
    assert markup == 0.28
    assert retail % 100 == 90.0
    assert retail >= 1280.0


# -------------------- End-to-End Pipeline, Excel & CLI --------------------


def test_load_cp1251_csv_and_messy_xlsx(tmp_path: Path) -> None:
    files = generate_demo_inputs(tmp_path / "in")
    hdr_a, map_a, rows_a = load_tabular_file(files["supplier_a"])
    assert hdr_a == 4
    assert "sku" in map_a and "price" in map_a
    assert len(rows_a) == 12

    hdr_b, map_b, rows_b = load_tabular_file(files["supplier_b"])
    assert hdr_b == 1
    assert "sku" in map_b and "price" in map_b
    assert len(rows_b) == 7


def test_full_pipeline_reconciliation_anomalies_and_excel_workbook(tmp_path: Path) -> None:
    files = generate_demo_inputs(tmp_path / "in")
    out_xlsx = tmp_path / "out" / "report.xlsx"
    out_json = tmp_path / "out" / "summary.json"
    out_svg = tmp_path / "out" / "preview.svg"

    master, diff, audit, summary = run_pipeline(
        sources=[
            SupplierSource("ТехноОпт", files["supplier_a"]),
            SupplierSource("МегаСклад", files["supplier_b"]),
        ],
        output_excel=out_xlsx,
        previous_catalog_path=files["previous_catalog"],
        summary_json_path=out_json,
        preview_svg_path=out_svg,
    )

    # Check reconciliation results
    master_by_sku = {r.sku: r for r in master}
    assert "AB-1001" in master_by_sku
    # Supplier B (17 950) beats Supplier A (18 490)
    assert master_by_sku["AB-1001"].best_supplier == "МегаСклад"
    assert master_by_sku["AB-1001"].cost_rub == 17950.0

    # Extra-zero outlier on AB-1004 (129 000 vs 8 950): picks МегаСклад & flags anomaly
    assert master_by_sku["AB-1004"].best_supplier == "МегаСклад"
    assert master_by_sku["AB-1004"].is_anomaly is True

    # Historical diff statuses present
    statuses = {d.status for d in diff}
    assert {"NEW", "PRICE_UP", "PRICE_DOWN", "OUT_OF_STOCK", "BACK_IN_STOCK", "REMOVED"}.issubset(
        statuses
    )

    # Audit log captures cleaning & anomalies
    codes = {e.code for e in audit}
    assert {"HOMOGLYPH_FIXED", "DUPLICATE_MERGED", "CURRENCY_CONVERTED", "PRICE_ANOMALY", "INVALID_STOCK"}.issubset(
        codes
    )

    # Verify JSON & SVG outputs
    loaded_json = json.loads(out_json.read_text(encoding="utf-8"))
    assert loaded_json["total_master_skus"] == summary.total_master_skus
    svg_text = out_svg.read_text(encoding="utf-8")
    assert svg_text.startswith("<svg") and "</svg>" in svg_text

    # Verify Excel workbook structure, live formulas, chart & conditional formatting
    wb = load_workbook(out_xlsx, data_only=False)
    try:
        assert wb.sheetnames == [
            "Dashboard",
            "Master_Catalog",
            "Price_Diff",
            "Supplier_Compare",
            "Audit_Log",
        ]

        ws_dash = wb["Dashboard"]
        assert str(ws_dash["B6"].value).startswith("=COUNTA(")
        assert str(ws_dash["B7"].value).startswith("=COUNTIF(")
        assert str(ws_dash["C16"].value).startswith("=AVERAGEIF(")
        assert len(ws_dash._charts) == 1

        ws_master = wb["Master_Catalog"]
        assert str(ws_master["G2"].value).startswith("=IF(")
        assert str(ws_master["H2"].value).startswith("=ROUND(")
        assert str(ws_master["I2"].value) == "=H2-E2"
        assert sum(len(cf.rules) for cf in ws_master.conditional_formatting) >= 4

        ws_comp = wb["Supplier_Compare"]
        assert str(ws_comp["E2"].value).startswith("=MIN(")
    finally:
        wb.close()


def test_cli_generate_demo_and_run_end_to_end(tmp_path: Path) -> None:
    in_dir = tmp_path / "demo_in"
    out_xlsx = tmp_path / "demo_out" / "PriceFlow_Report.xlsx"
    out_json = tmp_path / "demo_out" / "summary.json"

    rc1 = cli_main(["generate-demo", "--out-dir", str(in_dir)])
    assert rc1 == 0
    assert (in_dir / "supplier_a_dirty.xlsx").exists()

    rc2 = cli_main(
        [
            "run",
            "--supplier",
            f"ТехноОпт={in_dir / 'supplier_a_dirty.xlsx'}",
            "--supplier",
            f"МегаСклад={in_dir / 'supplier_b_dirty.csv'}",
            "--previous",
            str(in_dir / "previous_catalog.xlsx"),
            "--output",
            str(out_xlsx),
            "--summary-json",
            str(out_json),
        ]
    )
    assert rc2 == 0
    assert out_xlsx.exists()
    assert out_json.exists()
