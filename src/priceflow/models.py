"""Domain dataclasses for PriceFlow Engine."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Literal

Severity = Literal["INFO", "WARN", "ERROR"]
DiffStatus = Literal[
    "NEW",
    "PRICE_UP",
    "PRICE_DOWN",
    "OUT_OF_STOCK",
    "BACK_IN_STOCK",
    "REMOVED",
    "UNCHANGED",
]
DedupStrategy = Literal["best_price", "max_stock", "latest"]


@dataclass(frozen=True)
class SupplierSource:
    """Descriptor for an input supplier price list file."""

    name: str
    path: Path


@dataclass
class AuditEvent:
    """Single data-quality or anomaly event captured during ETL."""

    severity: Severity
    code: str
    source: str
    row_number: int
    sku: str
    message: str


@dataclass
class CleanedItem:
    """Normalized product quote from a single supplier."""

    sku: str
    raw_sku: str
    name: str
    category: str
    brand: str
    supplier: str
    price_rub: float
    original_price: float
    original_currency: str
    stock: int
    vat_included: bool
    manager_phone: str
    source_row: int


@dataclass
class MasterRecord:
    """Unified catalog item after multi-supplier routing, pricing, and diffing."""

    sku: str
    name: str
    category: str
    brand: str
    best_supplier: str
    cost_rub: float
    prev_cost_rub: float | None
    stock: int
    markup_pct: float
    retail_rub: float
    delta_pct: float | None
    status: DiffStatus
    is_anomaly: bool
    anomaly_reason: str
    manager_phone: str
    supplier_quotes: dict[str, float] = field(default_factory=dict)


@dataclass
class DiffEntry:
    """Historical price/availability change entry."""

    sku: str
    name: str
    category: str
    status: DiffStatus
    prev_cost_rub: float | None
    new_cost_rub: float | None
    delta_rub: float | None
    delta_pct: float | None
    best_supplier: str
    is_anomaly: bool


@dataclass
class PipelineConfig:
    """Runtime configuration for FX rates, pricing tiers, and anomaly thresholds."""

    fx_rates: dict[str, float] = field(
        default_factory=lambda: {"RUB": 1.0, "USD": 92.5, "EUR": 100.2, "CNY": 12.8}
    )
    category_markups: dict[str, float] = field(
        default_factory=lambda: {
            "Электроника": 0.28,
            "Комплектующие": 0.32,
            "Периферия": 0.38,
            "Аксессуары": 0.45,
        }
    )
    default_markup: float = 0.35
    psychological_rounding: bool = True
    dedup_strategy: DedupStrategy = "best_price"
    anomaly_threshold_pct: float = 15.0
    extra_zero_ratio: float = 2.5


@dataclass
class PipelineSummary:
    """Aggregated run metrics for CLI output, JSON export, and SVG dashboard preview."""

    total_raw_rows: int
    total_master_skus: int
    in_stock_skus: int
    out_of_stock_skus: int
    duplicates_merged: int
    currencies_converted: int
    homoglyphs_fixed: int
    anomalies_flagged: int
    new_skus: int
    price_up_skus: int
    price_down_skus: int
    removed_skus: int
    avg_margin_pct: float
    total_inventory_value_rub: float
    potential_savings_rub: float
    category_stats: dict[str, dict[str, float]] = field(default_factory=dict)
    supplier_wins: dict[str, int] = field(default_factory=dict)
