"""High-level ETL pipeline orchestrator and data-driven SVG dashboard preview generator."""

from __future__ import annotations

import json
from dataclasses import asdict
from pathlib import Path
from typing import Any

from priceflow.cleaner import clean_supplier_rows, deduplicate_items, normalize_sku
from priceflow.excel_builder import build_excel_report
from priceflow.models import (
    AuditEvent,
    CleanedItem,
    DiffEntry,
    MasterRecord,
    PipelineConfig,
    PipelineSummary,
    SupplierSource,
)
from priceflow.reconciler import reconcile_catalog
from priceflow.schema import load_tabular_file


def _load_previous_catalog(path: Path) -> dict[str, dict[str, Any]]:
    _hdr, col_map, rows = load_tabular_file(path)
    prev: dict[str, dict[str, Any]] = {}
    for _row_num, row in rows:
        sku_idx = col_map.get("sku")
        price_idx = col_map.get("price")
        if sku_idx is None or price_idx is None:
            continue
        sku, _ = normalize_sku(row[sku_idx] if sku_idx < len(row) else None)
        if not sku:
            continue
        raw_cost = row[price_idx] if price_idx < len(row) else None
        try:
            cost_val = float(str(raw_cost).replace(" ", "").replace(",", "."))
        except (TypeError, ValueError):
            continue
        stock_idx = col_map.get("stock")
        raw_stock = row[stock_idx] if stock_idx is not None and stock_idx < len(row) else None
        try:
            stock_val = int(float(raw_stock)) if raw_stock is not None else 0
        except (TypeError, ValueError):
            stock_val = 0
        name_idx = col_map.get("name")
        cat_idx = col_map.get("category")
        prev[sku] = {
            "cost_rub": cost_val,
            "stock": stock_val,
            "name": str(row[name_idx]) if name_idx is not None and name_idx < len(row) else sku,
            "category": str(row[cat_idx]) if cat_idx is not None and cat_idx < len(row) else "Прочее",
        }
    return prev


def render_dashboard_preview_svg(summary: PipelineSummary) -> str:
    """Render a crisp, strict financial SVG preview from real run metrics."""
    cats = sorted(summary.category_stats.items(), key=lambda kv: kv[1]["avg_retail"], reverse=True)[:4]
    max_val = max((st["avg_retail"] for _, st in cats), default=1.0) or 1.0

    bars_svg: list[str] = []
    for idx, (cat, st) in enumerate(cats):
        y = 210 + idx * 46
        cost_w = int((st["avg_cost"] / max_val) * 320)
        retail_w = int((st["avg_retail"] / max_val) * 320)
        bars_svg.append(
            f'<text x="40" y="{y + 14}" fill="#18181b" font-size="12" font-weight="600">{cat}</text>'
            f'<rect x="176" y="{y}" width="{cost_w}" height="11" rx="2" fill="#14532d"/>'
            f'<rect x="176" y="{y + 14}" width="{retail_w}" height="11" rx="2" fill="#4ade80"/>'
            f'<text x="{184 + max(cost_w, retail_w)}" y="{y + 18}" fill="#52525b" '
            f'font-family="Consolas, monospace" font-size="11">'
            f'{st["avg_cost"]:,.0f} → {st["avg_retail"]:,.0f} ₽</text>'
        )

    sup_rows: list[str] = []
    total_wins = sum(summary.supplier_wins.values()) or 1
    for idx, (sup, wins) in enumerate(sorted(summary.supplier_wins.items())):
        y = 224 + idx * 44
        pct = round((wins / total_wins) * 100)
        bar_w = int((wins / total_wins) * 210)
        sup_rows.append(
            f'<text x="720" y="{y}" fill="#18181b" font-size="12" font-weight="600">{sup}</text>'
            f'<text x="930" y="{y}" text-anchor="end" fill="#14532d" font-family="Consolas, monospace" '
            f'font-size="12" font-weight="700">{wins} SKU ({pct}%)</text>'
            f'<rect x="720" y="{y + 8}" width="210" height="8" rx="2" fill="#e4ebe6"/>'
            f'<rect x="720" y="{y + 8}" width="{bar_w}" height="8" rx="2" fill="#166534"/>'
        )

    inv_fmt = f"{summary.total_inventory_value_rub:,.0f}".replace(",", " ")
    sav_fmt = f"{summary.potential_savings_rub:,.0f}".replace(",", " ")

    return f"""<svg xmlns="http://www.w3.org/2000/svg" width="980" height="430" viewBox="0 0 980 430" role="img" aria-label="PriceFlow Dashboard Preview">
  <rect width="980" height="430" rx="6" fill="#f5f7f5"/>
  <rect x="0.5" y="0.5" width="979" height="429" rx="6" fill="none" stroke="#d4dcd6"/>

  <!-- Header bar -->
  <path d="M 6 0.5 H 974 A 5.5 5.5 0 0 1 979.5 6 V 44 H 0.5 V 6 A 5.5 5.5 0 0 1 6 0.5 Z" fill="#14532d"/>
  <g font-family="'Segoe UI', Arial, sans-serif">
    <text x="24" y="28" fill="#ffffff" font-size="14" font-weight="700">PriceFlow_Report.xlsx — Dashboard (реальные метрики прогона)</text>
    <text x="956" y="27" text-anchor="end" fill="#bbf7d0" font-family="Consolas, monospace" font-size="11">5 ЛИСТОВ · LIVE FORMULAS · BARCHART</text>

    <!-- 4 KPI Cards -->
    <g transform="translate(24, 64)">
      <rect x="0" y="0" width="222" height="86" rx="4" fill="#ffffff" stroke="#d4dcd6"/>
      <text x="16" y="24" fill="#71717a" font-family="Consolas, monospace" font-size="10.5" font-weight="600">МАСТЕР-КАТАЛОГ</text>
      <text x="16" y="54" fill="#18181b" font-family="Consolas, monospace" font-size="24" font-weight="700">{summary.total_master_skus} SKU</text>
      <text x="16" y="74" fill="#166534" font-size="11.5">В наличии: {summary.in_stock_skus} · OOS: {summary.out_of_stock_skus}</text>

      <rect x="236" y="0" width="222" height="86" rx="4" fill="#ffffff" stroke="#d4dcd6"/>
      <text x="252" y="24" fill="#71717a" font-family="Consolas, monospace" font-size="10.5" font-weight="600">ОЧИСТКА И АНОМАЛИИ</text>
      <text x="252" y="54" fill="#b45309" font-family="Consolas, monospace" font-size="24" font-weight="700">{summary.anomalies_flagged} алерта</text>
      <text x="252" y="74" fill="#52525b" font-size="11.5">Дублей: {summary.duplicates_merged} · Валют: {summary.currencies_converted} · SKU: {summary.homoglyphs_fixed}</text>

      <rect x="472" y="0" width="222" height="86" rx="4" fill="#ffffff" stroke="#d4dcd6"/>
      <text x="488" y="24" fill="#71717a" font-family="Consolas, monospace" font-size="10.5" font-weight="600">СРЕДНЯЯ МАРЖА</text>
      <text x="488" y="54" fill="#14532d" font-family="Consolas, monospace" font-size="24" font-weight="700">{summary.avg_margin_pct:.1f}%</text>
      <text x="488" y="74" fill="#52525b" font-size="11.5">Округление ...90 ₽ по категориям</text>

      <rect x="708" y="0" width="224" height="86" rx="4" fill="#ffffff" stroke="#d4dcd6"/>
      <text x="724" y="24" fill="#71717a" font-family="Consolas, monospace" font-size="10.5" font-weight="600">ОБЪЁМ СКЛАДА / ЭКОНОМИЯ</text>
      <text x="724" y="54" fill="#18181b" font-family="Consolas, monospace" font-size="19" font-weight="700">{inv_fmt} ₽</text>
      <text x="724" y="74" fill="#166534" font-size="11.5">Выгода выбора поставщика: ~{sav_fmt} ₽</text>
    </g>

    <!-- Left Chart Card -->
    <rect x="24" y="168" width="660" height="238" rx="4" fill="#ffffff" stroke="#d4dcd6"/>
    <text x="40" y="192" fill="#14532d" font-family="Consolas, monospace" font-size="11.5" font-weight="700">СРЕДНЯЯ ЗАКУПКА (■) VS РОЗНИЦА (■) ПО КАТЕГОРИЯМ</text>
    {''.join(bars_svg)}

    <!-- Right Supplier Card -->
    <rect x="700" y="168" width="256" height="238" rx="4" fill="#ffffff" stroke="#d4dcd6"/>
    <text x="720" y="192" fill="#14532d" font-family="Consolas, monospace" font-size="11.5" font-weight="700">BEST SUPPLIER ROUTING</text>
    {''.join(sup_rows)}
    <text x="720" y="348" fill="#71717a" font-family="Consolas, monospace" font-size="10.5" font-weight="600">DIFF К ПРОШЛОМУ ДНЮ</text>
    <text x="720" y="368" fill="#18181b" font-size="12">Новых: +{summary.new_skus} · Выбыло: {summary.removed_skus}</text>
    <text x="720" y="388" fill="#18181b" font-size="12">Рост цен: {summary.price_up_skus} · Снижение: {summary.price_down_skus}</text>
  </g>
</svg>
"""


def run_pipeline(
    sources: list[SupplierSource],
    output_excel: Path,
    previous_catalog_path: Path | None = None,
    config: PipelineConfig | None = None,
    summary_json_path: Path | None = None,
    preview_svg_path: Path | None = None,
) -> tuple[list[MasterRecord], list[DiffEntry], list[AuditEvent], PipelineSummary]:
    """Execute full multi-supplier cleaning, reconciliation, and Excel report generation."""
    cfg = config or PipelineConfig()
    audit_log: list[AuditEvent] = []
    supplier_items: dict[str, list[CleanedItem]] = {}
    total_raw_rows = 0

    for src in sources:
        _hdr_row, col_map, rows = load_tabular_file(src.path)
        total_raw_rows += len(rows)
        cleaned = clean_supplier_rows(src.name, col_map, rows, cfg, audit_log)
        deduped = deduplicate_items(cleaned, cfg.dedup_strategy, audit_log)
        supplier_items[src.name] = deduped

    prev_catalog = (
        _load_previous_catalog(previous_catalog_path)
        if previous_catalog_path and previous_catalog_path.exists()
        else None
    )

    master_records, diff_entries, summary = reconcile_catalog(
        supplier_items, prev_catalog, cfg, audit_log
    )
    summary.total_raw_rows = total_raw_rows

    supplier_names = [s.name for s in sources]
    build_excel_report(
        output_path=output_excel,
        master_records=master_records,
        diff_entries=diff_entries,
        audit_log=audit_log,
        supplier_names=supplier_names,
        summary=summary,
    )

    if summary_json_path:
        summary_json_path.parent.mkdir(parents=True, exist_ok=True)
        summary_json_path.write_text(
            json.dumps(asdict(summary), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    if preview_svg_path:
        preview_svg_path.parent.mkdir(parents=True, exist_ok=True)
        preview_svg_path.write_text(render_dashboard_preview_svg(summary), encoding="utf-8")

    return master_records, diff_entries, audit_log, summary
