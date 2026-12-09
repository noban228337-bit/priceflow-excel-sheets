"""Multi-supplier reconciliation, pricing rules, historical diff & anomaly detection."""

from __future__ import annotations

import math
from statistics import median

from priceflow.models import (
    AuditEvent,
    CleanedItem,
    DiffEntry,
    DiffStatus,
    MasterRecord,
    PipelineConfig,
    PipelineSummary,
)


def compute_retail_price(
    cost_rub: float,
    category: str,
    config: PipelineConfig,
) -> tuple[float, float]:
    """Return (retail_rub, markup_pct) applying category tier and optional ...90 ₽ rounding."""
    markup = config.category_markups.get(category, config.default_markup)
    raw_retail = cost_rub * (1.0 + markup)
    if config.psychological_rounding and raw_retail >= 500:
        # Round up to nearest 100 and subtract 10 -> ends in 90 ₽
        rounded = math.ceil(raw_retail / 100.0) * 100.0 - 10.0
        if rounded <= cost_rub:
            rounded += 100.0
        return round(rounded, 2), markup
    return round(raw_retail, 2), markup


def reconcile_catalog(
    supplier_items: dict[str, list[CleanedItem]],
    previous_catalog: dict[str, dict[str, float | int | str]] | None,
    config: PipelineConfig,
    audit_log: list[AuditEvent],
) -> tuple[list[MasterRecord], list[DiffEntry], PipelineSummary]:
    """Merge supplier quotes, pick best supplier, detect anomalies, and compute historical diff."""
    prev_map = previous_catalog or {}
    grouped: dict[str, list[CleanedItem]] = {}
    for items in supplier_items.values():
        for item in items:
            grouped.setdefault(item.sku, []).append(item)

    master_records: list[MasterRecord] = []
    diff_entries: list[DiffEntry] = []

    for sku in sorted(grouped.keys()):
        quotes = grouped[sku]
        # Best Supplier Routing: prefer in-stock quotes with lowest RUB price
        chosen = min(quotes, key=lambda q: (0 if q.stock > 0 else 1, q.price_rub))
        total_stock = sum(q.stock for q in quotes)
        quotes_by_supplier = {q.supplier: q.price_rub for q in quotes}

        prev = prev_map.get(sku)
        prev_cost = float(prev["cost_rub"]) if prev and prev.get("cost_rub") is not None else None
        prev_stock = int(prev["stock"]) if prev and prev.get("stock") is not None else None

        delta_pct: float | None = None
        delta_rub: float | None = None
        if prev_cost and prev_cost > 0:
            delta_rub = round(chosen.price_rub - prev_cost, 2)
            delta_pct = round(((chosen.price_rub - prev_cost) / prev_cost) * 100.0, 2)

        # Classify historical status
        status: DiffStatus
        if prev is None:
            status = "NEW"
        elif total_stock == 0 and (prev_stock is None or prev_stock > 0):
            status = "OUT_OF_STOCK"
        elif total_stock > 0 and prev_stock == 0:
            status = "BACK_IN_STOCK"
        elif delta_pct is not None and delta_pct >= 0.5:
            status = "PRICE_UP"
        elif delta_pct is not None and delta_pct <= -0.5:
            status = "PRICE_DOWN"
        else:
            status = "UNCHANGED"

        # Anomaly detection:
        # 1) Sharp historical jump/drop >= anomaly_threshold_pct
        # 2) Cross-supplier "extra-zero" outlier (> extra_zero_ratio * median)
        anomaly_reasons: list[str] = []
        if delta_pct is not None and abs(delta_pct) >= config.anomaly_threshold_pct:
            sign = "+" if delta_pct > 0 else ""
            anomaly_reasons.append(f"Скачок цены {sign}{delta_pct:.1f}% (порог ±{config.anomaly_threshold_pct:.0f}%)")

        if len(quotes) >= 2:
            prices = [q.price_rub for q in quotes]
            ref_price = min(prices) if len(prices) == 2 else median(prices)
            for q in quotes:
                if ref_price > 0 and q.price_rub >= ref_price * config.extra_zero_ratio:
                    anomaly_reasons.append(
                        f"Выброс у {q.supplier}: {q.price_rub:,.0f} ₽ (в {q.price_rub / ref_price:.1f}× выше базы)"
                    )
        elif prev_cost and prev_cost > 0 and chosen.price_rub >= prev_cost * config.extra_zero_ratio:
            anomaly_reasons.append(
                f"Подозрение на лишний ноль: {chosen.price_rub:,.0f} ₽ vs {prev_cost:,.0f} ₽"
            )

        is_anomaly = len(anomaly_reasons) > 0
        anomaly_reason = "; ".join(anomaly_reasons)
        if is_anomaly:
            audit_log.append(
                AuditEvent(
                    severity="ERROR" if "лишний ноль" in anomaly_reason or "Выброс" in anomaly_reason else "WARN",
                    code="PRICE_ANOMALY",
                    source=chosen.supplier,
                    row_number=chosen.source_row,
                    sku=sku,
                    message=anomaly_reason,
                )
            )

        retail_rub, markup_pct = compute_retail_price(chosen.price_rub, chosen.category, config)

        rec = MasterRecord(
            sku=sku,
            name=chosen.name,
            category=chosen.category,
            brand=chosen.brand,
            best_supplier=chosen.supplier,
            cost_rub=chosen.price_rub,
            prev_cost_rub=prev_cost,
            stock=total_stock,
            markup_pct=markup_pct,
            retail_rub=retail_rub,
            delta_pct=delta_pct,
            status=status,
            is_anomaly=is_anomaly,
            anomaly_reason=anomaly_reason,
            manager_phone=chosen.manager_phone,
            supplier_quotes=quotes_by_supplier,
        )
        master_records.append(rec)

        if status != "UNCHANGED" or is_anomaly:
            diff_entries.append(
                DiffEntry(
                    sku=sku,
                    name=chosen.name,
                    category=chosen.category,
                    status=status,
                    prev_cost_rub=prev_cost,
                    new_cost_rub=chosen.price_rub,
                    delta_rub=delta_rub,
                    delta_pct=delta_pct,
                    best_supplier=chosen.supplier,
                    is_anomaly=is_anomaly,
                )
            )

    # Detect SKUs removed since previous catalog
    for prev_sku in sorted(set(prev_map.keys()) - set(grouped.keys())):
        prev_info = prev_map[prev_sku]
        diff_entries.append(
            DiffEntry(
                sku=prev_sku,
                name=str(prev_info.get("name", prev_sku)),
                category=str(prev_info.get("category", "Прочее")),
                status="REMOVED",
                prev_cost_rub=float(prev_info["cost_rub"]) if prev_info.get("cost_rub") else None,
                new_cost_rub=None,
                delta_rub=None,
                delta_pct=None,
                best_supplier="—",
                is_anomaly=False,
            )
        )

    # Compute summary metrics
    in_stock = sum(1 for r in master_records if r.stock > 0)
    out_of_stock = len(master_records) - in_stock
    margins = [
        ((r.retail_rub - r.cost_rub) / r.retail_rub) * 100.0
        for r in master_records
        if r.retail_rub > 0
    ]
    avg_margin = round(sum(margins) / len(margins), 2) if margins else 0.0
    total_inv_value = round(sum(r.cost_rub * r.stock for r in master_records), 2)

    potential_savings = 0.0
    for r in master_records:
        if len(r.supplier_quotes) >= 2:
            prices = list(r.supplier_quotes.values())
            # Ignore extreme extra-zero outliers from savings calculation
            med = median(prices)
            sane = [p for p in prices if p < med * config.extra_zero_ratio]
            if len(sane) >= 2:
                potential_savings += (max(sane) - min(sane)) * max(1, min(r.stock, 5))

    category_stats: dict[str, dict[str, float]] = {}
    for r in master_records:
        bucket = category_stats.setdefault(
            r.category, {"count": 0.0, "cost_sum": 0.0, "retail_sum": 0.0, "stock_sum": 0.0}
        )
        bucket["count"] += 1.0
        bucket["cost_sum"] += r.cost_rub
        bucket["retail_sum"] += r.retail_rub
        bucket["stock_sum"] += float(r.stock)

    for _cat, st in category_stats.items():
        cnt = st["count"] or 1.0
        st["avg_cost"] = round(st["cost_sum"] / cnt, 2)
        st["avg_retail"] = round(st["retail_sum"] / cnt, 2)

    supplier_wins: dict[str, int] = {}
    for r in master_records:
        supplier_wins[r.best_supplier] = supplier_wins.get(r.best_supplier, 0) + 1

    summary = PipelineSummary(
        total_raw_rows=0,  # filled by pipeline orchestrator
        total_master_skus=len(master_records),
        in_stock_skus=in_stock,
        out_of_stock_skus=out_of_stock,
        duplicates_merged=sum(1 for e in audit_log if e.code == "DUPLICATE_MERGED"),
        currencies_converted=sum(1 for e in audit_log if e.code == "CURRENCY_CONVERTED"),
        homoglyphs_fixed=sum(1 for e in audit_log if e.code == "HOMOGLYPH_FIXED"),
        anomalies_flagged=sum(1 for r in master_records if r.is_anomaly),
        new_skus=sum(1 for d in diff_entries if d.status == "NEW"),
        price_up_skus=sum(1 for d in diff_entries if d.status == "PRICE_UP"),
        price_down_skus=sum(1 for d in diff_entries if d.status == "PRICE_DOWN"),
        removed_skus=sum(1 for d in diff_entries if d.status == "REMOVED"),
        avg_margin_pct=avg_margin,
        total_inventory_value_rub=total_inv_value,
        potential_savings_rub=round(potential_savings, 2),
        category_stats=category_stats,
        supplier_wins=supplier_wins,
    )

    return master_records, diff_entries, summary
