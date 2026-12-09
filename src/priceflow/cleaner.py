"""Data cleaning, normalization, currency conversion, and deduplication."""

from __future__ import annotations

import re
from typing import Any

from priceflow.models import AuditEvent, CleanedItem, DedupStrategy, PipelineConfig

# Cyrillic look-alike characters frequently typed into Latin SKUs by mistake
CYRILLIC_TO_LATIN_HOMOGLYPHS = str.maketrans(
    {
        "А": "A",
        "В": "B",
        "С": "C",
        "Е": "E",
        "К": "K",
        "М": "M",
        "Н": "H",
        "О": "O",
        "Р": "P",
        "Т": "T",
        "Х": "X",
        "У": "Y",
    }
)

_SKU_SEP_RE = re.compile(r"[\s_./]+")
_SKU_CLEAN_RE = re.compile(r"[^A-Z0-9-]+")
_MULTI_DASH_RE = re.compile(r"-{2,}")
_DIGITS_RE = re.compile(r"\d+")


def normalize_sku(raw: Any) -> tuple[str, bool]:
    """Canonicalize SKU and return (normalized_sku, homoglyph_was_fixed)."""
    if raw is None:
        return "", False
    upper = str(raw).strip().upper()
    if not upper:
        return "", False

    translated = upper.translate(CYRILLIC_TO_LATIN_HOMOGLYPHS)
    homoglyph_fixed = translated != upper

    normalized = _SKU_SEP_RE.sub("-", translated)
    normalized = _SKU_CLEAN_RE.sub("", normalized)
    normalized = _MULTI_DASH_RE.sub("-", normalized).strip("-")
    return normalized, homoglyph_fixed


def detect_currency(raw_price: str, raw_currency: Any) -> str:
    """Infer currency code from explicit column or currency symbols in price string."""
    if raw_currency is not None:
        c = str(raw_currency).strip().upper()
        if c in ("USD", "$", "US$"):
            return "USD"
        if c in ("EUR", "€", "ЕВРО"):
            return "EUR"
        if c in ("CNY", "¥", "RMB", "ЮАНЬ"):
            return "CNY"
        if c in ("RUB", "RUR", "₽", "РУБ", "РУБ."):
            return "RUB"

    text = raw_price.upper()
    if "$" in text or "USD" in text:
        return "USD"
    if "€" in text or "EUR" in text:
        return "EUR"
    if "¥" in text or "CNY" in text:
        return "CNY"
    return "RUB"


def parse_price_and_currency(
    raw_price: Any,
    raw_currency: Any,
    fx_rates: dict[str, float],
) -> tuple[float | None, float | None, str]:
    """Parse messy price strings and convert to RUB.

    Returns (price_rub, original_price, currency_code).
    """
    if raw_price is None:
        return None, None, "RUB"

    if isinstance(raw_price, (int, float)):
        val = float(raw_price)
        if val <= 0:
            return None, val, "RUB"
        currency = detect_currency("", raw_currency)
        rate = fx_rates.get(currency, 1.0)
        return round(val * rate, 2), round(val, 2), currency

    text = str(raw_price).strip()
    if not text:
        return None, None, "RUB"

    currency = detect_currency(text, raw_currency)

    # Keep digits, dots, commas, minus; strip trailing punctuation like "руб."
    cleaned = re.sub(r"[^\d.,-]", "", text).strip(".,")
    if not cleaned or cleaned in ("-", ".", ","):
        return None, None, currency

    # Handle European thousands format like "14.500,00" vs US "14,500.00" vs RU "12 450,50"
    if "," in cleaned and "." in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "," in cleaned:
        parts = cleaned.split(",")
        if len(parts) == 2 and len(parts[1]) <= 2:
            cleaned = cleaned.replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "." in cleaned:
        parts = cleaned.split(".")
        if len(parts) > 2:
            cleaned = "".join(parts)

    try:
        orig_val = float(cleaned)
    except ValueError:
        return None, None, currency

    if orig_val <= 0:
        return None, orig_val, currency

    rate = fx_rates.get(currency, 1.0)
    return round(orig_val * rate, 2), round(orig_val, 2), currency


def parse_stock(raw: Any) -> tuple[int, str | None]:
    """Normalize stock quantities; returns (stock_int, warning_message_or_none)."""
    if raw is None:
        return 0, None
    if isinstance(raw, (int, float)):
        val = int(round(raw))
        if val < 0:
            return 0, f"Отрицательный остаток ({val}) приведён к 0"
        return val, None

    text = str(raw).strip().lower()
    if not text or text in ("-", "—", "нет", "none", "no", "под заказ", "ожидается", "out"):
        return 0, None

    if "в наличии" in text or "есть" in text or text == "да":
        nums = _DIGITS_RE.findall(text)
        return (int(nums[0]) if nums else 10), None

    if text.startswith("-"):
        return 0, f"Отрицательный остаток ('{raw}') приведён к 0"

    nums = _DIGITS_RE.findall(text)
    if nums:
        return int(nums[0]), None

    return 0, f"Нераспознанный остаток ('{raw}') приведён к 0"


def normalize_phone(raw: Any) -> tuple[str, bool]:
    """Normalize Russian phone numbers to '+7 (XXX) XXX-XX-XX'. Returns (formatted, was_changed)."""
    if raw is None:
        return "", False
    original = str(raw).strip()
    if not original:
        return "", False

    digits = re.sub(r"\D", "", original)
    if len(digits) == 10 and digits.startswith("9"):
        digits = "7" + digits
    elif len(digits) == 11 and digits.startswith("8"):
        digits = "7" + digits[1:]

    if len(digits) == 11 and digits.startswith("7"):
        formatted = f"+7 ({digits[1:4]}) {digits[4:7]}-{digits[7:9]}-{digits[9:11]}"
        return formatted, formatted != original

    return original, False


def parse_vat(raw: Any) -> bool:
    """Interpret VAT flag from RU/EN text."""
    if raw is None:
        return True
    text = str(raw).strip().lower()
    if text in ("без ндс", "нет", "no", "false", "0", "0%"):
        return False
    return True


def clean_supplier_rows(
    supplier_name: str,
    col_map: dict[str, int],
    numbered_rows: list[tuple[int, list[Any]]],
    config: PipelineConfig,
    audit_log: list[AuditEvent],
) -> list[CleanedItem]:
    """Clean and normalize all rows from a single supplier source."""
    items: list[CleanedItem] = []

    def get_cell(row: list[Any], field: str) -> Any:
        idx = col_map.get(field)
        if idx is None or idx >= len(row):
            return None
        return row[idx]

    for row_num, row in numbered_rows:
        raw_sku = get_cell(row, "sku")
        sku, homoglyph_fixed = normalize_sku(raw_sku)
        if not sku:
            audit_log.append(
                AuditEvent(
                    severity="WARN",
                    code="ROW_SKIPPED",
                    source=supplier_name,
                    row_number=row_num,
                    sku="—",
                    message="Пропущена строка без валидного артикула",
                )
            )
            continue

        if homoglyph_fixed:
            audit_log.append(
                AuditEvent(
                    severity="INFO",
                    code="HOMOGLYPH_FIXED",
                    source=supplier_name,
                    row_number=row_num,
                    sku=sku,
                    message=f"Исправлена кириллица в артикуле: '{raw_sku}' → '{sku}'",
                )
            )

        raw_price = get_cell(row, "price")
        raw_curr = get_cell(row, "currency")
        price_rub, orig_price, currency = parse_price_and_currency(
            raw_price, raw_curr, config.fx_rates
        )
        if price_rub is None or orig_price is None:
            audit_log.append(
                AuditEvent(
                    severity="ERROR",
                    code="ROW_SKIPPED",
                    source=supplier_name,
                    row_number=row_num,
                    sku=sku,
                    message=f"Некорректная цена ('{raw_price}') — строка исключена",
                )
            )
            continue

        if currency != "RUB":
            rate = config.fx_rates.get(currency, 1.0)
            audit_log.append(
                AuditEvent(
                    severity="INFO",
                    code="CURRENCY_CONVERTED",
                    source=supplier_name,
                    row_number=row_num,
                    sku=sku,
                    message=f"Конвертация {orig_price:.2f} {currency} × {rate:.2f} → {price_rub:.2f} ₽",
                )
            )

        stock, stock_warn = parse_stock(get_cell(row, "stock"))
        if stock_warn:
            audit_log.append(
                AuditEvent(
                    severity="WARN",
                    code="INVALID_STOCK",
                    source=supplier_name,
                    row_number=row_num,
                    sku=sku,
                    message=stock_warn,
                )
            )

        phone, phone_changed = normalize_phone(get_cell(row, "manager_phone"))
        if phone_changed:
            audit_log.append(
                AuditEvent(
                    severity="INFO",
                    code="PHONE_NORMALIZED",
                    source=supplier_name,
                    row_number=row_num,
                    sku=sku,
                    message=f"Нормализован телефон менеджера → {phone}",
                )
            )

        raw_name = get_cell(row, "name")
        name = " ".join(str(raw_name).split()) if raw_name else f"Товар {sku}"
        raw_cat = get_cell(row, "category")
        category = " ".join(str(raw_cat).split()) if raw_cat else "Прочее"
        raw_brand = get_cell(row, "brand")
        brand = " ".join(str(raw_brand).split()) if raw_brand else "—"
        vat_included = parse_vat(get_cell(row, "vat"))

        items.append(
            CleanedItem(
                sku=sku,
                raw_sku=str(raw_sku).strip(),
                name=name,
                category=category,
                brand=brand,
                supplier=supplier_name,
                price_rub=price_rub,
                original_price=orig_price,
                original_currency=currency,
                stock=stock,
                vat_included=vat_included,
                manager_phone=phone,
                source_row=row_num,
            )
        )

    return items


def deduplicate_items(
    items: list[CleanedItem],
    strategy: DedupStrategy,
    audit_log: list[AuditEvent],
) -> list[CleanedItem]:
    """Deduplicate items within a supplier using best_price, max_stock, or latest strategy."""
    by_sku: dict[str, list[CleanedItem]] = {}
    for item in items:
        by_sku.setdefault(item.sku, []).append(item)

    result: list[CleanedItem] = []
    for sku, group in by_sku.items():
        if len(group) == 1:
            result.append(group[0])
            continue

        if strategy == "best_price":
            chosen = min(group, key=lambda x: (0 if x.stock > 0 else 1, x.price_rub))
        elif strategy == "max_stock":
            chosen = max(group, key=lambda x: (x.stock, -x.price_rub))
        else:
            chosen = group[-1]

        dropped_rows = [str(x.source_row) for x in group if x is not chosen]
        audit_log.append(
            AuditEvent(
                severity="WARN",
                code="DUPLICATE_MERGED",
                source=chosen.supplier,
                row_number=chosen.source_row,
                sku=sku,
                message=(
                    f"Объединено дублей: {len(group) - 1} (строки {', '.join(dropped_rows)}); "
                    f"выбрана строка {chosen.source_row} ({chosen.price_rub:.2f} ₽, ост. {chosen.stock})"
                ),
            )
        )
        result.append(chosen)

    return result
