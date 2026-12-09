"""Multi-sheet executive Excel report builder using openpyxl with live formulas and charts."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from priceflow.models import AuditEvent, DiffEntry, MasterRecord, PipelineSummary

# Cohesive forest-green financial spreadsheet palette
DARK_GREEN = "14532D"
MID_GREEN = "166534"
SOFT_GREEN = "DCFCE7"
ZEBRA_FILL = "F8FAF8"
BORDER_COLOR = "D4DCD6"
SOFT_RED = "FEE2E2"
SOFT_AMBER = "FEF3C7"
INK = "18181B"
MUTED = "52525B"

THIN_SIDE = Side(style="thin", color=BORDER_COLOR)
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
HEADER_FILL = PatternFill(start_color=DARK_GREEN, end_color=DARK_GREEN, fill_type="solid")
SUBHEADER_FILL = PatternFill(start_color=MID_GREEN, end_color=MID_GREEN, fill_type="solid")
ZEBRA_PATTERN = PatternFill(start_color=ZEBRA_FILL, end_color=ZEBRA_FILL, fill_type="solid")
RED_FILL = PatternFill(start_color=SOFT_RED, end_color=SOFT_RED, fill_type="solid")
GREEN_FILL = PatternFill(start_color=SOFT_GREEN, end_color=SOFT_GREEN, fill_type="solid")
AMBER_FILL = PatternFill(start_color=SOFT_AMBER, end_color=SOFT_AMBER, fill_type="solid")

BODY_FONT = Font(name="Calibri", size=10, color=INK)
BOLD_FONT = Font(name="Calibri", size=10, bold=True, color=INK)
TITLE_FONT = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
SECTION_FONT = Font(name="Calibri", size=11, bold=True, color=DARK_GREEN)

FMT_RUB = '#,##0 "₽"'
FMT_PCT = "0.0%"
FMT_INT = "#,##0"


def _style_header_row(ws, row_idx: int, col_count: int) -> None:
    ws.row_dimensions[row_idx].height = 26
    for col in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=col)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER


def _autofit_columns(ws, min_width: int = 11, max_width: int = 44) -> None:
    for col_cells in ws.columns:
        col_idx = col_cells[0].column
        col_letter = get_column_letter(col_idx)
        max_len = min_width
        for cell in col_cells:
            val = cell.value
            if val is None:
                continue
            text = str(val)
            if text.startswith("="):
                max_len = max(max_len, 14)
            else:
                max_len = max(max_len, min(max_width, len(text) + 4))
        ws.column_dimensions[col_letter].width = max_len


def build_excel_report(
    output_path: Path,
    master_records: list[MasterRecord],
    diff_entries: list[DiffEntry],
    audit_log: list[AuditEvent],
    supplier_names: list[str],
    summary: PipelineSummary,
) -> Path:
    """Create a 5-sheet formatted Excel workbook with live formulas, charts & conditional rules."""
    wb = Workbook()
    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    ws_master = wb.create_sheet("Master_Catalog")
    ws_diff = wb.create_sheet("Price_Diff")
    ws_compare = wb.create_sheet("Supplier_Compare")
    ws_audit = wb.create_sheet("Audit_Log")

    # ------------------------------------------------------------------
    # Sheet 2: Master_Catalog (with live Excel formulas + CF)
    # ------------------------------------------------------------------
    master_headers = [
        "SKU",
        "Наименование",
        "Категория",
        "Бренд",
        "Закупка (₽)",
        "Прошлая цена (₽)",
        "Дельта %",
        "Розница (₽)",
        "Маржа (₽)",
        "Маржа %",
        "Остаток",
        "Лучший поставщик",
        "Статус",
        "Аномалия",
        "Телефон менеджера",
    ]
    ws_master.append(master_headers)
    _style_header_row(ws_master, 1, len(master_headers))
    ws_master.freeze_panes = "A2"

    for idx, rec in enumerate(master_records, start=2):
        # Live Excel formulas for Delta %, Retail, Margin RUB, Margin %
        delta_formula = f'=IF(F{idx}>0,(E{idx}-F{idx})/F{idx},0)'
        retail_formula = f'=ROUND(E{idx}*(1+{rec.markup_pct:.2f})/100,0)*100-10'
        margin_rub_formula = f"=H{idx}-E{idx}"
        margin_pct_formula = f"=IF(H{idx}>0,(H{idx}-E{idx})/H{idx},0)"

        row_values = [
            rec.sku,
            rec.name,
            rec.category,
            rec.brand,
            rec.cost_rub,
            rec.prev_cost_rub if rec.prev_cost_rub is not None else 0.0,
            delta_formula,
            retail_formula,
            margin_rub_formula,
            margin_pct_formula,
            rec.stock,
            rec.best_supplier,
            rec.status,
            "ДА" if rec.is_anomaly else "—",
            rec.manager_phone or "—",
        ]
        ws_master.append(row_values)

        is_even = idx % 2 == 0
        for col in range(1, len(master_headers) + 1):
            cell = ws_master.cell(row=idx, column=col)
            cell.font = BOLD_FONT if col == 1 else BODY_FONT
            cell.border = CELL_BORDER
            if is_even:
                cell.fill = ZEBRA_PATTERN
            if col in (5, 6, 8, 9):
                cell.number_format = FMT_RUB
            elif col in (7, 10):
                cell.number_format = FMT_PCT
            elif col == 11:
                cell.number_format = FMT_INT
            if col in (1, 11, 13, 14):
                cell.alignment = Alignment(horizontal="center", vertical="center")

    last_master_row = max(2, len(master_records) + 1)
    ws_master.auto_filter.ref = f"A1:O{last_master_row}"

    # Conditional formatting on Master_Catalog
    ws_master.conditional_formatting.add(
        f"G2:G{last_master_row}",
        CellIsRule(operator="greaterThanOrEqual", formula=["0.15"], fill=RED_FILL),
    )
    ws_master.conditional_formatting.add(
        f"G2:G{last_master_row}",
        CellIsRule(operator="lessThanOrEqual", formula=["-0.05"], fill=GREEN_FILL),
    )
    ws_master.conditional_formatting.add(
        f"K2:K{last_master_row}",
        CellIsRule(operator="equal", formula=["0"], fill=AMBER_FILL),
    )
    ws_master.conditional_formatting.add(
        f"N2:N{last_master_row}",
        CellIsRule(operator="equal", formula=['"ДА"'], fill=RED_FILL),
    )
    _autofit_columns(ws_master)

    # ------------------------------------------------------------------
    # Sheet 3: Price_Diff
    # ------------------------------------------------------------------
    diff_headers = [
        "SKU",
        "Наименование",
        "Категория",
        "Статус",
        "Было (₽)",
        "Стало (₽)",
        "Изм. (₽)",
        "Изм. (%)",
        "Поставщик",
        "Аномалия",
    ]
    ws_diff.append(diff_headers)
    _style_header_row(ws_diff, 1, len(diff_headers))
    ws_diff.freeze_panes = "A2"

    for idx, d in enumerate(diff_entries, start=2):
        ws_diff.append(
            [
                d.sku,
                d.name,
                d.category,
                d.status,
                d.prev_cost_rub if d.prev_cost_rub is not None else "",
                d.new_cost_rub if d.new_cost_rub is not None else "",
                d.delta_rub if d.delta_rub is not None else "",
                (d.delta_pct / 100.0) if d.delta_pct is not None else "",
                d.best_supplier,
                "ДА" if d.is_anomaly else "—",
            ]
        )
        for col in range(1, len(diff_headers) + 1):
            c = ws_diff.cell(row=idx, column=col)
            c.font = BODY_FONT
            c.border = CELL_BORDER
            if d.is_anomaly or d.status == "PRICE_UP":
                c.fill = RED_FILL if d.is_anomaly else AMBER_FILL
            elif d.status in ("PRICE_DOWN", "NEW", "BACK_IN_STOCK"):
                c.fill = GREEN_FILL
            if col in (5, 6, 7) and isinstance(c.value, (int, float)):
                c.number_format = FMT_RUB
            elif col == 8 and isinstance(c.value, (int, float)):
                c.number_format = FMT_PCT

    ws_diff.auto_filter.ref = f"A1:J{max(2, len(diff_entries) + 1)}"
    _autofit_columns(ws_diff)

    # ------------------------------------------------------------------
    # Sheet 4: Supplier_Compare (cross-supplier matrix with =MIN & savings)
    # ------------------------------------------------------------------
    comp_headers = ["SKU", "Наименование", *supplier_names, "Мин. цена (₽)", "Экономия (₽)", "Выбран"]
    ws_compare.append(comp_headers)
    _style_header_row(ws_compare, 1, len(comp_headers))
    ws_compare.freeze_panes = "A2"

    first_sup_col = 3
    last_sup_col = 2 + len(supplier_names)
    first_sup_letter = get_column_letter(first_sup_col)
    last_sup_letter = get_column_letter(last_sup_col)

    for idx, rec in enumerate(master_records, start=2):
        sup_values = [rec.supplier_quotes.get(s, "") for s in supplier_names]
        min_formula = f"=MIN({first_sup_letter}{idx}:{last_sup_letter}{idx})"
        savings_formula = (
            f"=IF(COUNT({first_sup_letter}{idx}:{last_sup_letter}{idx})>1,"
            f"MAX({first_sup_letter}{idx}:{last_sup_letter}{idx})-MIN({first_sup_letter}{idx}:{last_sup_letter}{idx}),0)"
        )
        ws_compare.append([rec.sku, rec.name, *sup_values, min_formula, savings_formula, rec.best_supplier])
        for col in range(1, len(comp_headers) + 1):
            c = ws_compare.cell(row=idx, column=col)
            c.font = BOLD_FONT if col in (1, last_sup_col + 1) else BODY_FONT
            c.border = CELL_BORDER
            if col >= first_sup_col and col <= last_sup_col + 2:
                c.number_format = FMT_RUB
            if idx % 2 == 0:
                c.fill = ZEBRA_PATTERN

    ws_compare.auto_filter.ref = f"A1:{get_column_letter(len(comp_headers))}{last_master_row}"
    _autofit_columns(ws_compare)

    # ------------------------------------------------------------------
    # Sheet 5: Audit_Log
    # ------------------------------------------------------------------
    audit_headers = ["Уровень", "Код события", "Источник", "Строка", "SKU", "Описание"]
    ws_audit.append(audit_headers)
    _style_header_row(ws_audit, 1, len(audit_headers))
    ws_audit.freeze_panes = "A2"

    for idx, ev in enumerate(audit_log, start=2):
        ws_audit.append([ev.severity, ev.code, ev.source, ev.row_number, ev.sku, ev.message])
        for col in range(1, len(audit_headers) + 1):
            c = ws_audit.cell(row=idx, column=col)
            c.font = BODY_FONT
            c.border = CELL_BORDER
            if ev.severity == "ERROR":
                c.fill = RED_FILL
            elif ev.severity == "WARN":
                c.fill = AMBER_FILL

    ws_audit.auto_filter.ref = f"A1:F{max(2, len(audit_log) + 1)}"
    _autofit_columns(ws_audit, max_width=64)

    # ------------------------------------------------------------------
    # Sheet 1: Dashboard (Live Excel Formulas + BarChart)
    # ------------------------------------------------------------------
    ws_dash.views.sheetView[0].showGridLines = True
    ws_dash.merge_cells("A1:G2")
    title_cell = ws_dash["A1"]
    title_cell.value = "PriceFlow Engine — Сводный отчёт по прайс-листам и остаткам"
    title_cell.font = TITLE_FONT
    title_cell.fill = HEADER_FILL
    title_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[1].height = 24
    ws_dash.row_dimensions[2].height = 22

    ws_dash["A4"] = "КЛЮЧЕВЫЕ ПОКАЗАТЕЛИ (ЖИВЫЕ ФОРМУЛЫ)"
    ws_dash["A4"].font = SECTION_FONT

    kpi_headers = ["Показатель", "Значение", "Источник / Формула"]
    for col_i, h in enumerate(kpi_headers, start=1):
        c = ws_dash.cell(row=5, column=col_i, value=h)
        c.font = HEADER_FONT
        c.fill = SUBHEADER_FILL
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = CELL_BORDER

    kpis = [
        ("Всего SKU в мастер-каталоге", f"=COUNTA(Master_Catalog!A2:A{last_master_row})", FMT_INT, "Master_Catalog"),
        ("Товаров в наличии (> 0)", f'=COUNTIF(Master_Catalog!K2:K{last_master_row},">0")', FMT_INT, "Master_Catalog"),
        ("Нет в наличии (Out of Stock)", f"=COUNTIF(Master_Catalog!K2:K{last_master_row},0)", FMT_INT, "Master_Catalog"),
        ("Выявлено ценовых аномалий", f'=COUNTIF(Master_Catalog!N2:N{last_master_row},"ДА")', FMT_INT, "Anomaly Detector"),
        ("Средняя маржинальность (%)", f"=AVERAGE(Master_Catalog!J2:J{last_master_row})", FMT_PCT, "Master_Catalog"),
        ("Суммарный объём остатков (₽)", f"=SUMPRODUCT(Master_Catalog!E2:E{last_master_row},Master_Catalog!K2:K{last_master_row})", FMT_RUB, "Закупка × Остаток"),
        ("Объединено дублей / исправлено SKU", summary.duplicates_merged + summary.homoglyphs_fixed, FMT_INT, "Audit_Log"),
    ]
    for offset, (label, formula_val, num_fmt, src_note) in enumerate(kpis, start=6):
        c1 = ws_dash.cell(row=offset, column=1, value=label)
        c2 = ws_dash.cell(row=offset, column=2, value=formula_val)
        c3 = ws_dash.cell(row=offset, column=3, value=src_note)
        c1.font = BODY_FONT
        c2.font = BOLD_FONT
        c2.number_format = num_fmt
        c3.font = Font(name="Calibri", size=9, color=MUTED)
        for c in (c1, c2, c3):
            c.border = CELL_BORDER
            if offset % 2 == 0:
                c.fill = ZEBRA_PATTERN

    # Category Summary Table using live COUNTIF / AVERAGEIF / SUMIF
    cat_start_row = 15
    ws_dash.cell(row=cat_start_row - 1, column=1, value="АНАЛИТИКА ПО КАТЕГОРИЯМ (LIVE SUMIF / AVERAGEIF)").font = SECTION_FONT
    cat_headers = ["Категория", "SKU", "Ср. закупка (₽)", "Ср. розница (₽)", "Остаток (шт.)"]
    for col_i, h in enumerate(cat_headers, start=1):
        c = ws_dash.cell(row=cat_start_row, column=col_i, value=h)
        c.font = HEADER_FONT
        c.fill = SUBHEADER_FILL
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = CELL_BORDER

    categories = sorted(summary.category_stats.keys())
    for offset, cat in enumerate(categories, start=cat_start_row + 1):
        ws_dash.cell(row=offset, column=1, value=cat).font = BOLD_FONT
        ws_dash.cell(row=offset, column=2, value=f'=COUNTIF(Master_Catalog!$C$2:$C${last_master_row},A{offset})').number_format = FMT_INT
        ws_dash.cell(row=offset, column=3, value=f'=AVERAGEIF(Master_Catalog!$C$2:$C${last_master_row},A{offset},Master_Catalog!$E$2:$E${last_master_row})').number_format = FMT_RUB
        ws_dash.cell(row=offset, column=4, value=f'=AVERAGEIF(Master_Catalog!$C$2:$C${last_master_row},A{offset},Master_Catalog!$H$2:$H${last_master_row})').number_format = FMT_RUB
        ws_dash.cell(row=offset, column=5, value=f'=SUMIF(Master_Catalog!$C$2:$C${last_master_row},A{offset},Master_Catalog!$K$2:$K${last_master_row})').number_format = FMT_INT
        for col_i in range(1, 6):
            cell = ws_dash.cell(row=offset, column=col_i)
            cell.border = CELL_BORDER
            if col_i > 1:
                cell.font = BODY_FONT

    cat_end_row = cat_start_row + len(categories)

    # Native Excel BarChart comparing Avg Cost vs Avg Retail per Category
    if categories:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "Средняя закупка vs розница по категориям (₽)"
        chart.y_axis.title = "Рубли (₽)"
        chart.x_axis.title = "Категория"
        data_ref = Reference(ws_dash, min_col=3, max_col=4, min_row=cat_start_row, max_row=cat_end_row)
        cats_ref = Reference(ws_dash, min_col=1, min_row=cat_start_row + 1, max_row=cat_end_row)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.width = 16
        chart.height = 10
        ws_dash.add_chart(chart, "E4")

    _autofit_columns(ws_dash)
    ws_dash.column_dimensions["A"].width = 34
    ws_dash.column_dimensions["B"].width = 18
    ws_dash.column_dimensions["C"].width = 20

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path
