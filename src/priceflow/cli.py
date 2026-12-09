"""Command-line interface for PriceFlow Engine."""

from __future__ import annotations

import argparse
from pathlib import Path

from priceflow.demo_data import generate_demo_inputs
from priceflow.models import PipelineConfig, SupplierSource
from priceflow.pipeline import run_pipeline


def _parse_supplier_arg(raw: str) -> SupplierSource:
    if "=" in raw:
        name, path_str = raw.split("=", 1)
        return SupplierSource(name=name.strip(), path=Path(path_str.strip()))
    path = Path(raw.strip())
    return SupplierSource(name=path.stem, path=path)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="priceflow",
        description="PriceFlow Engine — очистка, сверка прайс-листов и генерация отчётов Excel",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_demo = sub.add_parser("generate-demo", help="Сгенерировать тестовые «грязные» прайсы")
    p_demo.add_argument(
        "--out-dir",
        type=Path,
        default=Path("samples/input"),
        help="Каталог для входных файлов (по умолчанию: samples/input)",
    )

    p_run = sub.add_parser("run", help="Запустить конвейер очистки, сверки и сборки Excel")
    p_run.add_argument(
        "--supplier",
        action="append",
        required=True,
        help="Поставщик в формате 'Имя=путь/к/файлу.xlsx' (можно указать несколько раз)",
    )
    p_run.add_argument(
        "--previous",
        type=Path,
        default=None,
        help="Прошлый мастер-каталог для расчёта Diff и аномалий",
    )
    p_run.add_argument(
        "--output",
        type=Path,
        default=Path("samples/output/PriceFlow_Report.xlsx"),
        help="Путь к итоговому .xlsx отчёту",
    )
    p_run.add_argument(
        "--summary-json",
        type=Path,
        default=Path("samples/output/summary.json"),
        help="Путь для сохранения JSON-сводки",
    )
    p_run.add_argument(
        "--preview-svg",
        type=Path,
        default=None,
        help="Опционально: сгенерировать SVG-превью дашборда",
    )
    p_run.add_argument(
        "--dedup",
        choices=("best_price", "max_stock", "latest"),
        default="best_price",
        help="Стратегия дедупликации внутри поставщика",
    )
    p_run.add_argument(
        "--anomaly-pct",
        type=float,
        default=15.0,
        help="Порог % изменения цены для флага аномалии",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.command == "generate-demo":
        created = generate_demo_inputs(args.out_dir)
        print("Сгенерированы демонстрационные файлы:")
        for key, path in created.items():
            print(f"  - {key}: {path}")
        return 0

    if args.command == "run":
        sources = [_parse_supplier_arg(item) for item in args.supplier]
        cfg = PipelineConfig(
            dedup_strategy=args.dedup,
            anomaly_threshold_pct=args.anomaly_pct,
        )
        _master, _diff, audit, summary = run_pipeline(
            sources=sources,
            output_excel=args.output,
            previous_catalog_path=args.previous,
            config=cfg,
            summary_json_path=args.summary_json,
            preview_svg_path=args.preview_svg,
        )
        print("=== PriceFlow Engine — Итоги прогона ===")
        print(f"Входных строк обработано : {summary.total_raw_rows}")
        print(f"Уникальных SKU в каталоге: {summary.total_master_skus} (в наличии: {summary.in_stock_skus})")
        print(f"Дублей объединено        : {summary.duplicates_merged}")
        print(f"Конвертаций валют        : {summary.currencies_converted}")
        print(f"Кириллицы в SKU исправл. : {summary.homoglyphs_fixed}")
        print(f"Ценовых аномалий         : {summary.anomalies_flagged}")
        print(f"Событий в Audit_Log      : {len(audit)}")
        print(f"Средняя маржинальность   : {summary.avg_margin_pct:.1f}%")
        print(f"Отчёт сохранён           : {args.output}")
        return 0

    return 1


if __name__ == "__main__":
    raise SystemExit(main())
