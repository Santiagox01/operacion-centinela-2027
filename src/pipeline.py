"""Orquestador ejecutable de extremo a extremo para Operación Centinela (Paso 5).

Ejecuta en secuencia reproducible desde los 10 CSV fuente hasta el archivo final
`resultado_priorizacion.csv`:
  1. Auditoría de calidad y fuga temporal (`src.audit`, opcional con `--skip-audit`).
  2. ETL SQL/DuckDB + 8 controles de reconciliación (`src.etl`).
  3. Validación Out-of-Time, calibración y priorización explicable (`src.model`).
Registra tiempos por etapa y consumo máximo de memoria en `docs/pipeline_benchmark.json`.
"""

from __future__ import annotations

import argparse
import json
import os
import time
from pathlib import Path
from typing import Any

import psutil

from src.audit import run_full_audit
from src.config import DEFAULT_DATA_DIR, DOCS_DIR, OUTPUTS_DIR
from src.etl import run_etl
from src.model import run_model_validation_and_scoring


def run_pipeline(
    data_dir: Path = DEFAULT_DATA_DIR,
    output_dir: Path = OUTPUTS_DIR,
    docs_dir: Path = DOCS_DIR,
    as_of_date: str | None = None,
    skip_audit: bool = False,
) -> dict[str, Any]:
    """Ejecuta el flujo completo de punta a punta y guarda métricas de rendimiento."""
    t_start = time.perf_counter()
    output_dir.mkdir(parents=True, exist_ok=True)
    docs_dir.mkdir(parents=True, exist_ok=True)

    stages: list[dict[str, Any]] = []
    peak_rss_mb = 0.0

    def _record_rss(stage_rss: float) -> float:
        nonlocal peak_rss_mb
        current_rss = round(psutil.Process(os.getpid()).memory_info().rss / (1024 * 1024), 2)
        measured = max(stage_rss, current_rss)
        peak_rss_mb = max(peak_rss_mb, measured)
        return measured

    # Etapa 1 (opcional): Auditoría de calidad sobre fuentes crudas
    if not skip_audit:
        audit_report = run_full_audit(
            data_dir=data_dir,
            output_path=docs_dir / "audit_summary.json",
        )
        stages.append(
            {
                "stage": "1_audit",
                "elapsed_seconds": audit_report["metadata"]["elapsed_seconds"],
                "rss_mb": _record_rss(audit_report["metadata"]["process_rss_mb"]),
                "total_input_rows": audit_report["metadata"]["total_rows"],
            }
        )

    # Etapa 2: ETL SQL/DuckDB + 8 controles de reconciliación financiera
    etl_report = run_etl(
        data_dir=data_dir,
        output_dir=output_dir,
        report_path=docs_dir / "reconciliation_report.json",
    )
    stages.append(
        {
            "stage": "2_etl_sql_duckdb",
            "elapsed_seconds": etl_report["metadata"]["elapsed_seconds"],
            "rss_mb": _record_rss(etl_report["metadata"]["process_rss_mb"]),
            "abt_rows": etl_report["reconciliation"]["summary"]["abt_rows"],
            "all_reconciliation_checks_passed": etl_report["reconciliation"]["all_passed"],
        }
    )

    # Etapa 3: Validación OOT + reentrenamiento Ene–Sep + scoring cohorte cierre
    model_report = run_model_validation_and_scoring(
        abt_path=output_dir / "abt_ordenes.parquet",
        output_csv_path=output_dir / "resultado_priorizacion.csv",
        metrics_report_path=docs_dir / "model_evaluation.json",
        as_of_date=as_of_date,
    )
    stages.append(
        {
            "stage": "3_model_and_scoring",
            "elapsed_seconds": model_report["metadata"]["elapsed_seconds"],
            "rss_mb": _record_rss(model_report["metadata"]["process_rss_mb"]),
            "n_scored_orders": model_report["metadata"]["n_scored_cierre_oct_nov"],
        }
    )

    total_elapsed = round(time.perf_counter() - t_start, 3)
    oot_cmp = model_report["oot_validation"]["models_comparison"]
    benchmark: dict[str, Any] = {
        "metadata": {
            "data_dir": str(data_dir),
            "output_dir": str(output_dir),
            "docs_dir": str(docs_dir),
            "skip_audit": bool(skip_audit),
            "total_elapsed_seconds": total_elapsed,
            "peak_rss_mb": round(peak_rss_mb, 2),
        },
        "stages": stages,
        "reconciliation_passed": etl_report["reconciliation"]["all_passed"],
        "oot_summary": {
            "baseline_roc_auc": oot_cmp["baseline_riesgo_maestro"]["roc_auc"],
            "hibrido_roc_auc": oot_cmp["hibrido_final"]["roc_auc"],
            "hibrido_precision_at_10pct": oot_cmp["hibrido_final"]["precision_at_10pct"],
            "hibrido_lift_at_10pct": oot_cmp["hibrido_final"]["lift_at_10pct"],
            "alta_severity_recall_at_10pct": oot_cmp["hibrido_final"]["alta_severity_recall_at_10pct"],
        },
        "outputs": {
            "resultado_priorizacion_csv": str(output_dir / "resultado_priorizacion.csv"),
            "facturas_sin_orden_csv": str(output_dir / "facturas_sin_orden.csv"),
            "abt_ordenes_parquet": str(output_dir / "abt_ordenes.parquet"),
        },
    }

    with (docs_dir / "pipeline_benchmark.json").open("w", encoding="utf-8") as fh:
        json.dump(benchmark, fh, indent=2, ensure_ascii=False)
    return benchmark


def print_pipeline_summary(benchmark: dict[str, Any]) -> None:
    """Imprime un resumen claro del rendimiento y resultados del pipeline completo."""
    meta = benchmark["metadata"]
    oot = benchmark["oot_summary"]
    print("=== OPERACIÓN CENTINELA — PIPELINE END-TO-END (PASO 5) ===")
    print(
        f"Tiempo total: {meta['total_elapsed_seconds']}s | Pico RSS: {meta['peak_rss_mb']} MB | "
        f"Reconciliación OK: {benchmark['reconciliation_passed']}"
    )
    for st in benchmark["stages"]:
        print(f"  - {st['stage']:22s} | {st['elapsed_seconds']:>6.3f}s | RSS={st['rss_mb']} MB")
    print(
        f"OOT Ago–Sep: Baseline AUC={oot['baseline_roc_auc']:.4f} -> "
        f"Híbrido AUC={oot['hibrido_roc_auc']:.4f} | "
        f"P@10%={oot['hibrido_precision_at_10pct']:.4f} ({oot['hibrido_lift_at_10pct']}x) | "
        f"AltaR@10%={oot['alta_severity_recall_at_10pct']:.4f}"
    )
    print(f"Salida principal: {benchmark['outputs']['resultado_priorizacion_csv']}")


def main(argv: list[str] | None = None) -> int:
    """Punto de entrada CLI para correr todo el pipeline desde CSV hasta resultados."""
    parser = argparse.ArgumentParser(description="Pipeline completo — Operación Centinela")
    parser.add_argument("--data-dir", type=Path, default=DEFAULT_DATA_DIR)
    parser.add_argument("--output-dir", type=Path, default=OUTPUTS_DIR)
    parser.add_argument("--docs-dir", type=Path, default=DOCS_DIR)
    parser.add_argument("--as-of-date", type=str, default=None)
    parser.add_argument(
        "--skip-audit",
        action="store_true",
        help="Omite la auditoría exploratoria inicial (útil en corridas recurrentes de cierre).",
    )
    args = parser.parse_args(argv)
    benchmark = run_pipeline(
        data_dir=args.data_dir,
        output_dir=args.output_dir,
        docs_dir=args.docs_dir,
        as_of_date=args.as_of_date,
        skip_audit=args.skip_audit,
    )
    print_pipeline_summary(benchmark)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
