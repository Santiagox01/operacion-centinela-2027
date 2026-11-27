"""Flujo ETL en Python + DuckDB para construir la tabla analítica de órdenes (Paso 3).

Materializa las 10 fuentes CSV como tablas temporales en texto, ejecuta los scripts
SQL modulares (`sql/build_analytical_table.sql` y `sql/build_orphan_invoices.sql`),
ejecuta 8 controles estrictos de reconciliación financiera y anti-leakage, y
exporta `abt_ordenes.parquet` junto a `facturas_sin_orden.csv`.
"""

from __future__ import annotations

import argparse
import json
import os
import time
from decimal import Decimal
from pathlib import Path
from typing import Any

import duckdb
import psutil

from src.config import (
    DEFAULT_DATA_DIR,
    DOCS_DIR,
    EXPECTED_TABLES,
    FORBIDDEN_ABT_COLUMNS,
    OUTPUTS_DIR,
    RECONCILIATION_TOLERANCE,
    SQL_DIR,
)


def load_raw_temp_tables(
    con: duckdb.DuckDBPyConnection, data_dir: Path = DEFAULT_DATA_DIR
) -> dict[str, int]:
    """Carga los 10 CSV como `TEMP TABLE raw_<tabla>` en texto para evitar fallos de casteo."""
    if not data_dir.exists():
        raise FileNotFoundError(f"No se encontró el directorio de datos: {data_dir}")

    row_counts: dict[str, int] = {}
    for table in EXPECTED_TABLES:
        csv_path = data_dir / f"{table}.csv"
        if not csv_path.exists():
            raise FileNotFoundError(f"Falta el archivo fuente esperado: {csv_path}")

        escaped_path = str(csv_path.resolve()).replace("'", "''")
        con.execute(
            f"CREATE OR REPLACE TEMP TABLE raw_{table} AS "
            f"SELECT * FROM read_csv('{escaped_path}', all_varchar=true, header=true)"
        )
        row_counts[table] = int(con.execute(f"SELECT COUNT(*) FROM raw_{table}").fetchone()[0])
    return row_counts


def build_analytical_tables(
    con: duckdb.DuckDBPyConnection, sql_dir: Path = SQL_DIR
) -> None:
    """Ejecuta los scripts SQL que construyen `abt_ordenes` y `facturas_sin_orden`."""
    for filename in ("build_analytical_table.sql", "build_orphan_invoices.sql"):
        sql_path = sql_dir / filename
        if not sql_path.exists():
            raise FileNotFoundError(f"No se encontró el script SQL requerido: {sql_path}")
        con.execute(sql_path.read_text(encoding="utf-8"))


def _make_check(
    name: str,
    expected: float | int | list[str],
    actual: float | int | list[str],
    passed: bool,
    diff_override: float | None = None,
) -> dict[str, Any]:
    """Construye un diccionario uniforme para registrar cada control de validación."""
    diff: float | None = diff_override
    if diff is None and isinstance(expected, (int, float)) and isinstance(actual, (int, float)):
        diff = round(abs(float(actual) - float(expected)), 6)
    return {
        "name": name,
        "expected": expected,
        "actual": actual,
        "diff": diff,
        "passed": bool(passed),
    }


def validate_reconciliation(con: duckdb.DuckDBPyConnection) -> dict[str, Any]:
    """Ejecuta 8 controles de granularidad, reconciliación financiera y anti-leakage."""
    checks: list[dict[str, Any]] = []

    # 1. Unicidad de granularidad a nivel id_orden
    raw_ord_cnt = int(con.execute("SELECT COUNT(*) FROM raw_ordenes_compra").fetchone()[0])
    abt_cnt, abt_distinct = con.execute(
        "SELECT COUNT(*), COUNT(DISTINCT id_orden) FROM abt_ordenes"
    ).fetchone()
    checks.append(
        _make_check(
            "order_grain_unique",
            raw_ord_cnt,
            int(abt_cnt),
            int(abt_cnt) == int(abt_distinct) == raw_ord_cnt,
        )
    )

    # 2. Integridad de cohortes y etiquetas objetivo
    n_hist, n_cierre, hist_nulls, cierre_non_nulls = con.execute(
        """
        SELECT
            COUNT(*) FILTER (WHERE cohorte = 'HISTORICO_ENE_SEP'),
            COUNT(*) FILTER (WHERE cohorte = 'CIERRE_OCT_NOV'),
            COUNT(*) FILTER (WHERE cohorte = 'HISTORICO_ENE_SEP' AND target_tuvo_incidencia IS NULL),
            COUNT(*) FILTER (WHERE cohorte = 'CIERRE_OCT_NOV' AND target_tuvo_incidencia IS NOT NULL)
        FROM abt_ordenes
        """
    ).fetchone()
    checks.append(
        _make_check(
            "cohort_and_target_integrity",
            int(abt_cnt),
            int(n_hist) + int(n_cierre),
            (int(n_hist) + int(n_cierre) == int(abt_cnt))
            and int(hist_nulls) == 0
            and int(cierre_non_nulls) == 0,
        )
    )

    # 3 y 4. Reconciliación exacta en DECIMAL(38,4) de valor_pedido y cantidad_pedida
    tol_dec = Decimal(str(RECONCILIATION_TOLERANCE))
    exp_val_pos, exp_qty_pos = con.execute(
        """
        WITH dedup AS (
            SELECT
                UPPER(TRIM(id_orden)) AS id_orden,
                CAST(TRY_CAST(posicion AS DOUBLE) AS INTEGER) AS pos,
                CAST(valor_posicion AS DECIMAL(38, 4)) AS val_pos,
                CAST(cantidad_pedida AS DOUBLE) AS qty_pos
            FROM raw_posiciones_orden
            QUALIFY ROW_NUMBER() OVER (
                PARTITION BY UPPER(TRIM(id_orden)), CAST(TRY_CAST(posicion AS DOUBLE) AS INTEGER)
                ORDER BY CAST(valor_posicion AS DECIMAL(38, 4)) DESC, cuenta_contable
            ) = 1
        )
        SELECT COALESCE(SUM(val_pos), CAST(0 AS DECIMAL(38, 4))), COALESCE(SUM(qty_pos), 0.0) FROM dedup
        """
    ).fetchone()
    act_val_pos, act_qty_pos = con.execute(
        """
        SELECT
            COALESCE(SUM(CAST(valor_pedido_total AS DECIMAL(38, 4))), CAST(0 AS DECIMAL(38, 4))),
            COALESCE(SUM(cantidad_pedida_total), 0.0)
        FROM abt_ordenes
        """
    ).fetchone()
    val_pos_diff = abs(Decimal(act_val_pos) - Decimal(exp_val_pos))
    checks.append(
        _make_check(
            "valor_pedido_reconciliation",
            round(float(exp_val_pos), 2),
            round(float(act_val_pos), 2),
            val_pos_diff <= tol_dec,
            diff_override=round(float(val_pos_diff), 6),
        )
    )
    checks.append(
        _make_check(
            "cantidad_pedida_reconciliation",
            round(float(exp_qty_pos), 4),
            round(float(act_qty_pos), 4),
            abs(float(act_qty_pos) - float(exp_qty_pos)) <= RECONCILIATION_TOLERANCE,
        )
    )

    # 5. Reconciliación de cantidad_recibida contra recepciones deduplicadas
    exp_qty_rec = con.execute(
        """
        WITH dedup AS (
            SELECT DISTINCT UPPER(TRIM(id_recepcion)) AS id_rec, CAST(cantidad_recibida AS DOUBLE) AS qty
            FROM raw_recepciones
        )
        SELECT COALESCE(SUM(qty), 0.0) FROM dedup
        """
    ).fetchone()[0]
    act_qty_rec = con.execute(
        "SELECT COALESCE(SUM(cantidad_recibida_total), 0.0) FROM abt_ordenes"
    ).fetchone()[0]
    checks.append(
        _make_check(
            "cantidad_recibida_reconciliation",
            round(float(exp_qty_rec), 4),
            round(float(act_qty_rec), 4),
            abs(float(act_qty_rec) - float(exp_qty_rec)) <= RECONCILIATION_TOLERANCE,
        )
    )

    # 6. Reconciliación exacta de facturación (ABT + facturas_sin_orden = facturas crudas)
    exp_n_fac, exp_val_fac = con.execute(
        "SELECT COUNT(*), COALESCE(SUM(CAST(valor_factura AS DECIMAL(38, 4))), CAST(0 AS DECIMAL(38, 4))) FROM raw_facturas"
    ).fetchone()
    abt_n_fac, abt_val_fac = con.execute(
        """
        SELECT
            COALESCE(SUM(n_facturas), 0),
            COALESCE(SUM(CAST(valor_facturado_total AS DECIMAL(38, 4))), CAST(0 AS DECIMAL(38, 4)))
        FROM abt_ordenes
        """
    ).fetchone()
    orp_n_fac, orp_val_fac = con.execute(
        "SELECT COUNT(*), COALESCE(SUM(CAST(valor_factura AS DECIMAL(38, 4))), CAST(0 AS DECIMAL(38, 4))) FROM facturas_sin_orden"
    ).fetchone()
    total_fac_val_dec = Decimal(abt_val_fac) + Decimal(orp_val_fac)
    fac_val_diff = abs(total_fac_val_dec - Decimal(exp_val_fac))
    total_fac_cnt = int(abt_n_fac) + int(orp_n_fac)
    checks.append(
        _make_check(
            "facturacion_reconciliation",
            round(float(exp_val_fac), 2),
            round(float(total_fac_val_dec), 2),
            fac_val_diff <= tol_dec and total_fac_cnt == int(exp_n_fac),
            diff_override=round(float(fac_val_diff), 6),
        )
    )

    # 7. Reconciliación exacta de movimientos contables (ABT + facturas_sin_orden = movimientos crudos)
    exp_mov_net = con.execute(
        "SELECT COALESCE(SUM(CAST(importe AS DECIMAL(38, 4))), CAST(0 AS DECIMAL(38, 4))) FROM raw_movimientos_contables"
    ).fetchone()[0]
    abt_mov_net = con.execute(
        "SELECT COALESCE(SUM(CAST(importe_contable_neto_total AS DECIMAL(38, 4))), CAST(0 AS DECIMAL(38, 4))) FROM abt_ordenes"
    ).fetchone()[0]
    orp_mov_net = con.execute(
        "SELECT COALESCE(SUM(CAST(importe_contable_neto AS DECIMAL(38, 4))), CAST(0 AS DECIMAL(38, 4))) FROM facturas_sin_orden"
    ).fetchone()[0]
    total_mov_net_dec = Decimal(abt_mov_net) + Decimal(orp_mov_net)
    mov_diff = abs(total_mov_net_dec - Decimal(exp_mov_net))
    checks.append(
        _make_check(
            "movimientos_reconciliation",
            round(float(exp_mov_net), 2),
            round(float(total_mov_net_dec), 2),
            mov_diff <= tol_dec,
            diff_override=round(float(mov_diff), 6),
        )
    )

    # 8. Esquema estricto anti-leakage
    abt_cols = {r[0] for r in con.execute("DESCRIBE abt_ordenes").fetchall()}
    leaked_cols = sorted(col for col in FORBIDDEN_ABT_COLUMNS if col in abt_cols)
    checks.append(_make_check("anti_leakage_schema", [], leaked_cols, len(leaked_cols) == 0))

    failed = [c["name"] for c in checks if not c["passed"]]
    if failed:
        raise ValueError(f"Fallaron los controles de reconciliación: {', '.join(failed)}")

    return {
        "all_passed": True,
        "checks": checks,
        "summary": {
            "abt_rows": int(abt_cnt),
            "abt_columns": len(abt_cols),
            "cohorte_historico_ene_sep": int(n_hist),
            "cohorte_cierre_oct_nov": int(n_cierre),
            "facturas_en_ordenes": int(abt_n_fac),
            "facturas_sin_orden": int(orp_n_fac),
        },
    }


def run_etl(
    data_dir: Path = DEFAULT_DATA_DIR,
    output_dir: Path = OUTPUTS_DIR,
    report_path: Path | None = None,
    sql_dir: Path = SQL_DIR,
) -> dict[str, Any]:
    """Ejecuta el flujo ETL completo sobre las 10 fuentes CSV y exporta la ABT."""
    t0 = time.perf_counter()
    output_dir.mkdir(parents=True, exist_ok=True)
    abt_path = output_dir / "abt_ordenes.parquet"
    orphan_path = output_dir / "facturas_sin_orden.csv"

    con = duckdb.connect()
    try:
        row_counts = load_raw_temp_tables(con, data_dir=data_dir)
        build_analytical_tables(con, sql_dir=sql_dir)
        reconciliation = validate_reconciliation(con)

        abt_sql = str(abt_path.resolve()).replace("'", "''")
        orp_sql = str(orphan_path.resolve()).replace("'", "''")
        con.execute(f"COPY abt_ordenes TO '{abt_sql}' (FORMAT PARQUET, COMPRESSION ZSTD)")
        con.execute(f"COPY facturas_sin_orden TO '{orp_sql}' (HEADER, DELIMITER ',')")
    finally:
        con.close()

    elapsed_sec = round(time.perf_counter() - t0, 3)
    rss_mb = round(psutil.Process(os.getpid()).memory_info().rss / (1024 * 1024), 2)

    report: dict[str, Any] = {
        "metadata": {
            "data_dir": str(data_dir),
            "abt_parquet_path": str(abt_path),
            "facturas_sin_orden_path": str(orphan_path),
            "input_total_rows": sum(row_counts.values()),
            "elapsed_seconds": elapsed_sec,
            "process_rss_mb": rss_mb,
        },
        "reconciliation": reconciliation,
    }

    if report_path is not None:
        report_path.parent.mkdir(parents=True, exist_ok=True)
        with report_path.open("w", encoding="utf-8") as fh:
            json.dump(report, fh, indent=2, ensure_ascii=False)
    return report


def print_reconciliation_summary(report: dict[str, Any]) -> None:
    """Imprime un resumen legible de la tabla analítica y sus 8 controles."""
    meta = report["metadata"]
    rec = report["reconciliation"]
    s = rec["summary"]
    print("=== OPERACIÓN CENTINELA — ETL & RECONCILIACIÓN (PASO 3) ===")
    print(
        f"Filas entrada: {meta['input_total_rows']:,} -> ABT: {s['abt_rows']:,} órdenes "
        f"({s['abt_columns']} cols) | Tiempo: {meta['elapsed_seconds']}s | RSS: {meta['process_rss_mb']} MB"
    )
    print(
        f"Cohortes: HISTORICO_ENE_SEP={s['cohorte_historico_ene_sep']:,} | "
        f"CIERRE_OCT_NOV={s['cohorte_cierre_oct_nov']:,} | "
        f"Facturas sin orden={s['facturas_sin_orden']:,}"
    )
    print("\nControles de validación:")
    for chk in rec["checks"]:
        status = "OK" if chk["passed"] else "FAIL"
        print(
            f"  [{status}] {chk['name']:34s} | esperado={chk['expected']} | "
            f"actual={chk['actual']} | diff={chk['diff']}"
        )


def main(argv: list[str] | None = None) -> int:
    """Punto de entrada CLI para ejecutar el ETL completo y guardar el reporte JSON."""
    parser = argparse.ArgumentParser(description="ETL analítico — Operación Centinela")
    parser.add_argument("--data-dir", type=Path, default=DEFAULT_DATA_DIR)
    parser.add_argument("--output-dir", type=Path, default=OUTPUTS_DIR)
    parser.add_argument("--report", type=Path, default=DOCS_DIR / "reconciliation_report.json")
    args = parser.parse_args(argv)
    report = run_etl(data_dir=args.data_dir, output_dir=args.output_dir, report_path=args.report)
    print_reconciliation_summary(report)
    print(f"\nReporte guardado en: {args.report}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
