"""Auditoría reproducible de calidad, granularidad, reconciliación y leakage temporal.

Utiliza DuckDB leyendo todos los CSV en modo texto (`all_varchar=true`) para
exponer defectos de formato, fechas inválidas, duplicados de llave primaria,
cardinalidades M:N y riesgos de fuga temporal sin enmascararlos por inferencia
automática de tipos.
"""

from __future__ import annotations

import argparse
import json
import os
import time
from pathlib import Path
from typing import Any

import duckdb
import psutil

from src.config import (
    DATE_COLUMNS,
    DEFAULT_DATA_DIR,
    DOCS_DIR,
    EXPECTED_TABLES,
    LEAKAGE_COLUMNS,
    NUMERIC_COLUMNS,
    RECONCILIATION_TOLERANCE,
    TABLE_PRIMARY_KEYS,
    TABLES_WITH_ID_ORDEN,
)


def _validate_identifier(name: str, allowed: tuple[str, ...] | set[str]) -> str:
    """Valida un nombre de tabla o columna contra una lista blanca antes de interpolarlo en SQL."""
    if name not in allowed:
        raise ValueError(f"Identificador SQL no permitido: {name!r}")
    return name


def _pk_expr(col: str) -> str:
    """Retorna la expresión SQL normalizada para comparar llaves primarias o foráneas."""
    if col == "posicion":
        return 'CAST(TRY_CAST("posicion" AS DOUBLE) AS INTEGER)'
    return f'NULLIF(UPPER(TRIM("{col}")), \'\')'


def register_raw_views(
    con: duckdb.DuckDBPyConnection, data_dir: Path = DEFAULT_DATA_DIR
) -> dict[str, int]:
    """Verifica que existan los 10 CSV, crea vistas `raw_<tabla>` como texto y cuenta filas."""
    if not data_dir.exists():
        raise FileNotFoundError(f"No se encontró el directorio de datos: {data_dir}")

    row_counts: dict[str, int] = {}
    for table in EXPECTED_TABLES:
        csv_path = data_dir / f"{table}.csv"
        if not csv_path.exists():
            raise FileNotFoundError(f"Falta el archivo fuente esperado: {csv_path}")

        escaped_path = str(csv_path.resolve()).replace("'", "''")
        con.execute(
            f"CREATE OR REPLACE VIEW raw_{table} AS "
            f"SELECT * FROM read_csv('{escaped_path}', all_varchar=true, header=true)"
        )
        count = con.execute(f"SELECT COUNT(*) FROM raw_{table}").fetchone()[0]
        row_counts[table] = int(count)
    return row_counts


def audit_nulls_and_distincts(
    con: duckdb.DuckDBPyConnection, row_counts: dict[str, int]
) -> dict[str, list[dict[str, Any]]]:
    """Calcula nulos/blancos, cardinalidad cruda y normalizada por columna en cada tabla."""
    allowed_tables = set(EXPECTED_TABLES)
    result: dict[str, list[dict[str, Any]]] = {}

    for table in EXPECTED_TABLES:
        _validate_identifier(table, allowed_tables)
        total_rows = row_counts[table]
        cols = [row[0] for row in con.execute(f"DESCRIBE raw_{table}").fetchall()]
        table_profile: list[dict[str, Any]] = []

        for col in cols:
            nulls, dist_raw, dist_norm, min_val, max_val = con.execute(
                f"""
                SELECT
                    COUNT(*) FILTER (WHERE "{col}" IS NULL OR TRIM("{col}") = '') AS nulls_or_blank,
                    COUNT(DISTINCT "{col}") AS distinct_raw,
                    COUNT(DISTINCT UPPER(TRIM("{col}"))) AS distinct_norm,
                    MIN("{col}") AS min_val,
                    MAX("{col}") AS max_val
                FROM raw_{table}
                """
            ).fetchone()
            pct = round((nulls / total_rows) * 100.0, 4) if total_rows else 0.0
            table_profile.append(
                {
                    "column": col,
                    "null_or_blank_count": int(nulls),
                    "null_or_blank_pct": pct,
                    "distinct_raw": int(dist_raw),
                    "distinct_norm": int(dist_norm),
                    "normalization_diff": int(dist_raw) != int(dist_norm),
                    "min_raw": None if min_val is None else str(min_val),
                    "max_raw": None if max_val is None else str(max_val),
                }
            )
        result[table] = table_profile
    return result


def audit_duplicates(con: duckdb.DuckDBPyConnection) -> dict[str, Any]:
    """Audita duplicados por PK declarada y repeticiones de línea en `detalle_facturas`."""
    summary: dict[str, Any] = {}

    for table, pk_cols in TABLE_PRIMARY_KEYS.items():
        total_rows, distinct_full_rows = con.execute(
            f"""
            SELECT
                COUNT(*),
                (SELECT COUNT(*) FROM (SELECT DISTINCT * FROM raw_{table}))
            FROM raw_{table}
            """
        ).fetchone()
        exact_full_dups = int(total_rows) - int(distinct_full_rows)

        if not pk_cols:
            summary[table] = {
                "declared_pk": [],
                "total_rows": int(total_rows),
                "distinct_full_rows": int(distinct_full_rows),
                "exact_full_row_duplicates": exact_full_dups,
                "note": (
                    "Sin PK declarada; sus filas idénticas pueden corresponder a líneas "
                    "fraccionadas válidas y se validan por reconciliación contra facturas."
                ),
            }
            continue

        pk_exprs = ", ".join(_pk_expr(col) for col in pk_cols)
        pk_aliases = ", ".join(f"{_pk_expr(col)} AS _pk_{i}" for i, col in enumerate(pk_cols))
        dup_stats = con.execute(
            f"""
            WITH keyed AS (
                SELECT *, {pk_aliases} FROM raw_{table}
            ),
            dup_keys AS (
                SELECT {", ".join(f"_pk_{i}" for i in range(len(pk_cols)))}
                FROM keyed
                GROUP BY {", ".join(f"_pk_{i}" for i in range(len(pk_cols)))}
                HAVING COUNT(*) > 1
            ),
            dup_rows AS (
                SELECT k.* EXCLUDE ({", ".join(f"_pk_{i}" for i in range(len(pk_cols)))})
                FROM keyed k
                INNER JOIN dup_keys d USING ({", ".join(f"_pk_{i}" for i in range(len(pk_cols)))})
            )
            SELECT
                (SELECT COUNT(*) FROM (SELECT DISTINCT {pk_exprs} FROM raw_{table})) AS distinct_pks,
                (SELECT COUNT(*) FROM dup_keys) AS duplicate_pk_keys,
                (SELECT COUNT(*) FROM dup_rows) AS rows_in_duplicate_pks,
                (SELECT COUNT(*) FROM (SELECT DISTINCT * FROM dup_rows)) AS distinct_full_rows_in_dups
            """
        ).fetchone()

        distinct_pks, dup_pk_keys, rows_in_dups, distinct_in_dups = [int(x) for x in dup_stats]
        summary[table] = {
            "declared_pk": list(pk_cols),
            "total_rows": int(total_rows),
            "distinct_pks": distinct_pks,
            "duplicate_pk_keys": dup_pk_keys,
            "rows_in_duplicate_pks": rows_in_dups,
            "distinct_full_rows_in_dups": distinct_in_dups,
            "exact_full_row_duplicates": exact_full_dups,
            "has_conflicting_pk_duplicates": distinct_in_dups != dup_pk_keys,
        }

    # Análisis específico de líneas repetidas por (id_factura, id_orden, posicion) en detalle_facturas
    triple_stats = con.execute(
        """
        WITH non_null AS (
            SELECT
                id_factura,
                UPPER(TRIM(id_orden)) AS id_orden_norm,
                CAST(TRY_CAST(posicion AS DOUBLE) AS INTEGER) AS pos_norm,
                valor_linea,
                cantidad_facturada
            FROM raw_detalle_facturas
            WHERE id_orden IS NOT NULL AND TRIM(id_orden) != ''
        ),
        dup_triples AS (
            SELECT id_factura, id_orden_norm, pos_norm
            FROM non_null
            GROUP BY 1, 2, 3
            HAVING COUNT(*) > 1
        ),
        dup_rows AS (
            SELECT n.* FROM non_null n INNER JOIN dup_triples d USING (id_factura, id_orden_norm, pos_norm)
        )
        SELECT
            (SELECT COUNT(*) FROM dup_triples) AS repeated_triples,
            (SELECT COUNT(*) FROM dup_rows) AS rows_in_repeated_triples,
            (SELECT COUNT(*) FROM (SELECT DISTINCT * FROM dup_rows)) AS distinct_rows_in_repeated_triples
        """
    ).fetchone()
    summary["detalle_facturas_repeated_triples"] = {
        "repeated_triples": int(triple_stats[0]),
        "rows_in_repeated_triples": int(triple_stats[1]),
        "distinct_rows_in_repeated_triples": int(triple_stats[2]),
    }
    return summary


def _audit_id_orden_formats(con: duckdb.DuckDBPyConnection) -> dict[str, Any]:
    """Detecta nulos, espacios y formatos anómalos en `id_orden` en todas las tablas con orden."""
    out: dict[str, Any] = {}
    for table in TABLES_WITH_ID_ORDEN:
        total, nulls, ws, case_ws, bad_pat = con.execute(
            f"""
            SELECT
                COUNT(*) AS total,
                COUNT(*) FILTER (WHERE id_orden IS NULL OR TRIM(id_orden) = '') AS nulls,
                COUNT(*) FILTER (WHERE id_orden IS NOT NULL AND id_orden != TRIM(id_orden)) AS ws,
                COUNT(*) FILTER (WHERE id_orden IS NOT NULL AND id_orden != UPPER(TRIM(id_orden))) AS case_ws,
                COUNT(*) FILTER (
                    WHERE id_orden IS NOT NULL AND TRIM(id_orden) != ''
                      AND NOT regexp_matches(TRIM(id_orden), '^OC[0-9]{{8}}$')
                ) AS bad_pattern
            FROM raw_{table}
            """
        ).fetchone()
        samples = [
            r[0]
            for r in con.execute(
                f"""
                SELECT DISTINCT id_orden FROM raw_{table}
                WHERE id_orden IS NOT NULL AND TRIM(id_orden) != ''
                  AND (id_orden != UPPER(TRIM(id_orden))
                       OR NOT regexp_matches(TRIM(id_orden), '^OC[0-9]{{8}}$'))
                LIMIT 5
                """
            ).fetchall()
        ]
        out[table] = {
            "total_rows": int(total),
            "null_or_blank": int(nulls),
            "whitespace_anomalies": int(ws),
            "case_or_whitespace_anomalies": int(case_ws),
            "non_oc8_pattern": int(bad_pat),
            "samples": samples,
        }
    return out


def _audit_date_columns(con: duckdb.DuckDBPyConnection) -> dict[str, Any]:
    """Valida que todas las fechas no nulas sean parseables y reporta su rango min/max."""
    out: dict[str, Any] = {}
    for table, col in DATE_COLUMNS:
        invalid_cnt, min_d, max_d = con.execute(
            f"""
            SELECT
                COUNT(*) FILTER (
                    WHERE "{col}" IS NOT NULL AND TRIM("{col}") != ''
                      AND TRY_CAST("{col}" AS DATE) IS NULL
                ) AS invalid_cnt,
                MIN(TRY_CAST("{col}" AS DATE)) AS min_d,
                MAX(TRY_CAST("{col}" AS DATE)) AS max_d
            FROM raw_{table}
            """
        ).fetchone()
        invalid_samples = []
        if invalid_cnt:
            invalid_samples = [
                {"value": r[0], "count": int(r[1])}
                for r in con.execute(
                    f"""
                    SELECT "{col}", COUNT(*) FROM raw_{table}
                    WHERE "{col}" IS NOT NULL AND TRIM("{col}") != ''
                      AND TRY_CAST("{col}" AS DATE) IS NULL
                    GROUP BY 1 ORDER BY 2 DESC LIMIT 10
                    """
                ).fetchall()
            ]
        out[f"{table}.{col}"] = {
            "invalid_count": int(invalid_cnt),
            "min_valid_date": None if min_d is None else str(min_d),
            "max_valid_date": None if max_d is None else str(max_d),
            "invalid_samples": invalid_samples,
        }
    return out


def _audit_numeric_columns(con: duckdb.DuckDBPyConnection) -> dict[str, Any]:
    """Inspecciona valores no parseables, negativos, ceros y rangos en columnas numéricas."""
    out: dict[str, Any] = {}
    for table, col in NUMERIC_COLUMNS:
        non_num, neg, zero, min_v, max_v = con.execute(
            f"""
            SELECT
                COUNT(*) FILTER (
                    WHERE "{col}" IS NOT NULL AND TRIM("{col}") != ''
                      AND TRY_CAST("{col}" AS DOUBLE) IS NULL
                ) AS non_numeric,
                COUNT(*) FILTER (WHERE TRY_CAST("{col}" AS DOUBLE) < 0) AS neg,
                COUNT(*) FILTER (WHERE TRY_CAST("{col}" AS DOUBLE) = 0) AS zero,
                MIN(TRY_CAST("{col}" AS DOUBLE)) AS min_v,
                MAX(TRY_CAST("{col}" AS DOUBLE)) AS max_v
            FROM raw_{table}
            """
        ).fetchone()
        out[f"{table}.{col}"] = {
            "non_numeric": int(non_num),
            "negative_count": int(neg),
            "zero_count": int(zero),
            "min_value": None if min_v is None else round(float(min_v), 4),
            "max_value": None if max_v is None else round(float(max_v), 4),
        }
    return out


def _audit_orphan_foreign_keys(con: duckdb.DuckDBPyConnection) -> dict[str, Any]:
    """Verifica integridad referencial entre tablas y el impacto de normalizar llaves."""
    ord_prov = con.execute(
        """
        SELECT o.id_proveedor, COUNT(*) AS cnt
        FROM raw_ordenes_compra o
        LEFT JOIN (SELECT DISTINCT UPPER(TRIM(id_proveedor)) AS id_proveedor FROM raw_proveedores) p
          ON UPPER(TRIM(o.id_proveedor)) = p.id_proveedor
        WHERE p.id_proveedor IS NULL
        GROUP BY 1 ORDER BY 2 DESC
        """
    ).fetchall()
    fac_prov = con.execute(
        """
        SELECT f.id_proveedor, COUNT(*) AS cnt
        FROM raw_facturas f
        LEFT JOIN (SELECT DISTINCT UPPER(TRIM(id_proveedor)) AS id_proveedor FROM raw_proveedores) p
          ON UPPER(TRIM(f.id_proveedor)) = p.id_proveedor
        WHERE p.id_proveedor IS NULL
        GROUP BY 1 ORDER BY 2 DESC
        """
    ).fetchall()
    ord_usr = con.execute(
        """
        SELECT COUNT(*) FROM raw_ordenes_compra o
        LEFT JOIN raw_usuarios_areas u ON UPPER(TRIM(o.id_usuario_solicitante)) = UPPER(TRIM(u.id_usuario))
        WHERE u.id_usuario IS NULL
        """
    ).fetchone()[0]
    rec_pos = con.execute(
        """
        SELECT COUNT(*) FROM raw_recepciones r
        LEFT JOIN (
            SELECT DISTINCT UPPER(TRIM(id_orden)) AS id_orden, CAST(posicion AS INTEGER) AS pos
            FROM raw_posiciones_orden
        ) p
          ON UPPER(TRIM(r.id_orden)) = p.id_orden AND CAST(r.posicion AS INTEGER) = p.pos
        WHERE p.id_orden IS NULL
        """
    ).fetchone()[0]
    det_pos = con.execute(
        """
        SELECT COUNT(*) FROM raw_detalle_facturas d
        LEFT JOIN (
            SELECT DISTINCT UPPER(TRIM(id_orden)) AS id_orden, CAST(posicion AS INTEGER) AS pos
            FROM raw_posiciones_orden
        ) p
          ON UPPER(TRIM(d.id_orden)) = p.id_orden
         AND CAST(TRY_CAST(d.posicion AS DOUBLE) AS INTEGER) = p.pos
        WHERE d.id_orden IS NOT NULL AND TRIM(d.id_orden) != '' AND p.id_orden IS NULL
        """
    ).fetchone()[0]
    det_ord_raw, det_ord_norm = con.execute(
        """
        SELECT
            COUNT(*) FILTER (WHERE o_raw.id_orden IS NULL) AS miss_raw,
            COUNT(*) FILTER (WHERE o_norm.id_orden IS NULL) AS miss_norm
        FROM raw_detalle_facturas d
        LEFT JOIN raw_ordenes_compra o_raw ON d.id_orden = o_raw.id_orden
        LEFT JOIN raw_ordenes_compra o_norm ON UPPER(TRIM(d.id_orden)) = UPPER(TRIM(o_norm.id_orden))
        WHERE d.id_orden IS NOT NULL AND TRIM(d.id_orden) != ''
        """
    ).fetchone()
    pos_cta = con.execute(
        """
        SELECT COUNT(*) FROM raw_posiciones_orden p
        LEFT JOIN raw_catalogo_cuentas c ON TRIM(p.cuenta_contable) = TRIM(c.cuenta_contable)
        WHERE c.cuenta_contable IS NULL
        """
    ).fetchone()[0]

    return {
        "ordenes_missing_proveedor": [{"id_proveedor": r[0], "count": int(r[1])} for r in ord_prov],
        "facturas_missing_proveedor": [{"id_proveedor": r[0], "count": int(r[1])} for r in fac_prov],
        "ordenes_missing_usuario": int(ord_usr),
        "recepciones_missing_posicion": int(rec_pos),
        "detalle_facturas_missing_posicion": int(det_pos),
        "detalle_facturas_missing_orden_raw": int(det_ord_raw),
        "detalle_facturas_missing_orden_normalized": int(det_ord_norm),
        "posiciones_missing_cuenta_contable": int(pos_cta),
    }


def audit_keys_dates_and_values(con: duckdb.DuckDBPyConnection) -> dict[str, Any]:
    """Consolida auditoría de llaves, fechas, valores numéricos e integridad referencial."""
    return {
        "id_orden_formats": _audit_id_orden_formats(con),
        "dates": _audit_date_columns(con),
        "numerics": _audit_numeric_columns(con),
        "orphan_foreign_keys": _audit_orphan_foreign_keys(con),
    }


def _audit_posiciones_math(con: duckdb.DuckDBPyConnection) -> dict[str, Any]:
    """Verifica consistencia aritmética valor_posicion = cantidad_pedida * valor_unitario."""
    raw_stats = con.execute(
        f"""
        SELECT
            COUNT(*),
            COUNT(*) FILTER (
                WHERE ABS(CAST(valor_posicion AS DOUBLE)
                          - CAST(cantidad_pedida AS DOUBLE) * CAST(valor_unitario AS DOUBLE)) > {RECONCILIATION_TOLERANCE}
            ),
            COALESCE(MAX(ABS(CAST(valor_posicion AS DOUBLE)
                             - CAST(cantidad_pedida AS DOUBLE) * CAST(valor_unitario AS DOUBLE))), 0.0),
            ROUND(COALESCE(SUM(CAST(valor_posicion AS DOUBLE)), 0.0), 2)
        FROM raw_posiciones_orden
        """
    ).fetchone()
    dedup_stats = con.execute(
        """
        WITH dedup AS (
            SELECT DISTINCT
                UPPER(TRIM(id_orden)) AS id_orden,
                CAST(posicion AS INTEGER) AS posicion,
                CAST(cantidad_pedida AS DOUBLE) AS cantidad_pedida,
                CAST(valor_unitario AS DOUBLE) AS valor_unitario,
                CAST(valor_posicion AS DOUBLE) AS valor_posicion
            FROM raw_posiciones_orden
        )
        SELECT COUNT(*), ROUND(COALESCE(SUM(valor_posicion), 0.0), 2) FROM dedup
        """
    ).fetchone()
    return {
        "raw_rows": int(raw_stats[0]),
        "mismatches_gt_tolerance": int(raw_stats[1]),
        "max_abs_diff": round(float(raw_stats[2]), 6),
        "raw_sum_valor_posicion": float(raw_stats[3]),
        "dedup_pk_rows": int(dedup_stats[0]),
        "dedup_sum_valor_posicion": float(dedup_stats[1]),
    }


def _audit_facturas_vs_detalle(con: duckdb.DuckDBPyConnection) -> dict[str, Any]:
    """Reconcilia `facturas.valor_factura` contra la suma exacta de `detalle_facturas.valor_linea`."""
    row = con.execute(
        f"""
        WITH agg AS (
            SELECT
                id_factura,
                SUM(CAST(valor_linea AS DOUBLE)) AS sum_lineas,
                COUNT(*) AS n_lineas,
                COUNT(*) FILTER (WHERE id_orden IS NULL OR TRIM(id_orden) = '') AS n_sin_oc
            FROM raw_detalle_facturas
            GROUP BY 1
        )
        SELECT
            COUNT(*) AS total_facturas,
            COUNT(*) FILTER (
                WHERE ABS(CAST(f.valor_factura AS DOUBLE) - COALESCE(a.sum_lineas, 0.0)) > {RECONCILIATION_TOLERANCE}
            ) AS mismatch_gt_tolerance,
            COALESCE(MAX(ABS(CAST(f.valor_factura AS DOUBLE) - COALESCE(a.sum_lineas, 0.0))), 0.0) AS max_abs_diff,
            COUNT(*) FILTER (WHERE COALESCE(a.n_sin_oc, 0) > 0) AS facturas_sin_id_orden,
            COALESCE(SUM(a.n_sin_oc), 0) AS lineas_sin_id_orden,
            ROUND(COALESCE(SUM(CAST(f.valor_factura AS DOUBLE)), 0.0), 2) AS total_valor_factura,
            ROUND(COALESCE(SUM(COALESCE(a.sum_lineas, 0.0)), 0.0), 2) AS total_valor_lineas
        FROM raw_facturas f
        LEFT JOIN agg a USING (id_factura)
        """
    ).fetchone()
    return {
        "total_facturas": int(row[0]),
        "mismatch_gt_tolerance": int(row[1]),
        "max_abs_diff": round(float(row[2]), 6),
        "facturas_sin_id_orden": int(row[3]),
        "lineas_sin_id_orden": int(row[4]),
        "total_valor_factura": float(row[5]),
        "total_valor_lineas": float(row[6]),
    }


def _audit_invoice_order_cardinality(con: duckdb.DuckDBPyConnection) -> dict[str, Any]:
    """Evalúa cardinalidad factura-orden y consistencia de moneda/proveedor en los cruces."""
    orders_per_inv = con.execute(
        """
        SELECT n_orders, COUNT(*) AS n_facturas FROM (
            SELECT id_factura, COUNT(DISTINCT NULLIF(UPPER(TRIM(id_orden)), '')) AS n_orders
            FROM raw_detalle_facturas
            GROUP BY 1
        ) GROUP BY 1 ORDER BY 1
        """
    ).fetchall()
    inv_per_order = con.execute(
        """
        SELECT CASE WHEN n_inv >= 5 THEN '5+' ELSE CAST(n_inv AS VARCHAR) END AS bucket,
               COUNT(*) AS n_orders
        FROM (
            SELECT UPPER(TRIM(id_orden)) AS id_orden, COUNT(DISTINCT id_factura) AS n_inv
            FROM raw_detalle_facturas
            WHERE id_orden IS NOT NULL AND TRIM(id_orden) != ''
            GROUP BY 1
        ) GROUP BY 1 ORDER BY 1
        """
    ).fetchall()
    mismatches = con.execute(
        """
        SELECT
            COUNT(*) AS linked_pairs,
            COUNT(*) FILTER (WHERE UPPER(TRIM(o.moneda)) != UPPER(TRIM(f.moneda))) AS currency_mismatches,
            COUNT(*) FILTER (WHERE UPPER(TRIM(o.id_proveedor)) != UPPER(TRIM(f.id_proveedor))) AS provider_mismatches
        FROM (
            SELECT DISTINCT id_factura, UPPER(TRIM(id_orden)) AS id_orden
            FROM raw_detalle_facturas
            WHERE id_orden IS NOT NULL AND TRIM(id_orden) != ''
        ) d
        INNER JOIN raw_ordenes_compra o ON d.id_orden = UPPER(TRIM(o.id_orden))
        INNER JOIN raw_facturas f ON d.id_factura = f.id_factura
        """
    ).fetchone()
    return {
        "orders_per_invoice": {int(r[0]): int(r[1]) for r in orders_per_inv},
        "invoices_per_order_buckets": {str(r[0]): int(r[1]) for r in inv_per_order},
        "linked_invoice_order_pairs": int(mismatches[0]),
        "currency_mismatches": int(mismatches[1]),
        "provider_mismatches": int(mismatches[2]),
    }


def _audit_movimientos_reconciliation(con: duckdb.DuckDBPyConnection) -> list[dict[str, Any]]:
    """Cruza saldo contable neto por factura contra `estado_factura` y `valor_factura`."""
    rows = con.execute(
        f"""
        WITH mov_agg AS (
            SELECT
                id_factura,
                COUNT(*) FILTER (WHERE tipo_movimiento = 'REGISTRO') AS n_reg,
                COUNT(*) FILTER (WHERE tipo_movimiento = 'REVERSO') AS n_rev,
                COUNT(*) FILTER (WHERE tipo_movimiento = 'RECONTABILIZACION') AS n_rec,
                SUM(CAST(importe AS DOUBLE)) AS net_importe
            FROM raw_movimientos_contables
            GROUP BY 1
        )
        SELECT
            f.estado_factura,
            m.n_reg,
            m.n_rev,
            m.n_rec,
            COUNT(*) AS n_facturas,
            COUNT(*) FILTER (WHERE ABS(m.net_importe - CAST(f.valor_factura AS DOUBLE)) <= {RECONCILIATION_TOLERANCE}) AS net_eq_valor_factura,
            COUNT(*) FILTER (WHERE ABS(m.net_importe) <= {RECONCILIATION_TOLERANCE}) AS net_eq_zero
        FROM raw_facturas f
        INNER JOIN mov_agg m USING (id_factura)
        GROUP BY 1, 2, 3, 4
        ORDER BY 5 DESC
        """
    ).fetchall()
    return [
        {
            "estado_factura": r[0],
            "n_registro": int(r[1]),
            "n_reverso": int(r[2]),
            "n_recontabilizacion": int(r[3]),
            "n_facturas": int(r[4]),
            "net_eq_valor_factura": int(r[5]),
            "net_eq_zero": int(r[6]),
        }
        for r in rows
    ]


def _audit_catalogo_recepciones(con: duckdb.DuckDBPyConnection) -> list[dict[str, Any]]:
    """Contrasta `catalogo_cuentas.admite_recepcion` con las recepciones realmente registradas."""
    rows = con.execute(
        """
        WITH pos AS (
            SELECT DISTINCT UPPER(TRIM(id_orden)) AS id_orden, CAST(posicion AS INTEGER) AS pos, TRIM(cuenta_contable) AS cuenta
            FROM raw_posiciones_orden
        ),
        rec AS (
            SELECT DISTINCT UPPER(TRIM(id_orden)) AS id_orden, CAST(posicion AS INTEGER) AS pos
            FROM raw_recepciones
        )
        SELECT
            c.cuenta_contable,
            c.nombre_cuenta,
            c.naturaleza,
            CAST(c.admite_recepcion AS INTEGER) AS admite_recepcion,
            COUNT(p.id_orden) AS n_posiciones,
            COUNT(r.id_orden) AS n_posiciones_con_recepcion
        FROM raw_catalogo_cuentas c
        LEFT JOIN pos p ON TRIM(c.cuenta_contable) = p.cuenta
        LEFT JOIN rec r ON p.id_orden = r.id_orden AND p.pos = r.pos
        GROUP BY 1, 2, 3, 4
        ORDER BY 1
        """
    ).fetchall()
    return [
        {
            "cuenta_contable": r[0],
            "nombre_cuenta": r[1],
            "naturaleza": r[2],
            "admite_recepcion": int(r[3]),
            "n_posiciones": int(r[4]),
            "n_posiciones_con_recepcion": int(r[5]),
        }
        for r in rows
    ]


def audit_reconciliations_and_cardinality(con: duckdb.DuckDBPyConnection) -> dict[str, Any]:
    """Ejecuta todas las reconciliaciones financieras, cardinalidades y reglas de cuentas."""
    return {
        "posiciones_math": _audit_posiciones_math(con),
        "facturas_vs_detalle": _audit_facturas_vs_detalle(con),
        "invoice_order_cardinality": _audit_invoice_order_cardinality(con),
        "movimientos_vs_facturas": _audit_movimientos_reconciliation(con),
        "catalogo_vs_recepciones": _audit_catalogo_recepciones(con),
    }


def _audit_monthly_order_coverage(con: duckdb.DuckDBPyConnection) -> dict[str, Any]:
    """Mide cobertura mensual de órdenes de compra contra `incidencias_historicas`."""
    rows = con.execute(
        """
        WITH inc_dedup AS (
            SELECT DISTINCT
                UPPER(TRIM(id_orden)) AS id_orden,
                TRY_CAST(tuvo_incidencia AS DOUBLE) AS tuvo_incidencia
            FROM raw_incidencias_historicas
        )
        SELECT
            COALESCE(strftime(TRY_CAST(o.fecha_orden AS DATE), '%Y-%m'), 'INVALID:' || o.fecha_orden) AS ym,
            COUNT(*) AS n_orders,
            COUNT(i.id_orden) AS n_with_hist,
            COUNT(*) FILTER (WHERE i.tuvo_incidencia = 1.0) AS inc_1,
            COUNT(*) FILTER (WHERE i.tuvo_incidencia = 0.0) AS inc_0,
            COUNT(*) FILTER (WHERE i.id_orden IS NOT NULL AND i.tuvo_incidencia IS NULL) AS inc_null,
            COUNT(*) FILTER (WHERE o.estado_orden = 'ABIERTA') AS st_abierta,
            COUNT(*) FILTER (WHERE o.estado_orden = 'CERRADA') AS st_cerrada,
            COUNT(*) FILTER (WHERE o.estado_orden = 'CANCELADA') AS st_cancelada
        FROM raw_ordenes_compra o
        LEFT JOIN inc_dedup i ON UPPER(TRIM(o.id_orden)) = i.id_orden
        GROUP BY 1
        ORDER BY 1
        """
    ).fetchall()

    monthly: list[dict[str, Any]] = []
    unlabeled_orders = 0
    labeled_orders = 0
    for r in rows:
        n_ord, n_hist, inc_1, inc_0 = int(r[1]), int(r[2]), int(r[3]), int(r[4])
        labeled_orders += n_hist
        if n_hist == 0:
            unlabeled_orders += n_ord
        denom = inc_1 + inc_0
        monthly.append(
            {
                "ym": r[0],
                "n_orders": n_ord,
                "n_with_hist": n_hist,
                "tuvo_incidencia_1": inc_1,
                "tuvo_incidencia_0": inc_0,
                "tuvo_incidencia_null": int(r[5]),
                "incidencia_rate_pct": round((inc_1 / denom) * 100.0, 2) if denom else None,
                "estado_abierta": int(r[6]),
                "estado_cerrada": int(r[7]),
                "estado_cancelada": int(r[8]),
            }
        )
    return {
        "distinct_orders_in_incidencias": labeled_orders,
        "orders_without_historical_label": unlabeled_orders,
        "monthly_breakdown": monthly,
    }


def _audit_temporal_lags(con: duckdb.DuckDBPyConnection) -> dict[str, Any]:
    """Cuantifica desfases entre fecha de evento contable/registro y disponibilidad técnica."""
    fac = con.execute(
        """
        SELECT
            COUNT(*),
            COUNT(*) FILTER (WHERE TRY_CAST(fecha_carga_sistema AS DATE) < TRY_CAST(fecha_registro AS DATE)),
            COUNT(*) FILTER (WHERE TRY_CAST(fecha_carga_sistema AS DATE) = TRY_CAST(fecha_registro AS DATE)),
            COUNT(*) FILTER (WHERE TRY_CAST(fecha_carga_sistema AS DATE) > TRY_CAST(fecha_registro AS DATE)),
            MIN(DATE_DIFF('day', TRY_CAST(fecha_registro AS DATE), TRY_CAST(fecha_carga_sistema AS DATE))),
            MAX(DATE_DIFF('day', TRY_CAST(fecha_registro AS DATE), TRY_CAST(fecha_carga_sistema AS DATE))),
            AVG(DATE_DIFF('day', TRY_CAST(fecha_registro AS DATE), TRY_CAST(fecha_carga_sistema AS DATE)))
        FROM raw_facturas
        """
    ).fetchone()
    mov = con.execute(
        """
        SELECT
            COUNT(*),
            MIN(DATE_DIFF('day', TRY_CAST(fecha_contabilizacion AS DATE), TRY_CAST(fecha_extraccion AS DATE))),
            MAX(DATE_DIFF('day', TRY_CAST(fecha_contabilizacion AS DATE), TRY_CAST(fecha_extraccion AS DATE))),
            AVG(DATE_DIFF('day', TRY_CAST(fecha_contabilizacion AS DATE), TRY_CAST(fecha_extraccion AS DATE)))
        FROM raw_movimientos_contables
        """
    ).fetchone()
    return {
        "facturas_carga_vs_registro": {
            "total": int(fac[0]),
            "carga_before_registro": int(fac[1]),
            "carga_eq_registro": int(fac[2]),
            "carga_after_registro": int(fac[3]),
            "min_lag_days": None if fac[4] is None else int(fac[4]),
            "max_lag_days": None if fac[5] is None else int(fac[5]),
            "avg_lag_days": None if fac[6] is None else round(float(fac[6]), 2),
        },
        "movimientos_extraccion_vs_contabilizacion": {
            "total": int(mov[0]),
            "min_lag_days": None if mov[1] is None else int(mov[1]),
            "max_lag_days": None if mov[2] is None else int(mov[2]),
            "avg_lag_days": None if mov[3] is None else round(float(mov[3]), 2),
        },
    }


def _audit_leakage_columns(con: duckdb.DuckDBPyConnection) -> dict[str, Any]:
    """Documenta evidencia cuantitativa de leakage en `incidencias_historicas`."""
    rows = con.execute(
        """
        SELECT
            tuvo_incidencia,
            estado_gestion,
            fecha_cierre_incidencia IS NULL AS cierre_is_null,
            COUNT(*) AS cnt
        FROM (SELECT DISTINCT * FROM raw_incidencias_historicas)
        GROUP BY 1, 2, 3
        ORDER BY 4 DESC
        """
    ).fetchall()
    return {
        "documented_leakage_columns": {k: list(v) for k, v in LEAKAGE_COLUMNS.items()},
        "incidencias_gestion_cierre_breakdown": [
            {
                "tuvo_incidencia": r[0],
                "estado_gestion": r[1],
                "fecha_cierre_is_null": bool(r[2]),
                "count": int(r[3]),
            }
            for r in rows
        ],
    }


def audit_temporal_coverage_and_leakage(con: duckdb.DuckDBPyConnection) -> dict[str, Any]:
    """Evalúa cobertura temporal de etiquetas, desfases de disponibilidad y leakage."""
    return {
        "order_coverage": _audit_monthly_order_coverage(con),
        "temporal_lags": _audit_temporal_lags(con),
        "leakage_analysis": _audit_leakage_columns(con),
    }


def run_full_audit(
    data_dir: Path = DEFAULT_DATA_DIR, output_path: Path | None = None
) -> dict[str, Any]:
    """Ejecuta la auditoría completa sobre las 10 fuentes CSV y mide tiempo/memoria."""
    t0 = time.perf_counter()
    con = duckdb.connect()
    try:
        row_counts = register_raw_views(con, data_dir)
        report: dict[str, Any] = {
            "metadata": {
                "data_dir": str(data_dir),
                "total_rows": sum(row_counts.values()),
                "table_count": len(row_counts),
            },
            "row_counts": row_counts,
            "nulls_and_distincts": audit_nulls_and_distincts(con, row_counts),
            "duplicates": audit_duplicates(con),
            "keys_dates_and_values": audit_keys_dates_and_values(con),
            "reconciliations_and_cardinality": audit_reconciliations_and_cardinality(con),
            "temporal_and_leakage": audit_temporal_coverage_and_leakage(con),
        }
    finally:
        con.close()

    elapsed_sec = round(time.perf_counter() - t0, 3)
    rss_mb = round(psutil.Process(os.getpid()).memory_info().rss / (1024 * 1024), 2)
    report["metadata"]["elapsed_seconds"] = elapsed_sec
    report["metadata"]["process_rss_mb"] = rss_mb

    if output_path is not None:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        with output_path.open("w", encoding="utf-8") as fh:
            json.dump(report, fh, indent=2, ensure_ascii=False)
    return report


def print_audit_summary(report: dict[str, Any]) -> None:
    """Imprime un resumen ejecutivo legible en consola a partir del reporte de auditoría."""
    meta = report["metadata"]
    dups = report["duplicates"]
    kdv = report["keys_dates_and_values"]
    rec = report["reconciliations_and_cardinality"]
    tmp = report["temporal_and_leakage"]

    print("=== OPERACIÓN CENTINELA — AUDITORÍA DE DATOS (PASO 2) ===")
    print(
        f"Tablas: {meta['table_count']} | Total registros: {meta['total_rows']:,} | "
        f"Tiempo: {meta['elapsed_seconds']}s | RSS: {meta['process_rss_mb']} MB"
    )
    print("\n1. Duplicados de PK declarada:")
    for tbl, info in dups.items():
        if tbl == "detalle_facturas_repeated_triples":
            print(
                f"  - detalle_facturas (mismo id_factura/id_orden/posicion): "
                f"{info['repeated_triples']:,} triples ({info['rows_in_repeated_triples']:,} filas)"
            )
        elif "duplicate_pk_keys" in info and info["duplicate_pk_keys"] > 0:
            print(
                f"  - {tbl}: {info['duplicate_pk_keys']:,} llaves duplicadas "
                f"(conflicto={info['has_conflicting_pk_duplicates']})"
            )

    fac_det = rec["facturas_vs_detalle"]
    print("\n2. Reconciliación Facturas vs Detalle:")
    print(
        f"  - Facturas: {fac_det['total_facturas']:,} | Diferencias > {RECONCILIATION_TOLERANCE}: "
        f"{fac_det['mismatch_gt_tolerance']:,} | Sin id_orden: {fac_det['facturas_sin_id_orden']:,} "
        f"({fac_det['lineas_sin_id_orden']:,} líneas)"
    )

    fks = kdv["orphan_foreign_keys"]
    print("\n3. Anomalías de llaves, fechas y huérfanos:")
    print(
        f"  - ordenes_compra.id_orden con espacios: "
        f"{kdv['id_orden_formats']['ordenes_compra']['whitespace_anomalies']} | "
        f"fecha_orden inválida: {kdv['dates']['ordenes_compra.fecha_orden']['invalid_count']}"
    )
    print(
        f"  - detalle_facturas -> ordenes_compra sin normalizar vs normalizado: "
        f"{fks['detalle_facturas_missing_orden_raw']} -> {fks['detalle_facturas_missing_orden_normalized']}"
    )
    print(
        f"  - Proveedores huérfanos: órdenes={fks['ordenes_missing_proveedor']} | "
        f"facturas={fks['facturas_missing_proveedor']}"
    )
    print(
        f"  - Cobertura histórica: {tmp['order_coverage']['distinct_orders_in_incidencias']:,} órdenes "
        f"etiquetadas (Ene–Sep) | {tmp['order_coverage']['orders_without_historical_label']:,} "
        f"órdenes sin etiqueta (Oct–Nov + fecha inválida)"
    )


def main(argv: list[str] | None = None) -> int:
    """Punto de entrada CLI para ejecutar la auditoría completa y guardar JSON."""
    parser = argparse.ArgumentParser(description="Auditoría de datos — Operación Centinela")
    parser.add_argument(
        "--data-dir", type=Path, default=DEFAULT_DATA_DIR, help="Carpeta con los 10 CSV fuente"
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=DOCS_DIR / "audit_summary.json",
        help="Ruta de salida para el reporte JSON",
    )
    args = parser.parse_args(argv)
    report = run_full_audit(data_dir=args.data_dir, output_path=args.output)
    print_audit_summary(report)
    print(f"\nReporte guardado en: {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
