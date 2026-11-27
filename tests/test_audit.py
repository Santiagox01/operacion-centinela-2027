"""Pruebas unitarias y de integración para el módulo de auditoría de datos (`src.audit`)."""

from __future__ import annotations

import csv
from pathlib import Path

import pytest

from src.audit import run_full_audit
from src.config import DEFAULT_DATA_DIR


def _write_csv(path: Path, headers: list[str], rows: list[list[object]]) -> None:
    """Escribe un archivo CSV UTF-8 con encabezado y filas para pruebas sintéticas."""
    with path.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.writer(fh)
        writer.writerow(headers)
        writer.writerows(rows)


def _create_synthetic_dataset(base_dir: Path) -> None:
    """Genera un mini-paquete sintético de 10 CSV con defectos controlados conocidos."""
    _write_csv(
        base_dir / "catalogo_cuentas.csv",
        ["cuenta_contable", "nombre_cuenta", "tipo_cuenta", "naturaleza", "admite_recepcion"],
        [
            ["510100", "Servicios profesionales", "GASTO", "SERVICIO", 1],
            ["140100", "Inventarios", "ACTIVO", "BIEN", 0],
        ],
    )
    _write_csv(
        base_dir / "usuarios_areas.csv",
        ["id_usuario", "area_id", "area_nombre", "nivel_experiencia", "activo"],
        [["U00001", "A001", "Compras", "EXPERTO", 1]],
    )
    _write_csv(
        base_dir / "proveedores.csv",
        ["id_proveedor", "nombre_proveedor", "pais", "segmento", "fecha_alta", "estado", "riesgo_maestro"],
        [
            ["P0000001", "Prov 1", "CO", "CORPORATIVO", "2022-01-01", "ACTIVO", "BAJO"],
            ["P0000001", "Prov 1", "CO", "CORPORATIVO", "2022-01-01", "ACTIVO", "BAJO"],
            ["P0000002", "Prov 2", "", "PYME", "2024-05-01", "ACTIVO", "MEDIO"],
        ],
    )
    _write_csv(
        base_dir / "ordenes_compra.csv",
        ["id_orden", "fecha_orden", "id_proveedor", "id_usuario_solicitante", "moneda", "estado_orden", "sociedad"],
        [
            ["OC00000001", "2026-01-15", "P0000001", "U00001", "COP", "CERRADA", "1000"],
            [" OC00000002", "2026-10-20", "P0000002", "U00001", "USD", "ABIERTA", "1100"],
            ["OC00000003", "2026-13-05", "P9999999", "U00001", "COP", "CERRADA", "1000"],
        ],
    )
    _write_csv(
        base_dir / "posiciones_orden.csv",
        ["id_orden", "posicion", "cuenta_contable", "cantidad_pedida", "valor_unitario", "valor_posicion", "centro_costo", "fecha_entrega_prevista"],
        [
            ["OC00000001", 10, "510100", 2, 100.0, 200.0, "CC001", "2026-01-25"],
            ["OC00000001", 10, "510100", 2, 100.0, 200.0, "CC001", "2026-01-25"],
            ["OC00000002", 10, "140100", 4, 50.0, 200.0, "CC002", "2026-10-30"],
            ["OC00000003", 10, "510100", 1, 80.0, 80.0, "CC001", "2026-06-01"],
        ],
    )
    _write_csv(
        base_dir / "recepciones.csv",
        ["id_recepcion", "id_orden", "posicion", "fecha_recepcion", "cantidad_recibida", "usuario_recepcion", "estado_recepcion"],
        [
            ["R000000001", "OC00000001", 10, "2026-01-20", 2.0, "U00001", "REGISTRADA"],
            ["R000000002", "OC00000002", 10, "2026-10-28", -1.0, "U00001", "REGISTRADA"],
        ],
    )
    _write_csv(
        base_dir / "facturas.csv",
        ["id_factura", "id_proveedor", "fecha_documento", "fecha_registro", "moneda", "valor_factura", "estado_factura", "fecha_carga_sistema"],
        [
            ["F000000001", "P0000002", "2026-10-25", "2026-10-26", "USD", 200.0, "PAGADA", "2026-10-27"],
            ["F000000002", "P9999999", "2026-10-28", "2026-10-29", "COP", 50.0, "ANULADA", "2026-10-28"],
        ],
    )
    _write_csv(
        base_dir / "detalle_facturas.csv",
        ["id_factura", "id_orden", "posicion", "valor_linea", "cantidad_facturada"],
        [
            ["F000000001", "OC00000002", "10.0", 100.0, 2.0],
            ["F000000001", "OC00000002", "10.0", 100.0, 2.0],
            ["F000000002", "", "", 50.0, 1.0],
        ],
    )
    _write_csv(
        base_dir / "movimientos_contables.csv",
        ["id_movimiento", "documento_contable", "id_factura", "fecha_contabilizacion", "cuenta_contable", "importe", "tipo_movimiento", "referencia_movimiento", "fecha_extraccion"],
        [
            ["M0000000001", "DOC001", "F000000001", "2026-10-26", "240800", 200.0, "REGISTRO", "", "2026-11-10"],
            ["M0000000002", "DOC002", "F000000002", "2026-10-29", "240800", 50.0, "REGISTRO", "", "2026-11-12"],
            ["M0000000003", "REV002", "F000000002", "2026-10-30", "240800", -50.0, "REVERSO", "M0000000002", "2026-11-12"],
        ],
    )
    _write_csv(
        base_dir / "incidencias_historicas.csv",
        ["id_orden", "tuvo_incidencia", "tipo_incidencia", "severidad", "estado_gestion", "fecha_cierre_incidencia"],
        [
            ["OC00000001", "1.0", "REGISTRO_TARDIO", "MEDIA", "CERRADA", "2026-02-01"],
            ["OC00000001", "1.0", "REGISTRO_TARDIO", "MEDIA", "CERRADA", "2026-02-01"],
        ],
    )


def test_synthetic_audit_detects_planted_defects(tmp_path: Path) -> None:
    """Verifica con datos sintéticos controlados que la auditoría detecta cada defecto esperado."""
    _create_synthetic_dataset(tmp_path)
    out_json = tmp_path / "audit.json"
    report = run_full_audit(data_dir=tmp_path, output_path=out_json)

    assert out_json.exists()
    assert report["metadata"]["table_count"] == 10
    assert report["metadata"]["total_rows"] == 25

    dups = report["duplicates"]
    assert dups["proveedores"]["duplicate_pk_keys"] == 1
    assert dups["proveedores"]["has_conflicting_pk_duplicates"] is False
    assert dups["posiciones_orden"]["duplicate_pk_keys"] == 1
    assert dups["incidencias_historicas"]["duplicate_pk_keys"] == 1
    assert dups["detalle_facturas_repeated_triples"]["repeated_triples"] == 1

    kdv = report["keys_dates_and_values"]
    assert kdv["id_orden_formats"]["ordenes_compra"]["whitespace_anomalies"] == 1
    assert kdv["dates"]["ordenes_compra.fecha_orden"]["invalid_count"] == 1
    assert kdv["numerics"]["recepciones.cantidad_recibida"]["negative_count"] == 1

    fks = kdv["orphan_foreign_keys"]
    assert fks["ordenes_missing_proveedor"] == [{"id_proveedor": "P9999999", "count": 1}]
    assert fks["facturas_missing_proveedor"] == [{"id_proveedor": "P9999999", "count": 1}]
    assert fks["detalle_facturas_missing_orden_raw"] == 2
    assert fks["detalle_facturas_missing_orden_normalized"] == 0

    fac_det = report["reconciliations_and_cardinality"]["facturas_vs_detalle"]
    assert fac_det["mismatch_gt_tolerance"] == 0
    assert fac_det["facturas_sin_id_orden"] == 1

    cov = report["temporal_and_leakage"]["order_coverage"]
    assert cov["distinct_orders_in_incidencias"] == 1
    assert cov["orders_without_historical_label"] == 2


@pytest.fixture(scope="module")
def real_audit_report() -> dict:
    """Ejecuta una única auditoría sobre los 1,32M registros reales si la carpeta existe."""
    if not DEFAULT_DATA_DIR.exists():
        pytest.skip("Paquete_Candidatos/datos no disponible en el entorno actual.")
    return run_full_audit(data_dir=DEFAULT_DATA_DIR)


def test_real_dataset_row_counts(real_audit_report: dict) -> None:
    """Valida el conteo exacto de las 10 fuentes sobre el volumen completo."""
    assert real_audit_report["metadata"]["total_rows"] == 1_320_698
    assert real_audit_report["row_counts"] == {
        "catalogo_cuentas": 10,
        "detalle_facturas": 130_862,
        "facturas": 75_000,
        "incidencias_historicas": 123_316,
        "movimientos_contables": 83_810,
        "ordenes_compra": 150_000,
        "posiciones_orden": 383_775,
        "proveedores": 8_001,
        "recepciones": 365_424,
        "usuarios_areas": 500,
    }


def test_real_dataset_pk_duplicates_and_detalle_reconciliation(real_audit_report: dict) -> None:
    """Comprueba duplicados exactos de PK y reconciliación perfecta de facturas vs detalle."""
    dups = real_audit_report["duplicates"]
    assert dups["proveedores"]["duplicate_pk_keys"] == 1
    assert dups["proveedores"]["has_conflicting_pk_duplicates"] is False
    assert dups["posiciones_orden"]["duplicate_pk_keys"] == 250
    assert dups["posiciones_orden"]["has_conflicting_pk_duplicates"] is False
    assert dups["recepciones"]["duplicate_pk_keys"] == 300
    assert dups["recepciones"]["has_conflicting_pk_duplicates"] is False
    assert dups["incidencias_historicas"]["duplicate_pk_keys"] == 500
    assert dups["incidencias_historicas"]["has_conflicting_pk_duplicates"] is False
    assert dups["detalle_facturas"]["exact_full_row_duplicates"] == 18_243

    rec = real_audit_report["reconciliations_and_cardinality"]
    assert rec["posiciones_math"]["mismatches_gt_tolerance"] == 0
    assert rec["facturas_vs_detalle"]["mismatch_gt_tolerance"] == 0
    assert rec["facturas_vs_detalle"]["facturas_sin_id_orden"] == 1_200
    assert rec["facturas_vs_detalle"]["lineas_sin_id_orden"] == 2_094
    assert rec["invoice_order_cardinality"]["currency_mismatches"] == 0
    assert rec["invoice_order_cardinality"]["provider_mismatches"] == 0


def test_real_dataset_key_date_and_fk_anomalies(real_audit_report: dict) -> None:
    """Verifica las anomalías de formato, fechas, cantidades negativas y llaves huérfanas."""
    kdv = real_audit_report["keys_dates_and_values"]
    assert kdv["id_orden_formats"]["ordenes_compra"]["whitespace_anomalies"] == 1
    assert kdv["dates"]["ordenes_compra.fecha_orden"]["invalid_count"] == 1
    assert kdv["numerics"]["recepciones.cantidad_recibida"]["negative_count"] == 1

    fks = kdv["orphan_foreign_keys"]
    assert fks["ordenes_missing_proveedor"] == [{"id_proveedor": "P9999999", "count": 40}]
    assert fks["facturas_missing_proveedor"] == [{"id_proveedor": "P9999999", "count": 23}]
    assert fks["detalle_facturas_missing_orden_raw"] == 3
    assert fks["detalle_facturas_missing_orden_normalized"] == 0


def test_real_dataset_temporal_coverage_and_leakage(real_audit_report: dict) -> None:
    """Confirma que solo Ene–Sep 2026 tiene etiqueta histórica y Oct–Nov carece de etiqueta."""
    cov = real_audit_report["temporal_and_leakage"]["order_coverage"]
    assert cov["distinct_orders_in_incidencias"] == 122_816
    assert cov["orders_without_historical_label"] == 27_184
    labeled_months = [m["ym"] for m in cov["monthly_breakdown"] if m["n_with_hist"] > 0]
    unlabeled_months = [m["ym"] for m in cov["monthly_breakdown"] if m["n_with_hist"] == 0]
    assert labeled_months == [f"2026-0{m}" for m in range(1, 10)]
    assert unlabeled_months == ["2026-10", "2026-11", "INVALID:2026-13-05"]
