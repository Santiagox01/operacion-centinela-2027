"""Pruebas unitarias, negativas y de integración para el flujo ETL SQL/DuckDB (`src.etl`)."""

from __future__ import annotations

import csv
from pathlib import Path

import duckdb
import pytest

from src.config import DEFAULT_DATA_DIR
from src.etl import (
    build_analytical_tables,
    load_raw_temp_tables,
    run_etl,
    validate_reconciliation,
)


def _write_csv(path: Path, headers: list[str], rows: list[list[object]]) -> None:
    """Escribe un archivo CSV UTF-8 para las pruebas sintéticas del ETL."""
    with path.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.writer(fh)
        writer.writerow(headers)
        writer.writerows(rows)


def _create_synthetic_etl_dataset(base_dir: Path) -> None:
    """Crea un conjunto mínimo de 10 CSV con duplicados PK, líneas fraccionadas y fuga."""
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
            ["P0000002", "Prov 2", "", "PYME", "2024-05-01", "BLOQUEADO", "ALTO"],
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
            ["R000000001", "OC00000001", 10, "2026-01-20", 2.0, "U00001", "REGISTRADA"],
            ["R000000002", "OC00000002", 10, "2026-10-28", -1.0, "U00001", "REGISTRADA"],
        ],
    )
    _write_csv(
        base_dir / "facturas.csv",
        ["id_factura", "id_proveedor", "fecha_documento", "fecha_registro", "moneda", "valor_factura", "estado_factura", "fecha_carga_sistema"],
        [
            ["F000000001", "P0000002", "2026-10-25", "2026-11-02", "USD", 250.0, "PAGADA", "2026-11-05"],
            ["F000000002", "P9999999", "2026-10-28", "2026-10-29", "COP", 50.0, "ANULADA", "2026-10-30"],
        ],
    )
    _write_csv(
        base_dir / "detalle_facturas.csv",
        ["id_factura", "id_orden", "posicion", "valor_linea", "cantidad_facturada"],
        [
            ["F000000001", "OC00000002", "10.0", 125.0, 2.5],
            ["F000000001", "OC00000002", "10.0", 125.0, 2.5],
            ["F000000002", "", "", 50.0, 1.0],
        ],
    )
    _write_csv(
        base_dir / "movimientos_contables.csv",
        ["id_movimiento", "documento_contable", "id_factura", "fecha_contabilizacion", "cuenta_contable", "importe", "tipo_movimiento", "referencia_movimiento", "fecha_extraccion"],
        [
            ["M0000000001", "DOC001", "F000000001", "2026-11-02", "240800", 250.0, "REGISTRO", "", "2026-11-25"],
            ["M0000000002", "DOC002", "F000000002", "2026-10-29", "240800", 50.0, "REGISTRO", "", "2026-11-25"],
            ["M0000000003", "REV002", "F000000002", "2026-10-30", "240800", -50.0, "REVERSO", "M0000000002", "2026-11-25"],
            ["M0000000004", "REC002", "F000000002", "2026-10-31", "240800", 50.0, "RECONTABILIZACION", "M0000000003", "2026-11-25"],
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


def test_synthetic_etl_builds_and_reconciles(tmp_path: Path) -> None:
    """Verifica que el ETL sintético construye la ABT, normaliza llaves y pasa los 8 controles."""
    data_dir = tmp_path / "datos"
    out_dir = tmp_path / "outputs"
    data_dir.mkdir()
    _create_synthetic_etl_dataset(data_dir)

    report = run_etl(data_dir=data_dir, output_dir=out_dir, report_path=tmp_path / "rec.json")
    assert report["reconciliation"]["all_passed"] is True
    assert (out_dir / "abt_ordenes.parquet").exists()
    assert (out_dir / "facturas_sin_orden.csv").exists()

    con = duckdb.connect()
    pq_path = str((out_dir / "abt_ordenes.parquet").resolve()).replace("'", "''")
    rows = con.execute(
        f"""
        SELECT id_orden, cohorte, flag_id_orden_espacios, flag_fecha_orden_invalida,
               flag_recepcion_negativa, flag_sobrefacturacion_valor,
               valor_facturado_total, target_tuvo_incidencia
        FROM read_parquet('{pq_path}')
        ORDER BY id_orden
        """
    ).fetchall()
    assert len(rows) == 3
    # OC00000001: histórico Ene-Sep, 1 incidencia
    assert rows[0][0] == "OC00000001"
    assert rows[0][1] == "HISTORICO_ENE_SEP"
    assert rows[0][7] == 1
    # OC00000002: normalizada desde ' OC00000002', recibe 2 líneas idénticas de factura = 250.0
    assert rows[1][0] == "OC00000002"
    assert rows[1][1] == "CIERRE_OCT_NOV"
    assert rows[1][2] == 1
    assert rows[1][4] == 1
    assert rows[1][5] == 1
    assert rows[1][6] == pytest.approx(250.0)
    assert rows[1][7] is None
    # OC00000003: fecha inválida pasa a cierre para revisión
    assert rows[2][0] == "OC00000003"
    assert rows[2][1] == "CIERRE_OCT_NOV"
    assert rows[2][3] == 1


def test_reconciliation_detects_leakage_column_and_amount_inflation(tmp_path: Path) -> None:
    """Comprueba que los controles fallan ante fuga temporal o alteración de importes."""
    data_dir = tmp_path / "datos"
    data_dir.mkdir()
    _create_synthetic_etl_dataset(data_dir)

    con = duckdb.connect()
    load_raw_temp_tables(con, data_dir=data_dir)
    build_analytical_tables(con)
    assert validate_reconciliation(con)["all_passed"] is True

    # Escenario 1: inyectar columna prohibida de leakage
    con.execute("ALTER TABLE abt_ordenes ADD COLUMN fecha_cierre_incidencia DATE")
    with pytest.raises(ValueError, match="anti_leakage_schema"):
        validate_reconciliation(con)

    # Restaurar y probar Escenario 2: inflar valor_pedido_total simulando mal JOIN
    build_analytical_tables(con)
    con.execute("UPDATE abt_ordenes SET valor_pedido_total = valor_pedido_total + 100.0 WHERE id_orden = 'OC00000001'")
    with pytest.raises(ValueError, match="valor_pedido_reconciliation"):
        validate_reconciliation(con)
    con.close()


def test_real_dataset_etl_reconciles_full_volume(tmp_path: Path) -> None:
    """Valida el ETL completo sobre los 1,320,698 registros reales y casos borde conocidos."""
    if not DEFAULT_DATA_DIR.exists():
        pytest.skip("Paquete_Candidatos/datos no disponible en el entorno actual.")

    out_dir = tmp_path / "outputs"
    report = run_etl(data_dir=DEFAULT_DATA_DIR, output_dir=out_dir)
    rec = report["reconciliation"]
    assert rec["all_passed"] is True
    assert rec["summary"]["abt_rows"] == 150_000
    assert rec["summary"]["cohorte_historico_ene_sep"] == 122_816
    assert rec["summary"]["cohorte_cierre_oct_nov"] == 27_184
    assert rec["summary"]["facturas_sin_orden"] == 1_200

    con = duckdb.connect()
    pq_path = str((out_dir / "abt_ordenes.parquet").resolve()).replace("'", "''")
    spot = {
        r[0]: r
        for r in con.execute(
            f"""
            SELECT id_orden, cohorte, flag_id_orden_espacios, flag_fecha_orden_invalida,
                   flag_recepcion_negativa, flag_target_imputado, target_tuvo_incidencia
            FROM read_parquet('{pq_path}')
            WHERE id_orden IN ('OC00000445', 'OC00000334', 'OC00000036', 'OC00000067')
            """
        ).fetchall()
    }
    assert spot["OC00000445"][2] == 1  # espacio inicial normalizado
    assert spot["OC00000334"][1] == "CIERRE_OCT_NOV" and spot["OC00000334"][3] == 1  # fecha 2026-13-05
    assert spot["OC00000036"][4] == 1  # recepción negativa -2.0
    assert spot["OC00000067"][5] == 1 and spot["OC00000067"][6] == 0  # target nulo imputado a 0
    con.close()
