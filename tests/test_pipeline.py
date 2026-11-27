"""Pruebas de extremo a extremo (E2E) para el orquestador completo (`src.pipeline`)."""

from __future__ import annotations

import csv
from pathlib import Path

import pandas as pd

from src.model import PLANTILLA_COLUMNS
from src.pipeline import run_pipeline


def _write_csv(path: Path, headers: list[str], rows: list[list[object]]) -> None:
    """Escribe un archivo CSV UTF-8 para las pruebas E2E sintéticas."""
    with path.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.writer(fh)
        writer.writerow(headers)
        writer.writerows(rows)


def _create_synthetic_e2e_package(base_dir: Path) -> None:
    """Genera 120 órdenes sintéticas distribuidas en train, OOT val y cohorte cierre."""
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
        [["U00001", "A001", "Finanzas", "EXPERTO", 1]],
    )
    _write_csv(
        base_dir / "proveedores.csv",
        ["id_proveedor", "nombre_proveedor", "pais", "segmento", "fecha_alta", "estado", "riesgo_maestro"],
        [
            ["P0000001", "Prov 1", "CO", "CORPORATIVO", "2022-01-01", "ACTIVO", "BAJO"],
            ["P0000002", "Prov 2", "US", "PYME", "2023-03-10", "ACTIVO", "ALTO"],
        ],
    )

    ord_rows: list[list[object]] = []
    pos_rows: list[list[object]] = []
    rec_rows: list[list[object]] = []
    fac_rows: list[list[object]] = []
    det_rows: list[list[object]] = []
    mov_rows: list[list[object]] = []
    inc_rows: list[list[object]] = []

    fac_counter = 1
    mov_counter = 1
    rec_counter = 1

    for i in range(1, 121):
        oid = f"OC{i:08d}"
        raw_oid = f" {oid}" if i == 119 else oid  # espacio inicial en cierre

        if i <= 40:
            fecha_ord = "2026-02-15"
            coh = "TRAIN"
        elif i <= 75:
            fecha_ord = "2026-06-15"
            coh = "TRAIN"
        elif i <= 90:
            fecha_ord = "2026-08-15"
            coh = "VAL"
        elif i <= 105:
            fecha_ord = "2026-09-15"
            coh = "VAL"
        elif i <= 113:
            fecha_ord = "2026-10-15"
            coh = "CIERRE"
        elif i <= 119:
            fecha_ord = "2026-11-10"
            coh = "CIERRE"
        else:
            fecha_ord = "2026-13-05"  # fecha inválida en cierre
            coh = "CIERRE"

        # Patrón de clases en todas las cohortes
        mod = i % 10
        if mod == 1:
            tipo, sev, tuvo = "SOBREFACTURACION", "ALTA", "1.0"
            estado_ord = "ABIERTA"
            qty_rec = 10.0
            fac_ratio = 1.60
        elif mod in (2, 3):
            tipo, sev, tuvo = "RECEPCION_INCOMPLETA", "MEDIA", "1.0"
            estado_ord = "ABIERTA" if i % 2 == 0 else "CERRADA"
            qty_rec = 3.0
            fac_ratio = 0.0
        elif mod == 4:
            tipo, sev, tuvo = "REGISTRO_TARDIO", "BAJA", "1.0"
            estado_ord = "ABIERTA"
            qty_rec = 10.0
            fac_ratio = 0.80
        else:
            tipo, sev, tuvo = "SIN_INCIDENCIA", "BAJA", "0.0"
            estado_ord = "CERRADA"
            qty_rec = 10.0
            fac_ratio = 0.90 if i % 3 == 0 else 0.0

        prov_id = "P9999999" if i == 118 else ("P0000001" if i % 2 == 0 else "P0000002")
        ord_rows.append([raw_oid, fecha_ord, prov_id, "U00001", "COP", estado_ord, "1000"])
        pos_rows.append([oid, 10, "510100", 10, 100.0, 1000.0, "CC001", "2026-11-20"])
        if i == 1:
            # Duplicado PK exacto que el ETL debe deduplicar
            pos_rows.append([oid, 10, "510100", 10, 100.0, 1000.0, "CC001", "2026-11-20"])

        rec_rows.append([f"R{rec_counter:09d}", oid, 10, "2026-11-22", qty_rec, "U00001", "REGISTRADA"])
        rec_counter += 1

        if fac_ratio > 0:
            fid = f"F{fac_counter:09d}"
            fac_counter += 1
            val_fac = round(1000.0 * fac_ratio, 2)
            fac_rows.append([fid, prov_id, "2026-11-23", "2026-11-25", "COP", val_fac, "PAGADA", "2026-11-26"])
            det_rows.append([fid, oid, "10.0", val_fac, 10.0 * fac_ratio])
            mov_rows.append([f"M{mov_counter:010d}", f"DOC{mov_counter:06d}", fid, "2026-11-25", "240800", val_fac, "REGISTRO", "", "2026-12-10"])
            mov_counter += 1

        if coh in ("TRAIN", "VAL"):
            cierre_inc = "2026-09-28" if tuvo == "1.0" else ""
            est_gest = "CERRADA" if tuvo == "1.0" else "NO_APLICA"
            inc_rows.append([oid, tuvo, tipo, sev, est_gest, cierre_inc])

    # Factura huérfana sin id_orden para validar reconciliación completa
    fac_rows.append(["F999999999", "P0000001", "2026-11-24", "2026-11-25", "COP", 500.0, "REGISTRADA", "2026-11-26"])
    det_rows.append(["F999999999", "", "", 500.0, 1.0])
    mov_rows.append(["M9999999999", "DOC999999", "F999999999", "2026-11-25", "240800", 500.0, "REGISTRO", "", "2026-12-10"])

    _write_csv(base_dir / "ordenes_compra.csv", ["id_orden", "fecha_orden", "id_proveedor", "id_usuario_solicitante", "moneda", "estado_orden", "sociedad"], ord_rows)
    _write_csv(base_dir / "posiciones_orden.csv", ["id_orden", "posicion", "cuenta_contable", "cantidad_pedida", "valor_unitario", "valor_posicion", "centro_costo", "fecha_entrega_prevista"], pos_rows)
    _write_csv(base_dir / "recepciones.csv", ["id_recepcion", "id_orden", "posicion", "fecha_recepcion", "cantidad_recibida", "usuario_recepcion", "estado_recepcion"], rec_rows)
    _write_csv(base_dir / "facturas.csv", ["id_factura", "id_proveedor", "fecha_documento", "fecha_registro", "moneda", "valor_factura", "estado_factura", "fecha_carga_sistema"], fac_rows)
    _write_csv(base_dir / "detalle_facturas.csv", ["id_factura", "id_orden", "posicion", "valor_linea", "cantidad_facturada"], det_rows)
    _write_csv(base_dir / "movimientos_contables.csv", ["id_movimiento", "documento_contable", "id_factura", "fecha_contabilizacion", "cuenta_contable", "importe", "tipo_movimiento", "referencia_movimiento", "fecha_extraccion"], mov_rows)
    _write_csv(base_dir / "incidencias_historicas.csv", ["id_orden", "tuvo_incidencia", "tipo_incidencia", "severidad", "estado_gestion", "fecha_cierre_incidencia"], inc_rows)


def test_end_to_end_pipeline_synthetic(tmp_path: Path) -> None:
    """Valida el flujo completo desde los 10 CSV hasta `resultado_priorizacion.csv`."""
    data_dir = tmp_path / "datos"
    out_dir = tmp_path / "outputs"
    docs_dir = tmp_path / "docs"
    data_dir.mkdir()
    _create_synthetic_e2e_package(data_dir)

    benchmark = run_pipeline(
        data_dir=data_dir,
        output_dir=out_dir,
        docs_dir=docs_dir,
        as_of_date="2026-11-27",
        skip_audit=False,
    )

    assert benchmark["reconciliation_passed"] is True
    assert [s["stage"] for s in benchmark["stages"]] == [
        "1_audit",
        "2_etl_sql_duckdb",
        "3_model_and_scoring",
    ]
    for path in (
        docs_dir / "audit_summary.json",
        docs_dir / "reconciliation_report.json",
        docs_dir / "model_evaluation.json",
        docs_dir / "pipeline_benchmark.json",
        out_dir / "abt_ordenes.parquet",
        out_dir / "facturas_sin_orden.csv",
        out_dir / "resultado_priorizacion.csv",
    ):
        assert path.exists()

    res = pd.read_csv(out_dir / "resultado_priorizacion.csv")
    assert len(res) == 15  # 106-120 son las 15 órdenes de cierre
    assert res["id_orden"].nunique() == 15
    for col in PLANTILLA_COLUMNS:
        assert not res[col].isna().any()
    assert res.set_index("id_orden").loc["OC00000120", "razon_principal"] == "ANOMALIA_CALIDAD_DATO"


def test_end_to_end_pipeline_skip_audit_synthetic(tmp_path: Path) -> None:
    """Comprueba que `--skip-audit` omite la auditoría inicial sin afectar ETL ni scoring."""
    data_dir = tmp_path / "datos"
    out_dir = tmp_path / "outputs"
    docs_dir = tmp_path / "docs"
    data_dir.mkdir()
    _create_synthetic_e2e_package(data_dir)

    benchmark = run_pipeline(
        data_dir=data_dir,
        output_dir=out_dir,
        docs_dir=docs_dir,
        as_of_date="2026-11-27",
        skip_audit=True,
    )
    assert not (docs_dir / "audit_summary.json").exists()
    assert [s["stage"] for s in benchmark["stages"]] == [
        "2_etl_sql_duckdb",
        "3_model_and_scoring",
    ]
    assert len(pd.read_csv(out_dir / "resultado_priorizacion.csv")) == 15
