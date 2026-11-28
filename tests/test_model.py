"""Pruebas unitarias y de integración para el modelo de priorización (`src.model`)."""

from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd
import pytest

from src.config import OUTPUTS_DIR
from src.model import (
    INCIDENT_CLASSES,
    MODEL_FEATURES,
    MultinomialLogReg,
    PLANTILLA_COLUMNS,
    build_feature_matrix,
    compute_hybrid_priority,
    run_model_validation_and_scoring,
)


def _make_synthetic_abt(n_rows: int = 200, seed: int = 42) -> pd.DataFrame:
    """Construye una ABT sintética con señales claras para pruebas unitarias del modelo."""
    rng = np.random.default_rng(seed)
    idx = np.arange(n_rows)

    tipo = np.array(["SIN_INCIDENCIA"] * n_rows, dtype=object)
    tipo[idx % 5 == 0] = "RECEPCION_INCOMPLETA"
    tipo[idx % 10 == 1] = "SOBREFACTURACION"
    tipo[idx % 7 == 2] = "REGISTRO_TARDIO"

    ratio_rec = np.where(tipo == "RECEPCION_INCOMPLETA", 0.30, 1.0)
    ratio_fac = np.where(tipo == "SOBREFACTURACION", 1.65, 0.40)
    estado = np.where(tipo == "REGISTRO_TARDIO", "ABIERTA", "CERRADA")

    return pd.DataFrame(
        {
            "id_orden": [f"OC{i:08d}" for i in range(n_rows)],
            "estado_orden": estado,
            "moneda": np.where(idx % 3 == 0, "USD", "COP"),
            "valor_pedido_total": rng.uniform(1e6, 5e8, size=n_rows),
            "ratio_recepcion_cantidad": ratio_rec,
            "flag_sin_recepcion": (ratio_rec == 0).astype(int),
            "pct_posiciones_incompletas": np.where(ratio_rec < 0.6, 0.5, 0.0),
            "flag_con_factura": (ratio_fac > 0).astype(int),
            "ratio_facturado_valor": ratio_fac,
            "flag_sobrefacturacion_cantidad": (tipo == "SOBREFACTURACION").astype(int),
            "flag_facturado_sin_recepcion": np.zeros(n_rows, dtype=int),
            "flag_descuadre_contable": (idx == 3).astype(int),
            "n_reversos_contables": (idx == 3).astype(int),
            "n_facturas_cruce_mes_doc_reg": (tipo == "SOBREFACTURACION").astype(int),
            "flag_recepcion_mes_distinto": np.ones(n_rows, dtype=int),
            "max_dias_atraso_recepcion": np.where(tipo == "REGISTRO_TARDIO", 25.0, 5.0),
            "n_posiciones_rec_no_admitida": np.zeros(n_rows, dtype=int),
            "flag_proveedor_huerfano": (idx == 4).astype(int),
            "flag_proveedor_bloqueado": np.zeros(n_rows, dtype=int),
            "percentil_valor_moneda": rng.uniform(0.0, 1.0, size=n_rows),
            "flag_fecha_orden_invalida": (idx == 6).astype(int),
            "flag_recepcion_negativa": np.zeros(n_rows, dtype=int),
            "flag_id_orden_espacios": np.zeros(n_rows, dtype=int),
            "target_tuvo_incidencia": (tipo != "SIN_INCIDENCIA").astype(int),
            "target_tipo_incidencia": tipo,
            "fecha_cierre_incidencia": ["2026-06-01"] * n_rows,  # columna extra ignorada
        }
    )


def test_feature_matrix_no_nans_and_zero_leakage() -> None:
    """Verifica que la matriz de variables tiene exactamente 22 features, float64 y 0 NaNs."""
    df = _make_synthetic_abt(n_rows=30)
    df.loc[0, "ratio_recepcion_cantidad"] = np.nan
    df.loc[1, "max_dias_atraso_recepcion"] = np.nan

    x_df = build_feature_matrix(df)
    assert tuple(x_df.columns) == MODEL_FEATURES
    assert len(x_df.columns) == 22
    assert all(dtype == np.float64 for dtype in x_df.dtypes)
    assert np.isfinite(x_df.to_numpy()).all()
    assert "fecha_cierre_incidencia" not in x_df.columns
    assert not any(c.startswith("target_") for c in x_df.columns)


def test_multinomial_and_hybrid_scoring_contract() -> None:
    """Valida convergencia multinomial, probabilidades que suman 1 y reglas de explicación."""
    df = _make_synthetic_abt(n_rows=200)
    x = build_feature_matrix(df).to_numpy()
    cls_map = {name: i for i, name in enumerate(INCIDENT_CLASSES)}
    y_cls = df["target_tipo_incidencia"].map(cls_map).to_numpy(dtype=int)

    model = MultinomialLogReg(l2_penalty=2.0).fit(x, y_cls)
    probs = model.predict_proba(x)
    assert probs.shape == (200, 4)
    assert np.allclose(probs.sum(axis=1), 1.0, atol=1e-6)

    scored = compute_hybrid_priority(df, probs, fecha_generacion="2026-11-27")
    assert tuple(scored.columns[:6]) == PLANTILLA_COLUMNS
    assert scored["puntaje_prioridad"].between(0.0, 100.0).all()
    assert set(scored["nivel_prioridad"]).issubset({"CRITICA", "ALTA", "MEDIA", "BAJA"})
    assert scored["explicacion_para_negocio"].str.len().min() > 40
    assert not scored["explicacion_para_negocio"].str.contains(r"[;,]").any()

    # Verifica alertas determinísticas sobre filas plantadas
    row_descuadre = scored.loc[scored["id_orden"] == "OC00000003"].iloc[0]
    row_fecha_inv = scored.loc[scored["id_orden"] == "OC00000006"].iloc[0]
    assert row_descuadre["razon_principal"] == "DESCUADRE_CONTABLE"
    assert row_fecha_inv["razon_principal"] == "ANOMALIA_CALIDAD_DATO"


def test_real_oot_model_validation_and_output_contract(tmp_path: Path) -> None:
    """Evalúa OOT real (Ago–Sep 2026) y valida el contrato completo de `resultado_priorizacion.csv`."""
    abt_path = OUTPUTS_DIR / "abt_ordenes.parquet"
    if not abt_path.exists():
        pytest.skip("outputs/abt_ordenes.parquet no existe; ejecutar src.etl primero.")

    out_csv = tmp_path / "resultado_priorizacion.csv"
    out_json = tmp_path / "model_eval.json"
    report = run_model_validation_and_scoring(
        abt_path=abt_path,
        output_csv_path=out_csv,
        metrics_report_path=out_json,
        as_of_date="2026-11-27",
    )

    oot = report["oot_validation"]["models_comparison"]
    per_cls = report["oot_validation"]["multinomial_per_class_oot"]
    assert oot["baseline_riesgo_maestro"]["roc_auc"] < 0.52
    assert oot["hibrido_final"]["roc_auc"] > 0.66
    assert oot["hibrido_final"]["alta_severity_recall_at_10pct"] >= 0.95
    assert per_cls["SOBREFACTURACION"]["roc_auc"] > 0.98
    assert per_cls["RECEPCION_INCOMPLETA"]["roc_auc"] > 0.90

    assert out_csv.read_bytes().startswith(b"\xef\xbb\xbf")
    res = pd.read_csv(out_csv)
    assert len(res) == 27_184
    assert res["id_orden"].nunique() == 27_184
    assert res["puntaje_prioridad"].is_monotonic_decreasing
    assert set(res["nivel_prioridad"]).issubset({"CRITICA", "ALTA", "MEDIA", "BAJA"})
    assert not res["explicacion_para_negocio"].str.contains(r"[;,]").any()
    for col in PLANTILLA_COLUMNS:
        assert not res[col].isna().any()

    spot = res.set_index("id_orden")
    assert spot.loc["OC00000334", "razon_principal"] == "ANOMALIA_CALIDAD_DATO"
    assert "OC00000445" in spot.index
