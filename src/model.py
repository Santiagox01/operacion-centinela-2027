"""Modelo explicable de priorización de operaciones antes del cierre (Paso 4).

Implementa un enfoque híbrido auditado sobre la tabla analítica `abt_ordenes`:
1. Regresión Logística Multinomial L2 (4 clases: SIN_INCIDENCIA, REGISTRO_TARDIO,
   RECEPCION_INCOMPLETA y SOBREFACTURACION) implementada con NumPy + SciPy L-BFGS-B.
2. Capa determinística de severidad, materialidad adimensional por moneda
   (`percentil_valor_moneda`) y controles duros contables/calidad.
3. Validación estricta fuera de tiempo (*out-of-time*): entrena en Ene–Jul 2026
   y evalúa en Ago–Sep 2026 contra baseline (`riesgo_maestro`), reglas puras y
   regresión logística binaria, antes de reentrenar en Ene–Sep para puntuar
   la cohorte vigente de cierre (`CIERRE_OCT_NOV`, 27,184 órdenes).
"""

from __future__ import annotations

import argparse
import json
import os
import time
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any

import duckdb
import numpy as np
import pandas as pd
import psutil
from scipy.optimize import minimize
from scipy.special import expit, logsumexp, softmax

from src.config import DOCS_DIR, FORBIDDEN_ABT_COLUMNS, OUTPUTS_DIR

INCIDENT_CLASSES: tuple[str, ...] = (
    "SIN_INCIDENCIA",
    "REGISTRO_TARDIO",
    "RECEPCION_INCOMPLETA",
    "SOBREFACTURACION",
)

PRIORITY_THRESHOLDS: dict[str, float] = {
    "CRITICA": 45.0,
    "ALTA": 28.0,
    "MEDIA": 16.0,
}

DEFAULT_L2_PENALTY: float = 5.0

# Columnas fuente permitidas de abt_ordenes para construir variables predictoras
SOURCE_ABT_COLUMNS: tuple[str, ...] = (
    "estado_orden",
    "ratio_recepcion_cantidad",
    "flag_sin_recepcion",
    "pct_posiciones_incompletas",
    "flag_con_factura",
    "ratio_facturado_valor",
    "flag_sobrefacturacion_cantidad",
    "flag_facturado_sin_recepcion",
    "flag_descuadre_contable",
    "n_reversos_contables",
    "n_facturas_cruce_mes_doc_reg",
    "flag_recepcion_mes_distinto",
    "max_dias_atraso_recepcion",
    "n_posiciones_rec_no_admitida",
    "flag_proveedor_huerfano",
    "flag_proveedor_bloqueado",
    "percentil_valor_moneda",
)

MODEL_FEATURES: tuple[str, ...] = (
    "is_abierta",
    "is_cancelada",
    "ratio_recepcion_cantidad",
    "flag_rec_lt_60",
    "flag_rec_60_80",
    "flag_sin_recepcion",
    "pct_posiciones_incompletas",
    "flag_con_factura",
    "flag_sobrefact_gt_108",
    "excess_fac_valor",
    "flag_sobrefacturacion_cantidad",
    "flag_facturado_sin_recepcion",
    "flag_sobrefact_x_rec_incompleta",
    "flag_descuadre_contable",
    "has_reverso_contable",
    "flag_cruce_mes_factura",
    "flag_recepcion_mes_distinto",
    "flag_delay_rec_gt_15",
    "flag_rec_no_admitida",
    "flag_proveedor_huerfano",
    "flag_proveedor_bloqueado",
    "percentil_valor_moneda",
)

PLANTILLA_COLUMNS: tuple[str, ...] = (
    "id_orden",
    "puntaje_prioridad",
    "nivel_prioridad",
    "razon_principal",
    "explicacion_para_negocio",
    "fecha_generacion",
)

OUTPUT_COLUMNS: tuple[str, ...] = PLANTILLA_COLUMNS + (
    "prob_incidencia",
    "tipo_riesgo_estimado",
    "moneda",
    "estado_orden",
    "valor_pedido_total",
    "percentil_valor_moneda",
)

# Proyección mínima de columnas desde abt_ordenes.parquet para reducir memoria (~44%)
MODEL_QUERY_COLUMNS: tuple[str, ...] = (
    "id_orden",
    "cohorte",
    "anio_mes_orden",
    "moneda",
    "estado_orden",
    "valor_pedido_total",
    "riesgo_maestro",
    "ratio_recepcion_cantidad",
    "flag_sin_recepcion",
    "pct_posiciones_incompletas",
    "flag_con_factura",
    "ratio_facturado_valor",
    "flag_sobrefacturacion_cantidad",
    "flag_facturado_sin_recepcion",
    "flag_descuadre_contable",
    "n_reversos_contables",
    "n_facturas_cruce_mes_doc_reg",
    "flag_recepcion_mes_distinto",
    "max_dias_atraso_recepcion",
    "n_posiciones_rec_no_admitida",
    "flag_proveedor_huerfano",
    "flag_proveedor_bloqueado",
    "percentil_valor_moneda",
    "flag_fecha_orden_invalida",
    "flag_recepcion_negativa",
    "flag_id_orden_espacios",
    "target_tuvo_incidencia",
    "target_tipo_incidencia",
    "target_severidad",
)


def _assert_no_leakage_sources() -> None:
    """Verifica que ninguna columna fuente del modelo pertenezca a columnas prohibidas o targets."""
    for col in SOURCE_ABT_COLUMNS:
        if col in FORBIDDEN_ABT_COLUMNS or col.startswith("target_"):
            raise ValueError(f"Columna con fuga temporal detectada en predictores: {col}")


def build_feature_matrix(df: pd.DataFrame) -> pd.DataFrame:
    """Construye las 22 variables predictoras sin nulos ni fuga temporal a partir de la ABT."""
    _assert_no_leakage_sources()
    missing = [col for col in SOURCE_ABT_COLUMNS if col not in df.columns]
    if missing:
        raise KeyError(f"Faltan columnas requeridas en la ABT: {missing}")

    ratio_rec = df["ratio_recepcion_cantidad"].astype(float).fillna(0.0)
    ratio_fac = df["ratio_facturado_valor"].astype(float).fillna(0.0)
    estado = df["estado_orden"].astype(str).str.upper().str.strip()

    flag_rec_lt_60 = (ratio_rec < 0.60).astype(float)
    flag_sobrefact_gt_108 = (ratio_fac > 1.08).astype(float)

    features = pd.DataFrame(
        {
            "is_abierta": (estado == "ABIERTA").astype(float),
            "is_cancelada": (estado == "CANCELADA").astype(float),
            "ratio_recepcion_cantidad": ratio_rec.clip(0.0, 2.0),
            "flag_rec_lt_60": flag_rec_lt_60,
            "flag_rec_60_80": ((ratio_rec >= 0.60) & (ratio_rec < 0.80)).astype(float),
            "flag_sin_recepcion": df["flag_sin_recepcion"].astype(float).fillna(0.0),
            "pct_posiciones_incompletas": df["pct_posiciones_incompletas"]
            .astype(float)
            .fillna(0.0)
            .clip(0.0, 1.0),
            "flag_con_factura": df["flag_con_factura"].astype(float).fillna(0.0),
            "flag_sobrefact_gt_108": flag_sobrefact_gt_108,
            "excess_fac_valor": np.maximum(0.0, ratio_fac - 1.0).clip(0.0, 3.0),
            "flag_sobrefacturacion_cantidad": df["flag_sobrefacturacion_cantidad"]
            .astype(float)
            .fillna(0.0),
            "flag_facturado_sin_recepcion": df["flag_facturado_sin_recepcion"]
            .astype(float)
            .fillna(0.0),
            "flag_sobrefact_x_rec_incompleta": flag_sobrefact_gt_108 * flag_rec_lt_60,
            "flag_descuadre_contable": df["flag_descuadre_contable"].astype(float).fillna(0.0),
            "has_reverso_contable": (
                df["n_reversos_contables"].astype(float).fillna(0.0) > 0.0
            ).astype(float),
            "flag_cruce_mes_factura": (
                df["n_facturas_cruce_mes_doc_reg"].astype(float).fillna(0.0) > 0.0
            ).astype(float),
            "flag_recepcion_mes_distinto": df["flag_recepcion_mes_distinto"]
            .astype(float)
            .fillna(0.0),
            "flag_delay_rec_gt_15": (
                df["max_dias_atraso_recepcion"].astype(float).fillna(-999.0) > 15.0
            ).astype(float),
            "flag_rec_no_admitida": (
                df["n_posiciones_rec_no_admitida"].astype(float).fillna(0.0) > 0.0
            ).astype(float),
            "flag_proveedor_huerfano": df["flag_proveedor_huerfano"].astype(float).fillna(0.0),
            "flag_proveedor_bloqueado": df["flag_proveedor_bloqueado"].astype(float).fillna(0.0),
            "percentil_valor_moneda": df["percentil_valor_moneda"]
            .astype(float)
            .fillna(0.5)
            .clip(0.0, 1.0),
        },
        index=df.index,
    )[list(MODEL_FEATURES)].astype(np.float64)

    if not np.isfinite(features.to_numpy()).all():
        raise ValueError("La matriz de características contiene valores NaN o infinitos.")
    return features


@dataclass
class StandardScalerNP:
    """Estandarizador Z-score ligero en NumPy (ajustado solo en entrenamiento)."""

    mean: np.ndarray | None = None
    std: np.ndarray | None = None

    def fit(self, x: np.ndarray) -> StandardScalerNP:
        """Calcula media y desviación estándar por columna evitando división por cero."""
        self.mean = np.mean(x, axis=0)
        raw_std = np.std(x, axis=0)
        self.std = np.where(raw_std < 1e-12, 1.0, raw_std)
        return self

    def transform(self, x: np.ndarray) -> np.ndarray:
        """Aplica la estandarización usando los parámetros ajustados."""
        if self.mean is None or self.std is None:
            raise RuntimeError("StandardScalerNP debe ajustarse antes de transformar.")
        return (x - self.mean) / self.std

    def fit_transform(self, x: np.ndarray) -> np.ndarray:
        """Ajusta y transforma en un solo paso."""
        return self.fit(x).transform(x)


class BinaryLogReg:
    """Regresión logística binaria con regularización L2 optimizada con L-BFGS-B."""

    def __init__(self, l2_penalty: float = DEFAULT_L2_PENALTY) -> None:
        self.l2_penalty = float(l2_penalty)
        self.scaler = StandardScalerNP()
        self.weights: np.ndarray | None = None

    def fit(self, x: np.ndarray, y: np.ndarray) -> BinaryLogReg:
        """Ajusta pesos e intercepto maximizando log-verosimilitud penalizada."""
        x_scaled = self.scaler.fit_transform(np.asarray(x, dtype=np.float64))
        y_arr = np.asarray(y, dtype=np.float64)
        n_samples, n_features = x_scaled.shape
        x_bias = np.hstack([np.ones((n_samples, 1), dtype=np.float64), x_scaled])

        def objective(w: np.ndarray) -> tuple[float, np.ndarray]:
            logits = x_bias @ w
            loss = float(np.mean(np.logaddexp(0.0, logits) - y_arr * logits))
            loss += 0.5 * (self.l2_penalty / n_samples) * float(np.sum(w[1:] ** 2))
            probs = expit(logits)
            grad = (x_bias.T @ (probs - y_arr)) / n_samples
            grad[1:] += (self.l2_penalty / n_samples) * w[1:]
            return loss, grad

        res = minimize(
            objective,
            np.zeros(n_features + 1, dtype=np.float64),
            jac=True,
            method="L-BFGS-B",
        )
        if not res.success:
            raise RuntimeError(f"BinaryLogReg no convergió: {res.message}")
        self.weights = res.x
        return self

    def predict_proba(self, x: np.ndarray) -> np.ndarray:
        """Retorna la probabilidad estimada de la clase positiva."""
        if self.weights is None:
            raise RuntimeError("BinaryLogReg debe entrenarse antes de predecir.")
        x_scaled = self.scaler.transform(np.asarray(x, dtype=np.float64))
        x_bias = np.hstack([np.ones((len(x_scaled), 1), dtype=np.float64), x_scaled])
        return expit(x_bias @ self.weights)


class MultinomialLogReg:
    """Regresión logística multinomial L2 (4 clases) con clase base `SIN_INCIDENCIA` fija en 0."""

    def __init__(
        self,
        n_classes: int = len(INCIDENT_CLASSES),
        l2_penalty: float = DEFAULT_L2_PENALTY,
    ) -> None:
        self.n_classes = int(n_classes)
        self.l2_penalty = float(l2_penalty)
        self.scaler = StandardScalerNP()
        self.weights: np.ndarray | None = None

    def fit(
        self,
        x: np.ndarray,
        y_class_idx: np.ndarray,
        init_weights: np.ndarray | None = None,
    ) -> MultinomialLogReg:
        """Ajusta pesos `(p + 1, K - 1)` mediante entropía cruzada L2 y `logsumexp` estable."""
        x_scaled = self.scaler.fit_transform(np.asarray(x, dtype=np.float64))
        y_idx = np.asarray(y_class_idx, dtype=int)
        n_samples, n_features = x_scaled.shape
        n_nonref = self.n_classes - 1
        x_bias = np.hstack([np.ones((n_samples, 1), dtype=np.float64), x_scaled])
        y_nonref = np.eye(self.n_classes, dtype=np.float64)[y_idx][:, 1:]

        if init_weights is not None and init_weights.shape == (n_features + 1, n_nonref):
            w0 = init_weights.ravel().copy()
        else:
            w0 = np.zeros((n_features + 1) * n_nonref, dtype=np.float64)

        def objective(w_flat: np.ndarray) -> tuple[float, np.ndarray]:
            w_mat = w_flat.reshape(n_features + 1, n_nonref)
            logits_nr = x_bias @ w_mat
            logits = np.hstack([np.zeros((n_samples, 1), dtype=np.float64), logits_nr])
            lse = logsumexp(logits, axis=1)
            loss = float(np.mean(lse - np.sum(y_nonref * logits_nr, axis=1)))
            loss += 0.5 * (self.l2_penalty / n_samples) * float(np.sum(w_mat[1:] ** 2))
            probs_nr = np.exp(logits_nr - lse[:, None])
            grad = (x_bias.T @ (probs_nr - y_nonref)) / n_samples
            grad[1:] += (self.l2_penalty / n_samples) * w_mat[1:]
            return loss, grad.ravel()

        res = minimize(
            objective,
            w0,
            jac=True,
            method="L-BFGS-B",
            options={"ftol": 1e-9, "gtol": 1e-4},
        )
        if not res.success:
            raise RuntimeError(f"MultinomialLogReg no convergió: {res.message}")
        self.weights = res.x.reshape(n_features + 1, n_nonref)
        return self

    def predict_proba(self, x: np.ndarray) -> np.ndarray:
        """Retorna matriz `(n, K)` con probabilidades calibradas que suman 1.0 por fila."""
        if self.weights is None:
            raise RuntimeError("MultinomialLogReg debe entrenarse antes de predecir.")
        x_scaled = self.scaler.transform(np.asarray(x, dtype=np.float64))
        x_bias = np.hstack([np.ones((len(x_scaled), 1), dtype=np.float64), x_scaled])
        logits_nr = x_bias @ self.weights
        logits = np.hstack([np.zeros((len(x_scaled), 1), dtype=np.float64), logits_nr])
        return softmax(logits, axis=1)

    def get_top_coefficients(
        self, feature_names: tuple[str, ...] | list[str], top_n: int = 6
    ) -> dict[str, list[dict[str, float | str]]]:
        """Extrae los coeficientes estandarizados más influyentes frente a `SIN_INCIDENCIA`."""
        if self.weights is None:
            raise RuntimeError("MultinomialLogReg debe entrenarse antes de inspeccionar pesos.")
        coef_matrix = self.weights[1:, :]
        summary: dict[str, list[dict[str, float | str]]] = {}

        for cls_idx, cls_name in enumerate(INCIDENT_CLASSES[1:], start=1):
            delta = coef_matrix[:, cls_idx - 1]
            order = np.argsort(-np.abs(delta))[:top_n]
            summary[cls_name] = [
                {"feature": str(feature_names[j]), "log_odds_vs_normal": round(float(delta[j]), 4)}
                for j in order
            ]
        return summary


def compute_rules_score(df: pd.DataFrame) -> np.ndarray:
    """Calcula un puntaje de referencia basado únicamente en reglas de negocio (benchmark)."""
    ratio_rec = df["ratio_recepcion_cantidad"].astype(float).fillna(0.0).to_numpy()
    ratio_fac = df["ratio_facturado_valor"].astype(float).fillna(0.0).to_numpy()
    estado = df["estado_orden"].astype(str).str.upper().str.strip()

    score = np.zeros(len(df), dtype=np.float64)
    score += 55.0 * (ratio_fac > 1.08)
    score += 15.0 * df["flag_sobrefacturacion_cantidad"].astype(float).fillna(0.0).to_numpy()
    score += 32.0 * (ratio_rec < 0.60)
    score += 10.0 * ((ratio_rec >= 0.60) & (ratio_rec < 0.80))
    score += 14.0 * (estado == "ABIERTA").to_numpy(dtype=np.float64)
    score += 10.0 * df["flag_descuadre_contable"].astype(float).fillna(0.0).to_numpy()
    score += 15.0 * df["flag_proveedor_huerfano"].astype(float).fillna(0.0).to_numpy()
    score += 8.0 * df["flag_recepcion_mes_distinto"].astype(float).fillna(0.0).to_numpy()
    score += 5.0 * (
        df["max_dias_atraso_recepcion"].astype(float).fillna(-999.0).to_numpy() > 15.0
    )
    score += 4.0 * df["percentil_valor_moneda"].astype(float).fillna(0.5).to_numpy()
    return np.clip(score, 0.0, 100.0)


def _compute_hybrid_scores(df: pd.DataFrame, probs: np.ndarray) -> np.ndarray:
    """Combina probabilidad multinomial, severidad, controles contables y materialidad."""
    p_inc = 1.0 - probs[:, 0]
    comp_prob = 70.0 * p_inc
    comp_sev = 20.0 * probs[:, 3] + 8.0 * probs[:, 2]

    ctrl_raw = (
        8.0 * df["flag_descuadre_contable"].astype(float).fillna(0.0).to_numpy()
        + 8.0 * df["flag_proveedor_huerfano"].astype(float).fillna(0.0).to_numpy()
        + 10.0 * df["flag_fecha_orden_invalida"].astype(float).fillna(0.0).to_numpy()
        + 8.0 * df["flag_recepcion_negativa"].astype(float).fillna(0.0).to_numpy()
        + 4.0 * df["flag_facturado_sin_recepcion"].astype(float).fillna(0.0).to_numpy()
        + 3.0 * df["flag_id_orden_espacios"].astype(float).fillna(0.0).to_numpy()
    )
    comp_control = np.minimum(15.0, ctrl_raw)
    comp_mat = 5.0 * df["percentil_valor_moneda"].astype(float).fillna(0.5).clip(0.0, 1.0).to_numpy()
    return np.round(np.clip(comp_prob + comp_sev + comp_control + comp_mat, 0.0, 100.0), 2)


def _assign_priority_level(score: float) -> str:
    """Mapea el puntaje continuo [0, 100] a un nivel operativo accionable."""
    if score >= PRIORITY_THRESHOLDS["CRITICA"]:
        return "CRITICA"
    if score >= PRIORITY_THRESHOLDS["ALTA"]:
        return "ALTA"
    if score >= PRIORITY_THRESHOLDS["MEDIA"]:
        return "MEDIA"
    return "BAJA"


def _select_main_reason(
    overbill: bool,
    incomplete_rec: bool,
    accounting_err: bool,
    quality_err: bool,
    billed_no_rec: bool,
    is_open: bool,
    p_inc: float,
) -> str:
    """Determina la razón principal de priorización en orden jerárquico de criticidad."""
    if overbill and incomplete_rec:
        return "SOBREFACTURACION_Y_RECEPCION_INCOMPLETA"
    if overbill:
        return "SOBREFACTURACION"
    if accounting_err:
        return "DESCUADRE_CONTABLE"
    if quality_err:
        return "ANOMALIA_CALIDAD_DATO"
    if billed_no_rec:
        return "FACTURADO_SIN_RECEPCION"
    if incomplete_rec:
        return "RECEPCION_INCOMPLETA"
    if is_open and p_inc >= 0.15:
        return "RIESGO_REGISTRO_TARDIO_ORDEN_ABIERTA"
    if p_inc >= 0.15:
        return "RIESGO_REGISTRO_TARDIO"
    return "CONTROL_PREVENTIVO_BAJO_RIESGO"


def _build_business_explanation(
    p_inc: float,
    tipo_riesgo: str,
    ratio_fac_pct: float,
    ratio_rec_pct: float,
    estado: str,
    moneda: str,
    valor_ped: float,
    pct_val: float,
    alerts: list[str],
    action: str,
) -> str:
    """Redacta una explicación clara en español con cifras reales y acción recomendada."""
    alert_txt = f" Alertas: {' | '.join(alerts)}." if alerts else ""
    val_fmt = f"{valor_ped:,.0f}".replace(",", ".")
    return (
        f"Riesgo estimado {p_inc * 100.0:.1f}% ({tipo_riesgo}). "
        f"Estado {estado} - recepción al {ratio_rec_pct:.1f}% y facturación al {ratio_fac_pct:.1f}% "
        f"sobre {val_fmt} {moneda} (percentil {pct_val * 100.0:.0f}% en su moneda)."
        f"{alert_txt} Acción: {action}."
    )


def compute_hybrid_priority(
    df: pd.DataFrame,
    probs: np.ndarray,
    fecha_generacion: str | None = None,
) -> pd.DataFrame:
    """Construye la tabla final priorizada y explicable con las columnas de salida exigidas."""
    if len(df) != len(probs):
        raise ValueError("El número de filas de df y probs debe coincidir.")

    gen_date = fecha_generacion or date.today().isoformat()
    scores = _compute_hybrid_scores(df, probs)
    p_inc_arr = np.round(1.0 - probs[:, 0], 4)
    best_inc_idx = np.argmax(probs[:, 1:], axis=1) + 1

    ratio_rec_arr = df["ratio_recepcion_cantidad"].astype(float).fillna(0.0).to_numpy()
    ratio_fac_arr = df["ratio_facturado_valor"].astype(float).fillna(0.0).to_numpy()
    pct_val_arr = df["percentil_valor_moneda"].astype(float).fillna(0.5).to_numpy()
    val_ped_arr = df["valor_pedido_total"].astype(float).fillna(0.0).to_numpy()
    estado_arr = df["estado_orden"].astype(str).str.upper().str.strip().to_numpy()
    moneda_arr = df["moneda"].astype(str).str.upper().str.strip().to_numpy()

    f_desc = df["flag_descuadre_contable"].astype(int).to_numpy()
    f_prov = df["flag_proveedor_huerfano"].astype(int).to_numpy()
    f_fecha = df["flag_fecha_orden_invalida"].astype(int).to_numpy()
    f_rec_neg = df["flag_recepcion_negativa"].astype(int).to_numpy()
    f_esp = df["flag_id_orden_espacios"].astype(int).to_numpy()
    f_fac_s_rec = df["flag_facturado_sin_recepcion"].astype(int).to_numpy()
    f_sobrefact_qty = df["flag_sobrefacturacion_cantidad"].astype(int).to_numpy()
    f_sin_rec = df["flag_sin_recepcion"].astype(int).to_numpy()

    niveles: list[str] = []
    razones: list[str] = []
    tipos_riesgo: list[str] = []
    explicaciones: list[str] = []

    for i in range(len(df)):
        p_i = float(p_inc_arr[i])
        tipo_r = INCIDENT_CLASSES[int(best_inc_idx[i])] if p_i >= 0.15 else "BAJO_RIESGO"
        tipos_riesgo.append(tipo_r)
        niveles.append(_assign_priority_level(float(scores[i])))

        overbill = bool(ratio_fac_arr[i] > 1.08 or f_sobrefact_qty[i] == 1)
        incomplete_rec = bool(ratio_rec_arr[i] < 0.60 or f_sin_rec[i] == 1)
        accounting_err = bool(f_desc[i] == 1)
        quality_err = bool(f_fecha[i] == 1 or f_rec_neg[i] == 1 or f_prov[i] == 1 or f_esp[i] == 1)
        billed_no_rec = bool(f_fac_s_rec[i] == 1)
        is_open = bool(estado_arr[i] == "ABIERTA")

        razon = _select_main_reason(
            overbill, incomplete_rec, accounting_err, quality_err, billed_no_rec, is_open, p_i
        )
        razones.append(razon)

        alerts: list[str] = []
        if overbill:
            alerts.append("excede el valor/cantidad contratada")
        if accounting_err:
            alerts.append("descuadre contable entre estado de factura y movimientos")
        if billed_no_rec:
            alerts.append("facturación vigente sin recepción física")
        if f_fecha[i] == 1:
            alerts.append("fecha de orden inválida en fuente")
        if f_rec_neg[i] == 1:
            alerts.append("cantidad recibida negativa")
        if f_prov[i] == 1:
            alerts.append("proveedor sin registro en maestro")
        if f_esp[i] == 1:
            alerts.append("id_orden normalizado por espacios en fuente")
        if incomplete_rec and not billed_no_rec:
            alerts.append("recepción física pendiente o menor al 60%")

        action_map = {
            "SOBREFACTURACION_Y_RECEPCION_INCOMPLETA": "validar factura en exceso y entrega faltante antes del cierre",
            "SOBREFACTURACION": "validar factura frente a orden y gestionar nota crédito si aplica",
            "DESCUADRE_CONTABLE": "conciliar movimientos contables y estado de factura",
            "ANOMALIA_CALIDAD_DATO": "corregir registro maestro/fecha o devolución antes del cierre",
            "FACTURADO_SIN_RECEPCION": "confirmar entrega física o reclasificar causación",
            "RECEPCION_INCOMPLETA": "confirmar recepción pendiente o ajustar provisión de cierre",
            "RIESGO_REGISTRO_TARDIO_ORDEN_ABIERTA": "verificar recepción/facturación oportuna antes del corte",
            "RIESGO_REGISTRO_TARDIO": "revisar oportunidad de registros contables",
            "CONTROL_PREVENTIVO_BAJO_RIESGO": "monitoreo estándar de cierre",
        }
        explicaciones.append(
            _build_business_explanation(
                p_inc=p_i,
                tipo_riesgo=tipo_r,
                ratio_fac_pct=float(ratio_fac_arr[i]) * 100.0,
                ratio_rec_pct=float(ratio_rec_arr[i]) * 100.0,
                estado=str(estado_arr[i]),
                moneda=str(moneda_arr[i]),
                valor_ped=float(val_ped_arr[i]),
                pct_val=float(pct_val_arr[i]),
                alerts=alerts,
                action=action_map[razon],
            )
        )

    out = pd.DataFrame(
        {
            "id_orden": df["id_orden"].astype(str).to_numpy(),
            "puntaje_prioridad": scores,
            "nivel_prioridad": niveles,
            "razon_principal": razones,
            "explicacion_para_negocio": explicaciones,
            "fecha_generacion": gen_date,
            "prob_incidencia": p_inc_arr,
            "tipo_riesgo_estimado": tipos_riesgo,
            "moneda": moneda_arr,
            "estado_orden": estado_arr,
            "valor_pedido_total": np.round(val_ped_arr, 2),
            "percentil_valor_moneda": np.round(pct_val_arr, 4),
        }
    )
    return out.sort_values(
        by=["puntaje_prioridad", "percentil_valor_moneda", "id_orden"],
        ascending=[False, False, True],
    ).reset_index(drop=True)


def roc_auc_score_np(y_true: np.ndarray, y_score: np.ndarray) -> float:
    """Calcula ROC-AUC exacto con manejo de empates mediante rangos promedio."""
    y_arr = np.asarray(y_true, dtype=np.float64)
    s_arr = np.asarray(y_score, dtype=np.float64)
    n_pos = float(np.sum(y_arr == 1.0))
    n_neg = float(np.sum(y_arr == 0.0))
    if n_pos == 0.0 or n_neg == 0.0:
        return 0.5

    order = np.argsort(s_arr, kind="mergesort")
    ranks = np.empty_like(order, dtype=np.float64)
    _, inv, counts = np.unique(s_arr[order], return_inverse=True, return_counts=True)
    cum = np.cumsum(counts)
    avg_ranks = cum - (counts - 1.0) / 2.0
    ranks[order] = avg_ranks[inv]
    return float((np.sum(ranks[y_arr == 1.0]) - n_pos * (n_pos + 1.0) / 2.0) / (n_pos * n_neg))


def pr_auc_score_np(y_true: np.ndarray, y_score: np.ndarray) -> float:
    """Calcula Average Precision (PR-AUC) ordenando de mayor a menor puntaje."""
    y_arr = np.asarray(y_true, dtype=np.float64)
    s_arr = np.asarray(y_score, dtype=np.float64)
    n_pos = float(np.sum(y_arr == 1.0))
    if n_pos == 0.0:
        return 0.0
    order = np.argsort(-s_arr, kind="mergesort")
    y_sorted = y_arr[order]
    tp = np.cumsum(y_sorted)
    precision = tp / np.arange(1, len(y_sorted) + 1, dtype=np.float64)
    return float(np.sum(precision * y_sorted) / n_pos)


def brier_score_np(y_true: np.ndarray, y_prob: np.ndarray) -> float:
    """Calcula el Brier Score para evaluar calibración probabilística."""
    y_arr = np.asarray(y_true, dtype=np.float64)
    p_arr = np.asarray(y_prob, dtype=np.float64)
    return float(np.mean((p_arr - y_arr) ** 2))


def evaluate_ranking_metrics(
    y_true: np.ndarray,
    y_score: np.ndarray,
    sev_alta_mask: np.ndarray,
    is_prob: bool = False,
) -> dict[str, float | None]:
    """Calcula métricas completas de ranking, precisión top-K, lift y captura de severidad alta."""
    y_arr = np.asarray(y_true, dtype=np.float64)
    s_arr = np.asarray(y_score, dtype=np.float64)
    alta_arr = np.asarray(sev_alta_mask, dtype=np.float64)

    order = np.argsort(-s_arr, kind="mergesort")
    y_sorted = y_arr[order]
    alta_sorted = alta_arr[order]
    base_rate = float(np.mean(y_arr))
    total_pos = float(np.sum(y_arr))
    total_alta = float(np.sum(alta_arr))

    metrics: dict[str, float | None] = {
        "roc_auc": round(roc_auc_score_np(y_arr, s_arr), 4),
        "pr_auc": round(pr_auc_score_np(y_arr, s_arr), 4),
        "brier_score": round(brier_score_np(y_arr, s_arr), 4) if is_prob else None,
    }
    for pct in (5, 10, 20):
        k = max(1, int(len(y_sorted) * (pct / 100.0)))
        prec_k = float(np.mean(y_sorted[:k]))
        rec_k = float(np.sum(y_sorted[:k]) / total_pos) if total_pos > 0.0 else 0.0
        lift_k = (prec_k / base_rate) if base_rate > 0.0 else 0.0
        metrics[f"precision_at_{pct}pct"] = round(prec_k, 4)
        metrics[f"recall_at_{pct}pct"] = round(rec_k, 4)
        metrics[f"lift_at_{pct}pct"] = round(lift_k, 2)

    k10 = max(1, int(len(y_sorted) * 0.10))
    metrics["alta_severity_recall_at_10pct"] = (
        round(float(np.sum(alta_sorted[:k10]) / total_alta), 4) if total_alta > 0.0 else 0.0
    )
    return metrics


def build_calibration_table(
    y_true: np.ndarray, y_prob: np.ndarray, tipo_incidencia: pd.Series
) -> list[dict[str, Any]]:
    """Genera tabla de calibración por deciles de probabilidad predicha en validación."""
    cal_df = pd.DataFrame(
        {
            "prob": np.asarray(y_prob, dtype=np.float64),
            "y": np.asarray(y_true, dtype=int),
            "sobrefacturacion": (tipo_incidencia == "SOBREFACTURACION").astype(int).to_numpy(),
            "recepcion_incompleta": (tipo_incidencia == "RECEPCION_INCOMPLETA")
            .astype(int)
            .to_numpy(),
            "registro_tardio": (tipo_incidencia == "REGISTRO_TARDIO").astype(int).to_numpy(),
        }
    )
    cal_df["decil"] = pd.qcut(cal_df["prob"], 10, labels=False, duplicates="drop") + 1
    grouped = (
        cal_df.groupby("decil", observed=True)
        .agg(
            n=("y", "size"),
            prob_media=("prob", "mean"),
            tasa_incidencia_real=("y", "mean"),
            sobrefacturacion=("sobrefacturacion", "sum"),
            recepcion_incompleta=("recepcion_incompleta", "sum"),
            registro_tardio=("registro_tardio", "sum"),
        )
        .reset_index()
    )
    return [
        {
            "decil": int(row["decil"]),
            "n": int(row["n"]),
            "prob_media": round(float(row["prob_media"]), 4),
            "tasa_incidencia_real": round(float(row["tasa_incidencia_real"]), 4),
            "sobrefacturacion": int(row["sobrefacturacion"]),
            "recepcion_incompleta": int(row["recepcion_incompleta"]),
            "registro_tardio": int(row["registro_tardio"]),
        }
        for _, row in grouped.iterrows()
    ]


def _validate_output_dataframe(out_df: pd.DataFrame, expected_rows: int) -> None:
    """Valida unicidad, ausencia de nulos y rangos válidos en el archivo final de salida."""
    if len(out_df) != expected_rows:
        raise ValueError(f"Se esperaban {expected_rows} filas en salida, obtuvo {len(out_df)}.")
    if out_df["id_orden"].nunique() != expected_rows:
        raise ValueError("Existen id_orden duplicados en resultado_priorizacion.csv.")
    for col in PLANTILLA_COLUMNS:
        if out_df[col].isna().any() or (out_df[col].astype(str).str.strip() == "").any():
            raise ValueError(f"La columna obligatoria {col} contiene valores nulos o vacíos.")
    if not ((out_df["puntaje_prioridad"] >= 0.0) & (out_df["puntaje_prioridad"] <= 100.0)).all():
        raise ValueError("Existen puntajes fuera del rango [0, 100].")


def run_model_validation_and_scoring(
    abt_path: Path = OUTPUTS_DIR / "abt_ordenes.parquet",
    output_csv_path: Path = OUTPUTS_DIR / "resultado_priorizacion.csv",
    metrics_report_path: Path | None = DOCS_DIR / "model_evaluation.json",
    as_of_date: str | None = None,
) -> dict[str, Any]:
    """Ejecuta validación temporal OOT (Ene–Jul vs Ago–Sep) y puntúa `CIERRE_OCT_NOV`."""
    if not abt_path.exists():
        raise FileNotFoundError(f"No se encontró la ABT en Parquet: {abt_path}")

    t0 = time.perf_counter()
    con = duckdb.connect()
    try:
        escaped = str(abt_path.resolve()).replace("'", "''")
        cols_sql = ", ".join(MODEL_QUERY_COLUMNS)
        df = con.execute(f"SELECT {cols_sql} FROM read_parquet('{escaped}')").df()
    finally:
        con.close()

    hist_df = df[df["cohorte"] == "HISTORICO_ENE_SEP"].copy()
    cierre_df = df[df["cohorte"] == "CIERRE_OCT_NOV"].copy()
    train_df = hist_df[hist_df["anio_mes_orden"] <= "2026-07"].copy()
    val_df = hist_df[hist_df["anio_mes_orden"] >= "2026-08"].copy()

    x_train = build_feature_matrix(train_df).to_numpy()
    x_val = build_feature_matrix(val_df).to_numpy()

    class_to_idx = {name: idx for idx, name in enumerate(INCIDENT_CLASSES)}
    y_train_bin = train_df["target_tuvo_incidencia"].to_numpy(dtype=np.float64)
    y_train_cls = train_df["target_tipo_incidencia"].map(class_to_idx).to_numpy(dtype=int)
    y_val_bin = val_df["target_tuvo_incidencia"].to_numpy(dtype=np.float64)
    val_alta_mask = (val_df["target_severidad"] == "ALTA").to_numpy()

    # Modelos comparados estrictamente en validación temporal Ago–Sep 2026
    rm_map = {"ALTO": 3.0, "MEDIO": 2.0, "BAJO": 1.0, "DESCONOCIDO": 2.5}
    s_base = val_df["riesgo_maestro"].map(rm_map).fillna(1.0).to_numpy(dtype=np.float64)
    s_rules = compute_rules_score(val_df)

    bin_model = BinaryLogReg(l2_penalty=DEFAULT_L2_PENALTY).fit(x_train, y_train_bin)
    p_bin = bin_model.predict_proba(x_val)

    multi_model_oot = MultinomialLogReg(l2_penalty=DEFAULT_L2_PENALTY).fit(x_train, y_train_cls)
    probs_val = multi_model_oot.predict_proba(x_val)
    p_multi = 1.0 - probs_val[:, 0]
    s_hybrid_val = _compute_hybrid_scores(val_df, probs_val)

    oot_models = {
        "baseline_riesgo_maestro": evaluate_ranking_metrics(y_val_bin, s_base, val_alta_mask),
        "reglas_negocio": evaluate_ranking_metrics(y_val_bin, s_rules, val_alta_mask),
        "logreg_binaria_l2": evaluate_ranking_metrics(
            y_val_bin, p_bin, val_alta_mask, is_prob=True
        ),
        "logreg_multinomial_4clases": evaluate_ranking_metrics(
            y_val_bin, p_multi, val_alta_mask, is_prob=True
        ),
        "hibrido_final": evaluate_ranking_metrics(y_val_bin, s_hybrid_val, val_alta_mask),
    }

    per_class_oot: dict[str, dict[str, float]] = {}
    for cls_idx, cls_name in enumerate(INCIDENT_CLASSES[1:], start=1):
        yc_val = (val_df["target_tipo_incidencia"] == cls_name).astype(float).to_numpy()
        per_class_oot[cls_name] = {
            "prevalence": round(float(yc_val.mean()), 4),
            "roc_auc": round(roc_auc_score_np(yc_val, probs_val[:, cls_idx]), 4),
            "pr_auc": round(pr_auc_score_np(yc_val, probs_val[:, cls_idx]), 4),
        }

    calibration_deciles = build_calibration_table(
        y_val_bin, p_multi, val_df["target_tipo_incidencia"]
    )

    # Reentrenamiento final con warm-start sobre todo el histórico Ene–Sep y scoring de cierre
    x_hist = build_feature_matrix(hist_df).to_numpy()
    y_hist_cls = hist_df["target_tipo_incidencia"].map(class_to_idx).to_numpy(dtype=int)
    final_model = MultinomialLogReg(l2_penalty=DEFAULT_L2_PENALTY).fit(
        x_hist,
        y_hist_cls,
        init_weights=multi_model_oot.weights,
    )

    x_cierre = build_feature_matrix(cierre_df).to_numpy()
    probs_cierre = final_model.predict_proba(x_cierre)
    scored_df = compute_hybrid_priority(cierre_df, probs_cierre, fecha_generacion=as_of_date)
    _validate_output_dataframe(scored_df, expected_rows=len(cierre_df))

    output_csv_path.parent.mkdir(parents=True, exist_ok=True)
    scored_df.to_csv(output_csv_path, index=False, encoding="utf-8-sig")

    tier_counts = {
        lvl: int(cnt)
        for lvl, cnt in scored_df["nivel_prioridad"].value_counts().to_dict().items()
    }
    reason_counts = {
        str(k): int(v)
        for k, v in scored_df["razon_principal"].value_counts().to_dict().items()
    }

    elapsed_sec = round(time.perf_counter() - t0, 3)
    rss_mb = round(psutil.Process(os.getpid()).memory_info().rss / (1024 * 1024), 2)

    report: dict[str, Any] = {
        "metadata": {
            "abt_path": str(abt_path),
            "output_csv_path": str(output_csv_path),
            "n_train_oot_ene_jul": int(len(train_df)),
            "n_val_oot_ago_sep": int(len(val_df)),
            "n_train_final_ene_sep": int(len(hist_df)),
            "n_scored_cierre_oct_nov": int(len(scored_df)),
            "n_features": len(MODEL_FEATURES),
            "features": list(MODEL_FEATURES),
            "elapsed_seconds": elapsed_sec,
            "process_rss_mb": rss_mb,
        },
        "oot_validation": {
            "val_incidence_rate": round(float(y_val_bin.mean()), 4),
            "models_comparison": oot_models,
            "multinomial_per_class_oot": per_class_oot,
            "calibration_deciles_oot": calibration_deciles,
        },
        "final_model_top_coefficients": final_model.get_top_coefficients(MODEL_FEATURES, top_n=6),
        "cierre_scoring_summary": {
            "priority_tier_counts": tier_counts,
            "main_reason_counts": reason_counts,
            "score_min": round(float(scored_df["puntaje_prioridad"].min()), 2),
            "score_median": round(float(scored_df["puntaje_prioridad"].median()), 2),
            "score_max": round(float(scored_df["puntaje_prioridad"].max()), 2),
        },
    }

    if metrics_report_path is not None:
        metrics_report_path.parent.mkdir(parents=True, exist_ok=True)
        with metrics_report_path.open("w", encoding="utf-8") as fh:
            json.dump(report, fh, indent=2, ensure_ascii=False)
    return report


def print_model_summary(report: dict[str, Any]) -> None:
    """Imprime un resumen ejecutivo de la validación temporal y la priorización final."""
    meta = report["metadata"]
    oot = report["oot_validation"]["models_comparison"]
    per_cls = report["oot_validation"]["multinomial_per_class_oot"]
    cierre = report["cierre_scoring_summary"]

    print("=== OPERACIÓN CENTINELA — MODELADO Y PRIORIZACIÓN (PASO 4) ===")
    print(
        f"Train OOT (Ene–Jul): {meta['n_train_oot_ene_jul']:,} | "
        f"Val OOT (Ago–Sep): {meta['n_val_oot_ago_sep']:,} | "
        f"Scoring Cierre: {meta['n_scored_cierre_oct_nov']:,} | "
        f"Tiempo: {meta['elapsed_seconds']}s | RSS: {meta['process_rss_mb']} MB"
    )
    print("\n1. Comparación Out-of-Time (Ago–Sep 2026):")
    for m_name, m in oot.items():
        print(
            f"  - {m_name:28s} | AUC={m['roc_auc']:.4f} | PR-AUC={m['pr_auc']:.4f} | "
            f"P@5%={m['precision_at_5pct']:.4f} (Lift {m['lift_at_5pct']}x) | "
            f"P@10%={m['precision_at_10pct']:.4f} | AltaR@10%={m['alta_severity_recall_at_10pct']:.4f}"
        )
    print("\n2. Desempeño Multinomial por tipo de incidencia (OOT):")
    for cname, m in per_cls.items():
        print(f"  - {cname:22s}: ROC-AUC={m['roc_auc']:.4f} | PR-AUC={m['pr_auc']:.4f}")
    print("\n3. Distribución en cohorte CIERRE_OCT_NOV:")
    print(f"  Niveles: {cierre['priority_tier_counts']}")


def main(argv: list[str] | None = None) -> int:
    """Punto de entrada CLI para validar modelos, puntuar órdenes de cierre y guardar métricas."""
    parser = argparse.ArgumentParser(description="Priorización explicable — Operación Centinela")
    parser.add_argument("--abt", type=Path, default=OUTPUTS_DIR / "abt_ordenes.parquet")
    parser.add_argument("--output", type=Path, default=OUTPUTS_DIR / "resultado_priorizacion.csv")
    parser.add_argument("--report", type=Path, default=DOCS_DIR / "model_evaluation.json")
    parser.add_argument("--as-of-date", type=str, default=None)
    args = parser.parse_args(argv)
    report = run_model_validation_and_scoring(
        abt_path=args.abt,
        output_csv_path=args.output,
        metrics_report_path=args.report,
        as_of_date=args.as_of_date,
    )
    print_model_summary(report)
    print(f"\nResultado guardado en: {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
