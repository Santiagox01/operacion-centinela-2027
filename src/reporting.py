"""Generación reproducible de gráficos ejecutivos y presentación de 5 diapositivas (Paso 6).

Lee exclusivamente los reportes verificados en `docs/` y las salidas generadas en
`outputs/` para producir:
  - 3 figuras PNG de alta resolución (300 DPI) en `docs/figures/`.
  - `docs/Presentacion_Operacion_Centinela.pptx` (formato panorámico 16:9, 5 diapositivas).
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from src.config import DOCS_DIR, OUTPUTS_DIR

# Paleta corporativa sobria de alto contraste
CHARCOAL = RGBColor(0x1E, 0x24, 0x2B)
GOLD = RGBColor(0xFD, 0xDA, 0x24)
BLUE = RGBColor(0x1D, 0x6F, 0xA5)
CORAL = RGBColor(0xD6, 0x45, 0x45)
AMBER = RGBColor(0xD9, 0x77, 0x06)
EMERALD = RGBColor(0x1B, 0x8A, 0x5A)
SLATE = RGBColor(0x5A, 0x65, 0x70)
BG_LIGHT = RGBColor(0xF6, 0xF8, 0xFA)
BORDER_GRAY = RGBColor(0xD8, 0xE0, 0xE8)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

HEX_CHARCOAL = "#1E242B"
HEX_BLUE = "#1D6FA5"
HEX_CORAL = "#D64545"
HEX_AMBER = "#E68A00"
HEX_EMERALD = "#1B8A5A"
HEX_SLATE = "#7A8694"
HEX_GOLD = "#F5C400"


def _load_inputs(docs_dir: Path, outputs_dir: Path) -> dict[str, Any]:
    """Carga reportes JSON verificados y tablas de salida requeridas para reportes."""
    return {
        "audit": json.loads((docs_dir / "audit_summary.json").read_text(encoding="utf-8")),
        "recon": json.loads((docs_dir / "reconciliation_report.json").read_text(encoding="utf-8")),
        "eval": json.loads((docs_dir / "model_evaluation.json").read_text(encoding="utf-8")),
        "bench": json.loads((docs_dir / "pipeline_benchmark.json").read_text(encoding="utf-8")),
        "res": pd.read_csv(outputs_dir / "resultado_priorizacion.csv"),
        "orp": pd.read_csv(outputs_dir / "facturas_sin_orden.csv"),
    }


def _generate_fig1_oot_comparison(eval_rep: dict[str, Any], out_path: Path) -> None:
    """Gráfico 1: Comparación OOT (ROC-AUC y Recall de Severidad Alta @10%)."""
    cmp_data = eval_rep["oot_validation"]["models_comparison"]
    order_keys = [
        ("baseline_riesgo_maestro", "Baseline\n(riesgo_maestro)"),
        ("reglas_negocio", "Reglas puras\nde negocio"),
        ("logreg_binaria_l2", "LogReg\nBinaria L2"),
        ("logreg_multinomial_4clases", "LogReg\nMultinomial"),
        ("hibrido_final", "Híbrido Final\n(Elegido)"),
    ]
    labels = [lbl for _, lbl in order_keys]
    aucs = [cmp_data[k]["roc_auc"] for k, _ in order_keys]
    alta_r = [cmp_data[k]["alta_severity_recall_at_10pct"] * 100.0 for k, _ in order_keys]
    colors = [HEX_SLATE, HEX_BLUE, HEX_BLUE, HEX_BLUE, HEX_EMERALD]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(7.6, 4.9), sharey=True)
    y_pos = np.arange(len(labels))

    bars1 = ax1.barh(y_pos, aucs, color=colors, height=0.56)
    ax1.axvline(0.50, color=HEX_CORAL, linestyle="--", linewidth=1.2, label="Azar (0.50)")
    ax1.set_xlim(0.0, 0.82)
    ax1.set_title("ROC-AUC OOT (Ago–Sep)", fontsize=11, fontweight="bold", color=HEX_CHARCOAL)
    ax1.set_yticks(y_pos)
    ax1.set_yticklabels(labels, fontsize=9.5, color=HEX_CHARCOAL)
    ax1.invert_yaxis()
    ax1.grid(axis="x", alpha=0.25)
    ax1.legend(loc="upper right", fontsize=8.5, frameon=True, facecolor="white", framealpha=0.9)
    for b, val in zip(bars1, aucs):
        ax1.text(val + 0.015, b.get_y() + b.get_height() / 2, f"{val:.3f}", va="center", fontsize=9.5, fontweight="bold", color=HEX_CHARCOAL)

    bars2 = ax2.barh(y_pos, alta_r, color=colors, height=0.58)
    ax2.set_xlim(0.0, 118.0)
    ax2.set_title("Captura Sev. Alta @Top 10%", fontsize=11, fontweight="bold", color=HEX_CHARCOAL)
    ax2.grid(axis="x", alpha=0.25)
    for b, val in zip(bars2, alta_r):
        ax2.text(val + 2.0, b.get_y() + b.get_height() / 2, f"{val:.1f}%", va="center", fontsize=9.5, fontweight="bold", color=HEX_CHARCOAL)

    for ax in (ax1, ax2):
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)

    fig.suptitle("Validación Out-of-Time: señales operativas vs. maestro", fontsize=12.5, fontweight="bold", color=HEX_CHARCOAL)
    plt.tight_layout()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, dpi=300, bbox_inches="tight")
    plt.close(fig)


def _generate_fig2_calibration_deciles(eval_rep: dict[str, Any], out_path: Path) -> None:
    """Gráfico 2: Calibración por decil OOT y captura de sobrefacturación en Decil 10."""
    cal = pd.DataFrame(eval_rep["oot_validation"]["calibration_deciles_oot"])
    fig, ax1 = plt.subplots(figsize=(7.6, 4.9))
    ax2 = ax1.twinx()

    # Eje derecho (ax2): conteo de sobrefacturación (barras detrás de las curvas)
    ax2.bar(
        cal["decil"],
        cal["sobrefacturacion"],
        color="#FDE68A",
        edgecolor=HEX_AMBER,
        linewidth=1.0,
        alpha=0.75,
        label="Casos Sobrefacturación (eje der.)",
        zorder=1,
    )
    ax2.set_ylabel("Casos de Sobrefacturación", fontsize=10, color=HEX_AMBER, fontweight="bold")
    ax2.set_ylim(0, max(cal["sobrefacturacion"].max() * 1.25, 10))
    ax2.tick_params(axis="y", left=False, labelleft=False, right=True, labelright=True, colors=HEX_AMBER)
    ax2.spines["top"].set_visible(False)

    # Eje izquierdo (ax1): curvas de tasa (%) al frente
    ax1.set_zorder(ax2.get_zorder() + 1)
    ax1.patch.set_visible(False)
    ax1.plot(cal["decil"], cal["prob_media"] * 100.0, marker="o", linewidth=2.3, color=HEX_BLUE, label="Prob. predicha media (%)")
    ax1.plot(cal["decil"], cal["tasa_incidencia_real"] * 100.0, marker="s", linewidth=2.3, linestyle="--", color=HEX_CHARCOAL, label="Incidencia real OOT (%)")
    ax1.set_ylabel("Tasa de incidencia (%)", fontsize=10, color=HEX_CHARCOAL, fontweight="bold")
    ax1.set_ylim(0, 48)
    ax1.tick_params(axis="y", left=True, labelleft=True, right=False, labelright=False, colors=HEX_CHARCOAL)
    ax1.spines["top"].set_visible(False)

    ax1.set_xticks(cal["decil"])
    ax1.set_xlabel("Decil de riesgo predicho (1 = menor riesgo, 10 = mayor riesgo)", fontsize=10, color=HEX_CHARCOAL)
    ax1.grid(axis="y", alpha=0.25)

    d10_sf = int(cal.loc[cal["decil"] == 10, "sobrefacturacion"].iloc[0])
    total_sf = int(cal["sobrefacturacion"].sum())
    ax2.annotate(
        f"{d10_sf}/{total_sf} (100%)\nen Decil 10",
        xy=(10, d10_sf),
        xytext=(7.0, d10_sf * 0.84),
        arrowprops={"arrowstyle": "->", "color": HEX_CHARCOAL, "lw": 1.2},
        fontsize=9.5,
        fontweight="bold",
        color=HEX_CHARCOAL,
        bbox={"boxstyle": "round,pad=0.3", "facecolor": "white", "edgecolor": HEX_AMBER},
    )

    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", fontsize=8.6, frameon=True, facecolor="white")
    ax1.set_title("Calibración OOT por deciles y concentración de severidad", fontsize=12, fontweight="bold", color=HEX_CHARCOAL, pad=10)

    plt.tight_layout()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, dpi=300, bbox_inches="tight")
    plt.close(fig)


def _generate_fig3_cierre_priorizacion(res_df: pd.DataFrame, out_path: Path) -> None:
    """Gráfico 3: Distribución de niveles en CIERRE_OCT_NOV y drivers del Top prioritario."""
    tiers = ["CRITICA", "ALTA", "MEDIA", "BAJA"]
    tier_counts = [int((res_df["nivel_prioridad"] == t).sum()) for t in tiers]
    tier_colors = [HEX_CORAL, HEX_AMBER, HEX_BLUE, HEX_SLATE]
    total = len(res_df)

    ca = res_df[res_df["nivel_prioridad"].isin(["CRITICA", "ALTA"])]
    reason_map = {
        "RECEPCION_INCOMPLETA": "Recepción incompleta",
        "SOBREFACTURACION": "Sobrefacturación",
        "SOBREFACTURACION_Y_RECEPCION_INCOMPLETA": "Sobrefact. + Rec. incompleta",
        "FACTURADO_SIN_RECEPCION": "Facturado sin recepción",
        "DESCUADRE_CONTABLE": "Descuadre contable",
        "ANOMALIA_CALIDAD_DATO": "Anomalía calidad de dato",
    }
    rc = ca["razon_principal"].value_counts()
    r_labels = [reason_map.get(str(k), str(k)) for k in rc.index]
    r_vals = [int(v) for v in rc.values]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.0, 3.45))

    bars1 = ax1.bar(tiers, tier_counts, color=tier_colors, width=0.55)
    ax1.set_ylim(0, max(tier_counts) * 1.18)
    ax1.set_title(f"Distribución por prioridad (n = {total:,} órdenes de cierre)", fontsize=11.5, fontweight="bold", color=HEX_CHARCOAL)
    ax1.set_ylabel("Número de órdenes", fontsize=10, color=HEX_CHARCOAL)
    ax1.grid(axis="y", alpha=0.25)
    for b, cnt in zip(bars1, tier_counts):
        pct = cnt / total * 100.0
        ax1.text(b.get_x() + b.get_width() / 2, cnt + 250, f"{cnt:,}\n({pct:.1f}%)", ha="center", va="bottom", fontsize=9.2, fontweight="bold", color=HEX_CHARCOAL)

    y_pos = np.arange(len(r_labels))
    bars2 = ax2.barh(y_pos, r_vals, color=HEX_BLUE, height=0.60)
    ax2.set_yticks(y_pos)
    ax2.set_yticklabels(r_labels, fontsize=9.5, color=HEX_CHARCOAL)
    ax2.invert_yaxis()
    ax2.set_xlim(0, max(r_vals) * 1.22)
    ax2.set_title(f"Causas en foco prioritario CRITICA + ALTA (n = {len(ca):,}; {len(ca)/total*100:.1f}%)", fontsize=11.5, fontweight="bold", color=HEX_CHARCOAL)
    ax2.grid(axis="x", alpha=0.25)
    for b, v in zip(bars2, r_vals):
        ax2.text(v + 18, b.get_y() + b.get_height() / 2, f"{v:,} ({v/len(ca)*100:.1f}%)", va="center", fontsize=9.2, fontweight="bold", color=HEX_CHARCOAL)

    for ax in (ax1, ax2):
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)

    plt.tight_layout(w_pad=3.2)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, dpi=300, bbox_inches="tight")
    plt.close(fig)


def _add_header(slide: Any, title: str, subtitle: str) -> None:
    """Agrega barra superior corporativa uniforme con título y subtítulo."""
    band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.02))
    band.fill.solid()
    band.fill.fore_color.rgb = CHARCOAL
    band.line.fill.background()

    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.14), Inches(1.02))
    accent.fill.solid()
    accent.fill.fore_color.rgb = GOLD
    accent.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(0.40), Inches(0.10), Inches(12.5), Inches(0.85))
    tf = tb.text_frame
    tf.word_wrap = True
    p1 = tf.paragraphs[0]
    p1.text = title
    p1.font.name = "Segoe UI"
    p1.font.size = Pt(22)
    p1.font.bold = True
    p1.font.color.rgb = WHITE

    p2 = tf.add_paragraph()
    p2.text = subtitle
    p2.font.name = "Segoe UI"
    p2.font.size = Pt(12)
    p2.font.color.rgb = GOLD


def _add_footer(slide: Any, slide_num: int, total_slides: int = 5) -> None:
    """Agrega pie de página discreto con autor y número de diapositiva."""
    tb = slide.shapes.add_textbox(Inches(0.45), Inches(7.10), Inches(12.4), Inches(0.30))
    tf = tb.text_frame
    p = tf.paragraphs[0]
    p.text = f"Operación Centinela · Talento B Bancolombia 2027-1 · Santiago Jaramillo    |    {slide_num} / {total_slides}"
    p.alignment = PP_ALIGN.RIGHT
    p.font.name = "Segoe UI"
    p.font.size = Pt(9.5)
    p.font.color.rgb = SLATE


def _add_kpi_card(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    kpi: str,
    label: str,
    detail: str,
    accent_color: RGBColor,
) -> None:
    """Dibuja una tarjeta KPI limpia con borde superior de acento sin desbordes."""
    card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    card.fill.solid()
    card.fill.fore_color.rgb = BG_LIGHT
    card.line.color.rgb = BORDER_GRAY
    card.line.width = Pt(1.0)

    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(0.09))
    bar.fill.solid()
    bar.fill.fore_color.rgb = accent_color
    bar.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(left + 0.16), Inches(top + 0.22), Inches(width - 0.32), Inches(height - 0.32))
    tf = tb.text_frame
    tf.word_wrap = True
    p1 = tf.paragraphs[0]
    p1.text = kpi
    p1.font.name = "Segoe UI"
    p1.font.size = Pt(27)
    p1.font.bold = True
    p1.font.color.rgb = CHARCOAL

    p2 = tf.add_paragraph()
    p2.text = label
    p2.font.name = "Segoe UI"
    p2.font.size = Pt(12.5)
    p2.font.bold = True
    p2.font.color.rgb = accent_color
    p2.space_before = Pt(4)

    p3 = tf.add_paragraph()
    p3.text = detail
    p3.font.name = "Segoe UI"
    p3.font.size = Pt(10.5)
    p3.font.color.rgb = SLATE
    p3.space_before = Pt(4)


def _style_table(table: Any, col_widths: list[float], headers: list[str], rows: list[list[str]], font_size: int = 10) -> None:
    """Aplica estilo legible de tabla ejecutiva con encabezados oscuros y filas alternas."""
    for idx, w in enumerate(col_widths):
        table.columns[idx].width = Inches(w)

    for c_idx, h_text in enumerate(headers):
        cell = table.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = CHARCOAL
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.text = h_text
        p.font.name = "Segoe UI"
        p.font.size = Pt(font_size)
        p.font.bold = True
        p.font.color.rgb = WHITE

    for r_idx, row_vals in enumerate(rows, start=1):
        bg = WHITE if r_idx % 2 == 1 else BG_LIGHT
        for c_idx, val in enumerate(row_vals):
            cell = table.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.text = val
            p.font.name = "Segoe UI"
            p.font.size = Pt(font_size)
            p.font.color.rgb = CHARCOAL
            if c_idx == 0:
                p.font.bold = True


def _build_slide_1(prs: Presentation, data: dict[str, Any]) -> None:
    """Diapositiva 1: Portada, pregunta de negocio y 4 KPIs de impacto."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    hero = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(3.75))
    hero.fill.solid()
    hero.fill.fore_color.rgb = CHARCOAL
    hero.line.fill.background()

    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.20), Inches(3.75))
    bar.fill.solid()
    bar.fill.fore_color.rgb = GOLD
    bar.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(0.65), Inches(0.45), Inches(12.0), Inches(2.95))
    tf = tb.text_frame
    tf.word_wrap = True
    p0 = tf.paragraphs[0]
    p0.text = "PRUEBA TÉCNICA CIENCIA DE DATOS · TALENTO B BANCOLOMBIA 2027-1"
    p0.font.name = "Segoe UI"
    p0.font.size = Pt(12)
    p0.font.bold = True
    p0.font.color.rgb = GOLD

    p1 = tf.add_paragraph()
    p1.text = "Operación Centinela"
    p1.font.name = "Segoe UI"
    p1.font.size = Pt(38)
    p1.font.bold = True
    p1.font.color.rgb = WHITE
    p1.space_before = Pt(6)

    p2 = tf.add_paragraph()
    p2.text = "¿Qué operaciones de compra deberían revisarse primero antes del cierre mensual y por qué?"
    p2.font.name = "Segoe UI"
    p2.font.size = Pt(17)
    p2.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)
    p2.space_before = Pt(8)

    p3 = tf.add_paragraph()
    p3.text = "Santiago Jaramillo  |  Arquitectura DuckDB + SQL + Modelo Multinomial Híbrido Explicable"
    p3.font.name = "Segoe UI"
    p3.font.size = Pt(12.5)
    p3.font.color.rgb = RGBColor(0xA0, 0xAE, 0xC0)
    p3.space_before = Pt(16)

    res = data["res"]
    orp = data["orp"]
    ev = data["eval"]
    bench = data["bench"]
    ca_cnt = int(res["nivel_prioridad"].isin(["CRITICA", "ALTA"]).sum())
    alta_r = ev["oot_validation"]["models_comparison"]["hibrido_final"]["alta_severity_recall_at_10pct"] * 100.0
    orp_bn = orp["valor_factura"].sum() / 1e9

    kpis = [
        ("1,320,698", "Registros integrados", f"150,000 órdenes en ABT; 8/8 controles con diff = 0.0 en {bench['metadata']['total_elapsed_seconds']}s.", BLUE),
        (f"{alta_r:.0f}%", "Captura Sev. Alta @10%", "100% de sobrefacturación en decil 10 OOT vs 9.6% del riesgo_maestro.", EMERALD),
        (f"{ca_cnt:,}", "Foco CRITICA + ALTA", f"Solo {ca_cnt/len(res)*100:.1f}% de las {len(res):,} órdenes de cierre (337 Críticas + 1,881 Altas).", CORAL),
        (f"{len(orp):,}", "Facturas sin id_orden", f"Control auxiliar por ${orp_bn:.2f}B COP (56 con descuadre contable).", AMBER),
    ]
    for idx, (val, lbl, det, col) in enumerate(kpis):
        _add_kpi_card(slide, 0.45 + idx * 3.16, 4.15, 2.95, 2.55, val, lbl, det, col)

    _add_footer(slide, 1)


def _build_slide_2(prs: Presentation, data: dict[str, Any]) -> None:
    """Diapositiva 2: Calidad de datos, arquitectura SQL/DuckDB y 8 controles de reconciliación."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_header(
        slide,
        "Calidad de Datos, Arquitectura SQL y Reconciliación Exacta",
        "Pre-agregación independiente por orden en DuckDB + aritmética DECIMAL(38,4) sin fuga temporal",
    )

    # Flujo de 5 bloques en la parte superior
    steps = [
        ("1. Fuentes Crudas", "10 CSV · 1,320,698 filas\nLectura texto all_varchar"),
        ("2. Limpieza y Llaves", "UPPER(TRIM), pos int\nDeduplicación PK exacta"),
        ("3. Pre-agregación", "CTEs independientes\nSin deduplicar detalle_fac"),
        ("4. ABT + Auxiliar", "150,000 órdenes × 84 cols\n+ 1,200 facturas sin OC"),
        ("5. 8 Controles OK", "DECIMAL(38,4) diff = 0.0\n0 columnas con leakage"),
    ]
    for idx, (st_title, st_body) in enumerate(steps):
        left = 0.45 + idx * 2.53
        box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(1.22), Inches(2.35), Inches(1.12))
        box.fill.solid()
        box.fill.fore_color.rgb = BG_LIGHT if idx < 4 else RGBColor(0xE8, 0xF5, 0xEE)
        box.line.color.rgb = BLUE if idx < 4 else EMERALD
        box.line.width = Pt(1.4)
        tf = box.text_frame
        tf.word_wrap = True
        p1 = tf.paragraphs[0]
        p1.text = st_title
        p1.font.name = "Segoe UI"
        p1.font.size = Pt(11)
        p1.font.bold = True
        p1.font.color.rgb = CHARCOAL
        p2 = tf.add_paragraph()
        p2.text = st_body
        p2.font.name = "Segoe UI"
        p2.font.size = Pt(9.5)
        p2.font.color.rgb = SLATE

    # Tabla ejecutiva de hallazgos críticos y tratamiento
    rows = [
        ["Duplicados PK vs detalle_facturas", "1,051 llaves PK repetidas en 4 tablas; 18,243 filas repetidas en detalle_facturas.", "Deduplicar PK exactas; NO deduplicar detalle_facturas (reconcilia 75k facturas a diff = 0.0)."],
        ["Llaves, tipos y anomalías", "' OC00000445', fecha '2026-13-05', recepción -2.0, proveedor huérfano P9999999.", "Normalizar llaves (recupera 3 cruces) y preservar anomalías como banderas de control."],
        ["Descuadres contables", "1,647 facturas ANULADA con saldo neto > 0; 1,375 PAGADA/REGISTRADA en 0.", "Pre-agregar movimientos por factura/orden y activar flag_descuadre_contable."],
        ["Monedas mixtas (COP/USD/EUR)", "Órdenes en 3 monedas sin TRM oficial; riesgo_maestro no predice el riesgo real.", "Ratios adimensionales y percentil_valor_moneda dentro de cada moneda."],
        ["Fuga temporal (data leakage)", "estado_gestion, fecha_cierre, fecha_extraccion (+10 a +30d), fecha_carga.", "Exclusión estricta en SQL y validación automática anti_leakage_schema en pruebas."],
    ]
    tbl_shape = slide.shapes.add_table(len(rows) + 1, 3, Inches(0.45), Inches(2.58), Inches(12.43), Inches(4.25))
    _style_table(
        tbl_shape.table,
        [2.75, 4.75, 4.93],
        ["Hallazgo en datos (1,32M)", "Evidencia cuantificada", "Decisión arquitectónica y control"],
        rows,
        font_size=10.5,
    )
    _add_footer(slide, 2)


def _build_slide_3(prs: Presentation, data: dict[str, Any], fig1_path: Path, fig2_path: Path) -> None:
    """Diapositiva 3: Modelo híbrido explicable y validación Out-of-Time."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_header(
        slide,
        "Modelo Híbrido Explicable y Validación Out-of-Time",
        "Entrenamiento Ene–Jul (95,448) → Validación ciega Ago–Sep (27,368) · Reentrenamiento Ene–Sep (122,816)",
    )

    slide.shapes.add_picture(str(fig1_path), Inches(0.45), Inches(1.16), width=Inches(6.10))
    slide.shapes.add_picture(str(fig2_path), Inches(6.78), Inches(1.16), width=Inches(6.10))

    ev = data["eval"]
    per_cls = ev["oot_validation"]["multinomial_per_class_oot"]
    banner = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.45), Inches(5.35), Inches(12.43), Inches(1.55))
    banner.fill.solid()
    banner.fill.fore_color.rgb = BG_LIGHT
    banner.line.color.rgb = BORDER_GRAY

    tf = banner.text_frame
    tf.word_wrap = True
    p1 = tf.paragraphs[0]
    p1.text = "Fórmula transparente [0–100]:  70·P(incidencia) + 20·P(SOBREFACT) + 8·P(REC_INCOMP) + min(15, controles_calidad/contables) + 5·percentil_moneda"
    p1.font.name = "Segoe UI"
    p1.font.size = Pt(11.5)
    p1.font.bold = True
    p1.font.color.rgb = CHARCOAL

    p2 = tf.add_paragraph()
    p2.text = (
        f"• Desempeño OOT por tipo: SOBREFACTURACION AUC = {per_cls['SOBREFACTURACION']['roc_auc']:.3f} | "
        f"RECEPCION_INCOMPLETA AUC = {per_cls['RECEPCION_INCOMPLETA']['roc_auc']:.3f} | "
        f"REGISTRO_TARDIO AUC = {per_cls['REGISTRO_TARDIO']['roc_auc']:.3f}."
    )
    p2.font.name = "Segoe UI"
    p2.font.size = Pt(10.5)
    p2.font.color.rgb = BLUE
    p2.space_before = Pt(6)

    p3 = tf.add_paragraph()
    p3.text = (
        f"• Eficiencia: proyección de 29/84 columnas + parametrización con clase base fija redujo el modelado de 31.7s a "
        f"{ev['metadata']['elapsed_seconds']:.2f}s (448.7 MB pico RSS en flujo completo)."
    )
    p3.font.name = "Segoe UI"
    p3.font.size = Pt(10.5)
    p3.font.color.rgb = SLATE
    p3.space_before = Pt(3)

    _add_footer(slide, 3)


def _build_slide_4(prs: Presentation, data: dict[str, Any], fig3_path: Path) -> None:
    """Diapositiva 4: Priorización operativa del cierre Oct–Nov y casos explicables."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_header(
        slide,
        "Priorización Operativa del Cierre (27,184 Órdenes) y Explicabilidad",
        "Enfoque accionable: 2,218 órdenes CRITICA + ALTA (8.2%) + trazabilidad fila a fila para negocio",
    )

    slide.shapes.add_picture(str(fig3_path), Inches(0.45), Inches(1.12), width=Inches(12.43))

    res = data["res"]
    top_crit = res.iloc[0]
    top_desc = res[res["razon_principal"] == "DESCUADRE_CONTABLE"].iloc[0]
    anom = res[res["id_orden"] == "OC00000334"].iloc[0]

    def _concise_action(row: pd.Series) -> str:
        txt = str(row["explicacion_para_negocio"])
        head = txt.split(" Alertas:")[0].split(" Acción:")[0]
        action = txt.split("Acción: ")[-1] if "Acción: " in txt else ""
        return f"{head} Acción: {action}".strip()

    sample_rows = [
        [
            str(top_crit["id_orden"]),
            f"{top_crit['puntaje_prioridad']:.1f} ({top_crit['nivel_prioridad']})",
            str(top_crit["razon_principal"]),
            f"{top_crit['valor_pedido_total']:,.0f} {top_crit['moneda']}",
            _concise_action(top_crit),
        ],
        [
            str(top_desc["id_orden"]),
            f"{top_desc['puntaje_prioridad']:.1f} ({top_desc['nivel_prioridad']})",
            str(top_desc["razon_principal"]),
            f"{top_desc['valor_pedido_total']:,.0f} {top_desc['moneda']}",
            _concise_action(top_desc),
        ],
        [
            str(anom["id_orden"]),
            f"{anom['puntaje_prioridad']:.1f} ({anom['nivel_prioridad']})",
            str(anom["razon_principal"]),
            f"{anom['valor_pedido_total']:,.0f} {anom['moneda']}",
            _concise_action(anom),
        ],
    ]
    tbl_shape = slide.shapes.add_table(4, 5, Inches(0.45), Inches(4.52), Inches(12.43), Inches(2.40))
    _style_table(
        tbl_shape.table,
        [1.35, 1.45, 2.55, 1.78, 5.30],
        ["id_orden", "Puntaje (Nivel)", "Razón principal", "Monto pedido", "Explicación accionable para negocio"],
        sample_rows,
        font_size=9.5,
    )
    _add_footer(slide, 4)


def _build_slide_5(prs: Presentation) -> None:
    """Diapositiva 5: Supuestos, declaración transparente de IA y evolución recurrente."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_header(
        slide,
        "Gobierno, Uso Transparente de IA y Evolución a Producción",
        "Supuestos validados, preguntas al dueño funcional y hoja de ruta de ejecución mensual",
    )

    cards = [
        (
            "Supuestos y Preguntas a Negocio",
            BLUE,
            [
                "• Sin TRM oficial: se prioriza por ratios adimensionales y percentil por moneda (solicitar TRM de cierre).",
                "• Cuentas con admite_recepcion = 0 tienen recepciones en ~78% de posiciones: validar regla contable.",
                "• 1,200 facturas sin id_orden ($24.85B COP): reportadas en facturas_sin_orden.csv.",
                "• Etiquetas solo Ene–Sep: Oct–Nov + OC00000334 conforman la cohorte operativa de cierre.",
            ],
        ),
        (
            "Uso de IA y Validación Rigurosa",
            EMERALD,
            [
                "• IA usada como par de programación en auditoría, ETL SQL/DuckDB, modelado y pruebas.",
                "• Validación independiente: la IA propuso deduplicar tablas; auditoría probó que detalle_facturas NO debe deduplicarse.",
                "• Detección de deriva float64 en 10^14: corregida con DECIMAL(38,4) hasta diff = 0.0.",
                "• 14 pruebas automatizadas (unitarias, negativas anti-leakage, integración 1.32M y E2E).",
            ],
        ),
        (
            "Siguiente Incremento Recurrente",
            AMBER,
            [
                "• Comando productivo: python -m src.pipeline --skip-audit (~9.0s por corrida).",
                "• Ventanas de cierre: ejecución automática en D-5 (alerta temprana) y D-2 (cierre definitivo).",
                "• Contratos de datos: bloqueo previo ante fechas inválidas, llaves huérfanas o columnas faltantes.",
                "• Ciclo de mejora: monitoreo mensual de drift (PSI) y captura de hallazgos reales para reentrenar.",
            ],
        ),
    ]

    for idx, (c_title, c_color, bullets) in enumerate(cards):
        left = 0.45 + idx * 4.21
        card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(1.28), Inches(4.00), Inches(5.45))
        card.fill.solid()
        card.fill.fore_color.rgb = BG_LIGHT
        card.line.color.rgb = BORDER_GRAY

        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(1.28), Inches(4.00), Inches(0.11))
        bar.fill.solid()
        bar.fill.fore_color.rgb = c_color
        bar.line.fill.background()

        tb = slide.shapes.add_textbox(Inches(left + 0.18), Inches(1.55), Inches(3.64), Inches(5.00))
        tf = tb.text_frame
        tf.word_wrap = True
        p0 = tf.paragraphs[0]
        p0.text = c_title
        p0.font.name = "Segoe UI"
        p0.font.size = Pt(15)
        p0.font.bold = True
        p0.font.color.rgb = CHARCOAL
        p0.space_after = Pt(10)

        for b_txt in bullets:
            pb = tf.add_paragraph()
            pb.text = b_txt
            pb.font.name = "Segoe UI"
            pb.font.size = Pt(12)
            pb.font.color.rgb = SLATE
            pb.space_before = Pt(12)

    _add_footer(slide, 5)


def generate_figures_and_presentation(
    docs_dir: Path = DOCS_DIR,
    outputs_dir: Path = OUTPUTS_DIR,
    figures_dir: Path | None = None,
    pptx_path: Path | None = None,
) -> dict[str, str]:
    """Genera las 3 figuras PNG y la presentación de 5 diapositivas en formato 16:9."""
    fig_dir = figures_dir or (docs_dir / "figures")
    deck_path = pptx_path or (docs_dir / "Presentacion_Operacion_Centinela.pptx")

    data = _load_inputs(docs_dir, outputs_dir)
    fig1 = fig_dir / "fig1_oot_comparison.png"
    fig2 = fig_dir / "fig2_calibration_deciles.png"
    fig3 = fig_dir / "fig3_cierre_priorizacion.png"

    _generate_fig1_oot_comparison(data["eval"], fig1)
    _generate_fig2_calibration_deciles(data["eval"], fig2)
    _generate_fig3_cierre_priorizacion(data["res"], fig3)

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    _build_slide_1(prs, data)
    _build_slide_2(prs, data)
    _build_slide_3(prs, data, fig1, fig2)
    _build_slide_4(prs, data, fig3)
    _build_slide_5(prs)

    deck_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(deck_path))
    return {
        "fig1": str(fig1),
        "fig2": str(fig2),
        "fig3": str(fig3),
        "pptx": str(deck_path),
    }


def main(argv: list[str] | None = None) -> int:
    """Punto de entrada CLI para regenerar gráficos ejecutivos y presentación."""
    parser = argparse.ArgumentParser(description="Generador de figuras y presentación — Operación Centinela")
    parser.add_argument("--docs-dir", type=Path, default=DOCS_DIR)
    parser.add_argument("--outputs-dir", type=Path, default=OUTPUTS_DIR)
    parser.add_argument("--pptx", type=Path, default=DOCS_DIR / "Presentacion_Operacion_Centinela.pptx")
    args = parser.parse_args(argv)
    artifacts = generate_figures_and_presentation(
        docs_dir=args.docs_dir,
        outputs_dir=args.outputs_dir,
        pptx_path=args.pptx,
    )
    print("=== OPERACIÓN CENTINELA — REPORTES Y PRESENTACIÓN (PASO 6) ===")
    for key, val in artifacts.items():
        print(f"  {key:6s}: {val}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
