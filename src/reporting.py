"""Generación de visualizaciones ejecutivas y presentación orientada a negocio — Operación Centinela."""

from __future__ import annotations

import argparse
import csv
import json
import math
import shutil
import subprocess
import sys
import tempfile
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

import matplotlib

matplotlib.use("Agg")

import matplotlib.patches as patches
import matplotlib.pyplot as plt
import numpy as np
from matplotlib.path import Path as MplPath
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from src.config import DOCS_DIR, OUTPUTS_DIR, PROJECT_ROOT

plt.rcParams.update(
    {
        "font.family": "sans-serif",
        "font.sans-serif": ["Segoe UI", "DejaVu Sans"],
        "axes.unicode_minus": False,
    }
)

# ---------------------------------------------------------------------------
# Identidad visual ejecutiva en carbón oscuro (#0B0F17) y colores semánticos
# ---------------------------------------------------------------------------

FONT_DISPLAY = "Bahnschrift"
FONT_BODY = "Segoe UI"

SLIDE_W = 13.333
SLIDE_H = 7.500
MARGIN_X = 0.62
CONTENT_W = SLIDE_W - (2 * MARGIN_X)  # 12.093 in

HEX_CARBON = "#0B0F17"
HEX_SURFACE = "#101826"
HEX_NODE = "#131D2E"
HEX_NODE_BORDER = "#2A3A52"
HEX_RULE = "#1E293B"

HEX_YELLOW = "#FDDA24"
HEX_EMERALD = "#10B981"
HEX_RED = "#EF4444"
HEX_SKY = "#38BDF8"
HEX_AMBER = "#D97706"

RGB_CARBON = RGBColor(0x0B, 0x0F, 0x17)
RGB_SURFACE = RGBColor(0x10, 0x18, 0x26)
RGB_RULE = RGBColor(0x1E, 0x29, 0x3B)

RGB_YELLOW = RGBColor(0xFD, 0xDA, 0x24)
RGB_EMERALD = RGBColor(0x10, 0xB9, 0x81)
RGB_RED = RGBColor(0xEF, 0x44, 0x44)
RGB_SKY = RGBColor(0x38, 0xBD, 0xF8)

RGB_WHITE = RGBColor(0xF8, 0xFA, 0xFC)
RGB_LIGHT = RGBColor(0xCB, 0xD5, 0xE1)
RGB_MUTED = RGBColor(0x94, 0xA3, 0xB8)
RGB_DIM = RGBColor(0x64, 0x74, 0x8B)


# ---------------------------------------------------------------------------
# Utilidades de formato numérico (estilo ejecutivo español)
# ---------------------------------------------------------------------------

def _fmt_int(value: int | float) -> str:
    return f"{int(round(value)):,}".replace(",", ".")


def _fmt_dec(value: float, decimals: int = 1) -> str:
    formatted = f"{value:,.{decimals}f}"
    return formatted.replace(",", "X").replace(".", ",").replace("X", ".")


def _fmt_pct(ratio: float, decimals: int = 1, is_fraction: bool = True) -> str:
    val = ratio * 100.0 if is_fraction else ratio
    return f"{_fmt_dec(val, decimals)} %"


def _fmt_bill_cop(value: float) -> str:
    """Formatea valores en billones españoles (10^12) o miles de millones."""
    if abs(value) >= 1e12:
        return f"${_fmt_dec(value / 1e12, 2)} bill."
    if abs(value) >= 1e9:
        return f"${_fmt_dec(value / 1e9, 2)} mil M"
    return f"${_fmt_dec(value / 1e6, 1)} M"


# ---------------------------------------------------------------------------
# Carga consolidada y verificada de insumos reales
# ---------------------------------------------------------------------------

def _load_inputs(docs_dir: Path, outputs_dir: Path) -> dict[str, Any]:
    """Carga JSONs y CSVs verificados del pipeline para gráficos y láminas."""
    audit = json.loads((docs_dir / "audit_summary.json").read_text(encoding="utf-8"))
    recon = json.loads((docs_dir / "reconciliation_report.json").read_text(encoding="utf-8"))
    model = json.loads((docs_dir / "model_evaluation.json").read_text(encoding="utf-8"))
    bench = json.loads((docs_dir / "pipeline_benchmark.json").read_text(encoding="utf-8"))

    with (outputs_dir / "resultado_priorizacion.csv").open(encoding="utf-8", newline="") as fh:
        priorizacion_rows = list(csv.DictReader(fh))

    with (outputs_dir / "facturas_sin_orden.csv").open(encoding="utf-8", newline="") as fh:
        orphan_rows = list(csv.DictReader(fh))

    tier_counts = Counter(r["nivel_prioridad"] for r in priorizacion_rows)
    focus_rows = [r for r in priorizacion_rows if r["nivel_prioridad"] in ("CRITICA", "ALTA")]
    focus_reasons = Counter(r["razon_principal"] for r in focus_rows)
    focus_moneda_cnt = Counter(r["moneda"] for r in focus_rows)
    focus_moneda_sum: dict[str, float] = defaultdict(float)
    for row in focus_rows:
        focus_moneda_sum[row["moneda"]] += float(row["valor_pedido_total"])

    by_id = {r["id_orden"]: r for r in priorizacion_rows}
    cases = {
        oid: by_id[oid]
        for oid in ("OC00021826", "OC00047048", "OC00000334")
        if oid in by_id
    }

    orphan_sum = sum(float(r["valor_factura"]) for r in orphan_rows)
    orphan_descuadres = sum(
        1 for r in orphan_rows if str(r["flag_descuadre_contable"]).strip().lower() in ("1", "true")
    )

    descuadre_count = sum(
        row["n_facturas"]
        for row in audit["reconciliations_and_cardinality"]["movimientos_vs_facturas"]
        if (row["estado_factura"] == "ANULADA" and row["net_eq_valor_factura"] > 0)
        or (row["estado_factura"] in ("PAGADA", "REGISTRADA") and row["net_eq_zero"] > 0)
    )

    return {
        "audit": audit,
        "recon": recon,
        "model": model,
        "bench": bench,
        "tier_counts": dict(tier_counts),
        "n_focus": len(focus_rows),
        "n_cierre": len(priorizacion_rows),
        "focus_reasons": dict(focus_reasons),
        "focus_moneda_cnt": dict(focus_moneda_cnt),
        "focus_moneda_sum": dict(focus_moneda_sum),
        "orphan_count": len(orphan_rows),
        "orphan_sum": orphan_sum,
        "orphan_descuadres": orphan_descuadres,
        "descuadre_count": descuadre_count,
        "recon_checks": recon["reconciliation"].get("checks", []),
        "cases": cases,
    }


# ---------------------------------------------------------------------------
# Helpers de rasterizado seguro y exportación GIF sin bucle infinito
# ---------------------------------------------------------------------------

def _ease_out_cubic(t: float) -> float:
    return 1.0 - pow(1.0 - max(0.0, min(1.0, t)), 3)


def _fig_to_image(fig: plt.Figure, dpi: int) -> Image.Image:
    fig.canvas.draw()
    w, h = fig.canvas.get_width_height()
    buf = np.frombuffer(fig.canvas.buffer_rgba(), dtype=np.uint8).reshape(h, w, 4)
    return Image.fromarray(buf, mode="RGBA").convert("RGB")


def _save_animated_gif(
    frames: list[Image.Image],
    gif_path: Path,
    frame_ms: int = 40,
    hold_ms: int = 1600,
) -> None:
    """Guarda GIF sin extensión NETSCAPE2.0 (una sola reproducción) con paleta MEDIANCUT fiel."""
    if not frames:
        raise ValueError("La lista de fotogramas para el GIF no puede estar vacía.")
    ordered = [frames[-1].copy(), *frames]
    quantized = [
        img.quantize(colors=256, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.NONE)
        for img in ordered
    ]
    durations = [20] + [frame_ms] * (len(quantized) - 2) + [hold_ms]
    quantized[0].save(
        gif_path,
        format="GIF",
        save_all=True,
        append_images=quantized[1:],
        duration=durations,
        disposal=2,
        optimize=True,
    )


# ---------------------------------------------------------------------------
# Figura 0 — Radar Polar de Foco Antes del Cierre (Diapositiva 1)
# ---------------------------------------------------------------------------

def _render_fig0_frame(data: dict[str, Any], progress: float, dpi: int) -> Image.Image:
    ease = _ease_out_cubic(progress)
    fig = plt.figure(figsize=(6.15, 6.70), dpi=dpi, facecolor=HEX_CARBON)
    ax = fig.add_axes([0.02, 0.02, 0.96, 0.96], facecolor=HEX_CARBON)
    ax.set_xlim(-1.18, 1.18)
    ax.set_ylim(-1.26, 1.24)
    ax.set_aspect("equal")
    ax.axis("off")

    for r in (0.30, 0.50, 0.72, 0.94):
        ax.add_patch(patches.Circle((0, 0), r, fill=False, edgecolor="#162133", lw=0.95))
    for angle_deg in range(0, 360, 45):
        rad = math.radians(angle_deg)
        ax.plot(
            [0.30 * math.cos(rad), 0.95 * math.cos(rad)],
            [0.30 * math.sin(rad), 0.95 * math.sin(rad)],
            color="#131C2B",
            lw=0.75,
        )

    # Arco exterior esmeralda (alcance de protección del sistema)
    ax.add_patch(patches.Arc((0, 0), 2.04, 2.04, theta1=0, theta2=360, edgecolor="#172233", lw=5.5))
    sweep_deg = 360.0 * ease
    if sweep_deg > 1.0:
        n_seg = max(8, int(sweep_deg / 3))
        th = np.linspace(math.pi / 2, math.pi / 2 - math.radians(sweep_deg), n_seg)
        ax.plot(1.02 * np.cos(th), 1.02 * np.sin(th), color=HEX_EMERALD, lw=5.5, solid_capstyle="round")

    # Cuña sectorial del 8,2 % de foco antes del cierre (2.218 / 27.184 órdenes)
    sector_start = 23.3
    sector_span = 29.4
    revealed_span = sector_span * min(1.0, ease * 1.15)
    if revealed_span > 0.5:
        wedge = patches.Wedge(
            (0, 0),
            0.94,
            sector_start,
            sector_start + revealed_span,
            width=0.64,
            facecolor=HEX_YELLOW,
            alpha=0.13 * min(1.0, ease * 1.2),
            edgecolor=HEX_YELLOW,
            lw=1.35,
        )
        ax.add_patch(wedge)
        for deg in (sector_start, sector_start + revealed_span):
            rad = math.radians(deg)
            ax.plot(
                [0.30 * math.cos(rad), 0.96 * math.cos(rad)],
                [0.30 * math.sin(rad), 0.96 * math.sin(rad)],
                color=HEX_YELLOW,
                lw=1.25,
                alpha=0.82,
            )

    rng = np.random.default_rng(2027)
    n_bg = 245
    ang_bg = rng.uniform(0, 2 * np.pi, n_bg)
    rad_bg = rng.uniform(0.34, 0.91, n_bg)
    in_beam = ((np.degrees(ang_bg) % 360) >= sector_start - 2) & (
        (np.degrees(ang_bg) % 360) <= sector_start + sector_span + 2
    )
    ang_bg = ang_bg[~in_beam]
    rad_bg = rad_bg[~in_beam]
    ax.scatter(
        rad_bg * np.cos(ang_bg),
        rad_bg * np.sin(ang_bg),
        s=14,
        color="#2B3A4E",
        alpha=0.65 * ease,
        edgecolors="none",
        zorder=3,
    )

    n_alta = 19
    ang_alta = np.radians(np.linspace(sector_start + 3.0, sector_start + sector_span - 3.0, n_alta))
    rad_alta = rng.uniform(0.38, 0.89, n_alta)
    show_a = max(0, int(round(n_alta * min(1.0, max(0.0, (ease - 0.15) / 0.75)))))
    if show_a > 0:
        xa = rad_alta[:show_a] * np.cos(ang_alta[:show_a])
        ya = rad_alta[:show_a] * np.sin(ang_alta[:show_a])
        ax.scatter(xa, ya, s=72, color=HEX_YELLOW, alpha=0.20, edgecolors="none", zorder=4)
        ax.scatter(xa, ya, s=26, color=HEX_YELLOW, alpha=0.96, edgecolors="none", zorder=5)

    crit_pts = [(0.52, 31.0), (0.67, 42.5), (0.78, 35.5), (0.86, 46.5)]
    show_c = max(0, int(round(len(crit_pts) * min(1.0, max(0.0, (ease - 0.35) / 0.55)))))
    for r_c, deg_c in crit_pts[:show_c]:
        rc = math.radians(deg_c)
        xc, yc = r_c * math.cos(rc), r_c * math.sin(rc)
        ax.scatter([xc], [yc], s=195, color=HEX_RED, alpha=0.24, edgecolors="none", zorder=5)
        ax.scatter([xc], [yc], s=50, color=HEX_RED, edgecolors="#F8FAFC", linewidths=0.9, zorder=6)

    # Lectura central limpia para negocio
    core = patches.Circle((0, 0), 0.285, facecolor=HEX_CARBON, edgecolor=HEX_NODE_BORDER, lw=1.4, zorder=7)
    ax.add_patch(core)
    pct_val = 8.2 * ease
    ax.text(
        0,
        0.075,
        f"{_fmt_dec(pct_val, 1)} %",
        ha="center",
        va="center",
        color=HEX_YELLOW,
        fontsize=21.5,
        fontweight="bold",
        fontfamily=FONT_DISPLAY,
        zorder=8,
    )
    ax.text(
        0,
        -0.055,
        f"{_fmt_int(round(data['n_focus'] * ease))} órdenes",
        ha="center",
        va="center",
        color="#F8FAFC",
        fontsize=8.6,
        fontweight="bold",
        zorder=8,
    )
    ax.text(
        0,
        -0.148,
        f"de {_fmt_int(data['n_cierre'])} en cierre",
        ha="center",
        va="center",
        color="#94A3B8",
        fontsize=7.6,
        zorder=8,
    )

    ax.text(
        0,
        1.145,
        "FOCO DEL EQUIPO ANTES DEL CIERRE",
        ha="center",
        va="center",
        color=HEX_EMERALD,
        fontsize=9.2,
        fontweight="bold",
        alpha=min(1.0, ease * 1.4),
    )

    n_crit = data["tier_counts"].get("CRITICA", 337)
    n_alta_cnt = data["tier_counts"].get("ALTA", 1881)
    n_rest = data["n_cierre"] - data["n_focus"]
    leg_alpha = min(1.0, ease * 1.3)
    ax.scatter([-0.94], [-1.16], s=28, color=HEX_RED, alpha=leg_alpha, clip_on=False)
    ax.text(
        -0.88,
        -1.16,
        f"{_fmt_int(n_crit)} Críticas",
        ha="left",
        va="center",
        color="#FCA5A5",
        fontsize=8.6,
        fontweight="bold",
        alpha=leg_alpha,
    )
    ax.scatter([-0.24], [-1.16], s=28, color=HEX_YELLOW, alpha=leg_alpha, clip_on=False)
    ax.text(
        -0.18,
        -1.16,
        f"{_fmt_int(n_alta_cnt)} Altas",
        ha="left",
        va="center",
        color=HEX_YELLOW,
        fontsize=8.6,
        fontweight="bold",
        alpha=leg_alpha,
    )
    ax.scatter([0.36], [-1.16], s=28, color="#64748B", alpha=leg_alpha, clip_on=False)
    ax.text(
        0.42,
        -1.16,
        f"{_fmt_int(n_rest)} Seg. normal",
        ha="left",
        va="center",
        color="#94A3B8",
        fontsize=8.5,
        alpha=leg_alpha,
    )

    img = _fig_to_image(fig, dpi=dpi)
    plt.close(fig)
    return img


def _generate_fig0_cover_radar(
    data: dict[str, Any],
    figures_dir: Path,
    animated: bool,
) -> tuple[Path, Path | None]:
    png_path = figures_dir / "fig0_cover_radar.png"
    _render_fig0_frame(data, progress=1.0, dpi=350).save(png_path)
    gif_path: Path | None = None
    if animated:
        gif_path = figures_dir / "fig0_cover_radar.gif"
        n_frames = 34
        frames = [
            _render_fig0_frame(data, progress=(idx / (n_frames - 1)), dpi=150)
            for idx in range(n_frames)
        ]
        _save_animated_gif(frames, gif_path, frame_ms=40, hold_ms=1600)
    return png_path, gif_path


# ---------------------------------------------------------------------------
# Figura 1 — Flujo Sankey de Confianza Contable en Español Claro (Slide 2)
# ---------------------------------------------------------------------------

def _draw_bezier_ribbon(
    ax: plt.Axes,
    x0: float,
    x1: float,
    y0_bot: float,
    y0_top: float,
    y1_bot: float,
    y1_top: float,
    color: str,
    alpha: float = 0.24,
    zorder: int = 2,
) -> None:
    xm = (x0 + x1) * 0.5
    verts = [
        (x0, y0_top),
        (xm, y0_top),
        (xm, y1_top),
        (x1, y1_top),
        (x1, y1_bot),
        (xm, y1_bot),
        (xm, y0_bot),
        (x0, y0_bot),
        (x0, y0_top),
    ]
    codes = [
        MplPath.MOVETO,
        MplPath.CURVE4,
        MplPath.CURVE4,
        MplPath.CURVE4,
        MplPath.LINETO,
        MplPath.CURVE4,
        MplPath.CURVE4,
        MplPath.CURVE4,
        MplPath.CLOSEPOLY,
    ]
    patch = patches.PathPatch(MplPath(verts, codes), facecolor=color, edgecolor="none", alpha=alpha, zorder=zorder)
    ax.add_patch(patch)


def _generate_fig1_architecture_sankey(data: dict[str, Any], figures_dir: Path) -> Path:
    """Dibuja el recorrido de los datos en español simple sin jerga SQL/técnica."""
    fig = plt.figure(figsize=(12.10, 4.35), dpi=350, facecolor=HEX_CARBON)
    ax = fig.add_axes([0.008, 0.02, 0.984, 0.96], facecolor=HEX_CARBON)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.axis("off")

    rc = data["audit"]["row_counts"]
    recon_sum = data["recon"]["reconciliation"]["summary"]

    stage_titles = [
        (10.5, "1 · 10 ARCHIVOS FUENTE\n1.320.698 filas", "#CBD5E1"),
        (36.8, "2 · LIMPIEZA Y CONTROL\nReglas de integridad", "#CBD5E1"),
        (60.2, "3 · VISTA POR ORDEN\n1 fila = 1 orden única", "#CBD5E1"),
        (88.4, "4 · CUADRE EXACTO = 0,0\n8/8 controles aprobados", HEX_EMERALD),
    ]
    for sx, stitle, scol in stage_titles:
        ax.text(
            sx,
            96.5,
            stitle,
            ha="center",
            va="top",
            color=scol,
            fontsize=9.1,
            fontweight="bold",
            linespacing=1.25,
        )

    blocks = [
        ("Posiciones de orden", rc["posiciones_orden"], 16.0, HEX_NODE, HEX_NODE_BORDER, "#38BDF8"),
        ("Recepciones físicas", rc["recepciones"], 15.4, HEX_NODE, HEX_NODE_BORDER, "#38BDF8"),
        ("Órdenes de compra", rc["ordenes_compra"], 11.2, HEX_NODE, HEX_NODE_BORDER, "#475569"),
        ("Detalle de facturas (íntegro)", rc["detalle_facturas"], 10.4, "#0C2D48", HEX_SKY, HEX_SKY),
        ("Historial de fallas", rc["incidencias_historicas"], 9.8, HEX_NODE, HEX_NODE_BORDER, "#475569"),
        (
            "Facturas, contabilidad y maestros",
            rc["facturas"] + rc["movimientos_contables"] + rc["proveedores"] + rc["usuarios_areas"] + rc["catalogo_cuentas"],
            12.2,
            HEX_NODE,
            HEX_NODE_BORDER,
            "#475569",
        ),
    ]
    y_cursor = 84.5
    gap = 1.6
    source_spans: list[tuple[float, float, str]] = []
    for name, count, height, bg_c, edge_c, flow_c in blocks:
        y_bot = y_cursor - height
        rect = patches.FancyBboxPatch(
            (0.8, y_bot),
            19.6,
            height,
            boxstyle="round,pad=0.0,rounding_size=0.55",
            facecolor=bg_c,
            edgecolor=edge_c,
            lw=1.15 if edge_c == HEX_SKY else 0.9,
            zorder=4,
        )
        ax.add_patch(rect)
        ax.text(
            1.7,
            (y_bot + y_cursor) * 0.5,
            f"{name}\n{_fmt_int(count)}",
            ha="left",
            va="center",
            color="#F8FAFC",
            fontsize=8.5 if height > 10.5 else 7.9,
            fontweight="bold",
            linespacing=1.16,
            zorder=5,
        )
        source_spans.append((y_bot, y_cursor, flow_c))
        y_cursor = y_bot - gap

    # Etapa 2: Limpieza y control
    x2_l, x2_r = 32.0, 41.8
    clean_bot, clean_top = 24.5, 83.5
    rect_clean = patches.FancyBboxPatch(
        (x2_l, clean_bot),
        x2_r - x2_l,
        clean_top - clean_bot,
        boxstyle="round,pad=0.0,rounding_size=0.8",
        facecolor=HEX_SURFACE,
        edgecolor=HEX_SKY,
        lw=1.2,
        zorder=4,
    )
    ax.add_patch(rect_clean)
    ax.text(
        (x2_l + x2_r) * 0.5,
        54.0,
        "DATOS\nLIMPIOS\n\nCódigos unidos\nSin datos futuros\nMisma moneda",
        ha="center",
        va="center",
        color="#F8FAFC",
        fontsize=8.5,
        fontweight="bold",
        linespacing=1.28,
        zorder=5,
    )

    clean_span = clean_top - clean_bot
    total_h = sum(h for _, _, h, _, _, _ in blocks)
    cy = clean_top
    for y0_b, y0_t, col in source_spans:
        h_frac = ((y0_t - y0_b) / total_h) * clean_span
        _draw_bezier_ribbon(ax, 20.4, x2_l, y0_b, y0_t, cy - h_frac, cy, col, alpha=0.22)
        cy -= h_frac

    _draw_bezier_ribbon(ax, 25.8, 31.8, 25.0, 27.6, 10.0, 13.0, HEX_RED, alpha=0.52, zorder=3)
    ax.text(
        26.0,
        11.2,
        "-1.051 duplicados reales\nremovidos sin pérdida",
        ha="center",
        va="top",
        color="#FCA5A5",
        fontsize=8.0,
        fontweight="bold",
        linespacing=1.20,
    )

    # Etapa 3: Órdenes únicas vs. facturas sin orden
    x3_l, x3_r = 54.0, 66.4
    abt_bot, abt_top = 34.5, 83.5
    orp_bot, orp_top = 11.5, 26.0

    _draw_bezier_ribbon(ax, x2_r, x3_l, 34.0, 83.5, abt_bot, abt_top, HEX_SKY, alpha=0.22)
    _draw_bezier_ribbon(ax, x2_r, x3_l, 24.5, 34.0, orp_bot, orp_top, HEX_AMBER, alpha=0.30)

    rect_abt = patches.FancyBboxPatch(
        (x3_l, abt_bot),
        x3_r - x3_l,
        abt_top - abt_bot,
        boxstyle="round,pad=0.0,rounding_size=0.8",
        facecolor=HEX_NODE,
        edgecolor=HEX_YELLOW,
        lw=1.35,
        zorder=4,
    )
    ax.add_patch(rect_abt)
    ax.text(
        (x3_l + x3_r) * 0.5,
        59.0,
        f"ÓRDENES ÚNICAS\n{_fmt_int(recon_sum['abt_rows'])}\n\n"
        f"{_fmt_int(recon_sum['cohorte_historico_ene_sep'])} pasadas\n"
        f"{_fmt_int(recon_sum['cohorte_cierre_oct_nov'])} en cierre",
        ha="center",
        va="center",
        color="#F8FAFC",
        fontsize=8.8,
        fontweight="bold",
        linespacing=1.26,
        zorder=5,
    )

    rect_orp = patches.FancyBboxPatch(
        (x3_l, orp_bot),
        x3_r - x3_l,
        orp_top - orp_bot,
        boxstyle="round,pad=0.0,rounding_size=0.65",
        facecolor="#241C0C",
        edgecolor=HEX_YELLOW,
        lw=1.25,
        zorder=4,
    )
    ax.add_patch(rect_orp)
    ax.text(
        (x3_l + x3_r) * 0.5,
        (orp_bot + orp_top) * 0.5,
        f"{_fmt_int(data['orphan_count'])} FACTURAS\nSIN ORDEN (aparte)",
        ha="center",
        va="center",
        color=HEX_YELLOW,
        fontsize=8.1,
        fontweight="bold",
        linespacing=1.18,
        zorder=5,
    )

    # Etapa 4: Sello de cuadre exacto 0,0 y auxiliar
    x4_l, x4_r = 77.5, 99.2
    seal_bot, seal_top = 34.5, 83.5
    _draw_bezier_ribbon(ax, x3_r, x4_l, abt_bot, abt_top, seal_bot, seal_top, HEX_EMERALD, alpha=0.28)
    _draw_bezier_ribbon(ax, x3_r, x4_l, orp_bot, orp_top, 11.5, 26.0, HEX_AMBER, alpha=0.24)

    rect_seal = patches.FancyBboxPatch(
        (x4_l, seal_bot),
        x4_r - x4_l,
        seal_top - seal_bot,
        boxstyle="round,pad=0.0,rounding_size=0.95",
        facecolor="#0A241E",
        edgecolor=HEX_EMERALD,
        lw=2.1,
        zorder=4,
    )
    ax.add_patch(rect_seal)

    ax.text(
        (x4_l + x4_r) * 0.5,
        78.0,
        "CUADRE EXACTO · DIFF = 0,0",
        ha="center",
        va="center",
        color=HEX_EMERALD,
        fontsize=10.0,
        fontweight="bold",
        fontfamily=FONT_DISPLAY,
        zorder=5,
    )
    checks_summary = [
        ("Órdenes únicas", "150.000 = 150.000"),
        ("Valor pedido*", "$79,38 bill. (0,0)"),
        ("Facturación*", "$14,30 bill. (0,0)"),
        ("Contabilidad*", "$13,67 bill. (0,0)"),
        ("Ped. / recibida", "9,78 M / 7,64 M (0,0)"),
        ("Datos del futuro", "0 % bloqueados"),
    ]
    cy_lbl = 70.0
    for k_lbl, v_lbl in checks_summary:
        ax.scatter([x4_l + 1.2], [cy_lbl], s=22, color=HEX_EMERALD, edgecolors="none", zorder=5)
        ax.text(
            x4_l + 2.1,
            cy_lbl,
            f"{k_lbl}:",
            ha="left",
            va="center",
            color="#CBD5E1",
            fontsize=8.2,
            fontweight="bold",
            zorder=5,
        )
        ax.text(
            x4_r - 1.0,
            cy_lbl,
            v_lbl,
            ha="right",
            va="center",
            color="#F8FAFC",
            fontsize=8.2,
            fontweight="bold",
            zorder=5,
        )
        cy_lbl -= 6.2

    rect_aux = patches.FancyBboxPatch(
        (x4_l, 11.5),
        x4_r - x4_l,
        14.5,
        boxstyle="round,pad=0.0,rounding_size=0.65",
        facecolor="#1F190D",
        edgecolor=HEX_AMBER,
        lw=1.15,
        zorder=4,
    )
    ax.add_patch(rect_aux)
    ax.text(
        (x4_l + x4_r) * 0.5,
        18.75,
        f"{_fmt_bill_cop(data['orphan_sum'])} COP en {_fmt_int(data['orphan_count'])} facturas sin orden\n"
        f"{_fmt_int(data['orphan_descuadres'])} con descuadre contable aisladas aparte",
        ha="center",
        va="center",
        color="#FDE68A",
        fontsize=8.1,
        fontweight="bold",
        linespacing=1.24,
        zorder=5,
    )

    ax.text(
        99.2,
        4.2,
        "*Cifras nominales en divisas de origen sin inventar tasa de cambio.",
        ha="right",
        va="center",
        color="#94A3B8",
        fontsize=7.8,
        style="italic",
    )

    out_path = figures_dir / "fig1_architecture_sankey.png"
    _fig_to_image(fig, dpi=350).save(out_path)
    plt.close(fig)
    return out_path


# ---------------------------------------------------------------------------
# Figura 2 — Comparativa Directa Antes vs. Después + Curva por Grupos (Slide 3)
# ---------------------------------------------------------------------------

def _render_fig2_frame(data: dict[str, Any], progress: float, dpi: int) -> Image.Image:
    ease = _ease_out_cubic(progress)
    fig = plt.figure(figsize=(7.90, 5.72), dpi=dpi, facecolor=HEX_CARBON)

    mc = data["model"]["oot_validation"]["models_comparison"]
    base_cap = mc["baseline_riesgo_maestro"]["alta_severity_recall_at_10pct"] * 100.0
    hyb_cap = mc["hibrido_final"]["alta_severity_recall_at_10pct"] * 100.0
    base_prec = mc["baseline_riesgo_maestro"]["precision_at_10pct"] * 100.0
    hyb_prec = mc["hibrido_final"]["precision_at_10pct"] * 100.0
    base_rate = data["model"]["oot_validation"]["val_incidence_rate"] * 100.0

    # Panel superior: Comparativa ultra limpia Antes vs. Después en el 10 % superior
    ax1 = fig.add_axes([0.285, 0.545, 0.685, 0.390], facecolor=HEX_CARBON)
    ax1.set_xlim(0, 162)
    ax1.set_ylim(-0.35, 3.85)
    for spine in ("top", "right", "bottom"):
        ax1.spines[spine].set_visible(False)
    ax1.spines["left"].set_color(HEX_RULE)
    ax1.set_xticks([0, 25, 50, 75, 100])
    ax1.set_xticklabels(["0 %", "25 %", "50 %", "75 %", "100 %"], color="#94A3B8", fontsize=8.4)
    ax1.xaxis.grid(True, color="#162032", lw=0.85)
    ax1.set_axisbelow(True)

    y_pos = np.array([0.20, 1.05, 2.35, 3.20])
    vals = np.array([base_prec, hyb_prec, base_cap, hyb_cap])
    cols = ["#64748B", HEX_YELLOW, "#64748B", HEX_EMERALD]
    labels = [
        "Actual · Acierto",
        "Centinela · Acierto",
        "Actual · Severas",
        "Centinela · Severas",
    ]
    ax1.set_yticks(y_pos)
    ax1.set_yticklabels(labels, color="#F8FAFC", fontsize=9.0, fontweight="bold")
    ax1.tick_params(axis="y", length=0, pad=6)
    ax1.tick_params(axis="x", length=0, pad=3)

    # Franja suave destacando el bloque de Centinela
    ax1.axhspan(2.85, 3.55, facecolor="#0D211D", alpha=0.55 * ease, zorder=1)
    ax1.axhspan(0.70, 1.40, facecolor="#1F1B0D", alpha=0.50 * ease, zorder=1)
    ax1.axhline(1.72, color=HEX_RULE, lw=1.0, zorder=2)

    cur_vals = vals * ease
    ax1.barh(y_pos, cur_vals, height=0.50, color=cols, alpha=0.93, edgecolor="none", zorder=3)

    notes_right = [
        (f"{_fmt_dec(vals[0] * ease, 1)} %", "(azar: 17,7 %)", "#94A3B8"),
        (f"{_fmt_dec(vals[1] * ease, 1)} %", "(2,25× azar)", HEX_YELLOW),
        (f"{_fmt_dec(vals[2] * ease, 1)} %", "(indicador actual)", "#94A3B8"),
        (f"{_fmt_dec(vals[3] * ease, 1)} %", "(220/220 severas)", HEX_EMERALD),
    ]
    for yv, xv, (main_txt, sub_txt, col_txt) in zip(y_pos, cur_vals, notes_right):
        ax1.text(
            106.0,
            yv,
            f"{main_txt}  {sub_txt}",
            va="center",
            ha="left",
            color=col_txt,
            fontsize=8.6,
            fontweight="bold",
        )

    # Puente amarillo animado 9,6 % -> 100,0 %
    if ease > 0.35:
        alpha_br = min(1.0, (ease - 0.35) / 0.55)
        ax1.annotate(
            "",
            xy=(98.5, 3.12),
            xytext=(10.5, 2.42),
            arrowprops={
                "arrowstyle": "->",
                "color": HEX_YELLOW,
                "lw": 1.8,
                "connectionstyle": "arc3,rad=-0.20",
                "alpha": alpha_br,
            },
            zorder=4,
        )
        ax1.text(
            54.0,
            2.12,
            "10,5× más captura",
            ha="center",
            va="center",
            color=HEX_YELLOW,
            fontsize=8.5,
            fontweight="bold",
            alpha=alpha_br,
            bbox={"boxstyle": "round,pad=0.22", "facecolor": HEX_SURFACE, "edgecolor": HEX_YELLOW, "lw": 1.0},
            zorder=6,
        )

    ax1.text(0, 3.74, "EN EL 10 % SUPERIOR DE REVISIÓN: ANTES VS. DESPUÉS", color="#F8FAFC", fontsize=8.8, fontweight="bold")
    fig.text(
        0.035,
        0.785,
        "RIESGO SEVERO\nATRAPADO",
        color=HEX_EMERALD,
        fontsize=7.6,
        fontweight="bold",
        linespacing=1.15,
    )
    fig.text(
        0.035,
        0.595,
        "ACIERTO EN\nFALLAS REALES",
        color=HEX_YELLOW,
        fontsize=7.6,
        fontweight="bold",
        linespacing=1.15,
    )

    # Panel inferior: Grupos 1 al 10 (de menor a mayor riesgo)
    ax2 = fig.add_axes([0.10, 0.09, 0.815, 0.350], facecolor=HEX_CARBON)
    deciles = data["model"]["oot_validation"]["calibration_deciles_oot"]
    x_d = np.array([d["decil"] for d in deciles], dtype=float)
    prob_d = np.array([d["prob_media"] * 100.0 for d in deciles], dtype=float)
    real_d = np.array([d["tasa_incidencia_real"] * 100.0 for d in deciles], dtype=float)
    sobrefac = np.array([d["sobrefacturacion"] for d in deciles], dtype=float)

    ax2.set_xlim(0.5, 10.6)
    ax2.set_ylim(0, 52)
    for spine in ("top", "right"):
        ax2.spines[spine].set_visible(False)
    ax2.spines["left"].set_color(HEX_RULE)
    ax2.spines["bottom"].set_color(HEX_RULE)
    ax2.set_xticks(x_d)
    ax2.set_xticklabels([f"G{int(d)}" for d in x_d], color="#CBD5E1", fontsize=8.6, fontweight="bold")
    ax2.set_yticks([0, 15, 30, 45])
    ax2.set_yticklabels(["0 %", "15 %", "30 %", "45 %"], color="#94A3B8", fontsize=8.3)
    ax2.yaxis.grid(True, color="#162032", lw=0.85)
    ax2.tick_params(axis="both", length=0, pad=4)

    ax2_r = ax2.twinx()
    ax2_r.set_ylim(0, 540)
    for spine in ("top", "left", "bottom"):
        ax2_r.spines[spine].set_visible(False)
    ax2_r.spines["right"].set_color("#3F1D2B")
    ax2_r.set_yticks([0, 200, 400])
    ax2_r.set_yticklabels(["0", "200", "400"], color="#F87171", fontsize=8.0)
    ax2_r.tick_params(axis="y", length=0, pad=4)

    bar_progress = min(1.0, max(0.0, (ease - 0.30) / 0.70))
    ax2_r.bar(x_d, sobrefac * bar_progress, width=0.46, color=HEX_RED, alpha=0.84, zorder=2)

    ax2.axhline(base_rate, color="#64748B", linestyle=":", lw=1.15, zorder=1)
    ax2.text(1.05, base_rate + 1.8, f"Promedio real {_fmt_dec(base_rate, 1)} %", color="#94A3B8", fontsize=8.0)

    vis_x = 1.0 + 9.0 * ease
    mask_pts = x_d <= vis_x + 1e-6
    n_vis = int(np.sum(mask_pts))
    if n_vis >= 1:
        xv = x_d[:n_vis]
        pv = prob_d[:n_vis]
        rv = real_d[:n_vis]
        if n_vis < len(x_d):
            frac = vis_x - xv[-1]
            if frac > 0.01:
                xv = np.append(xv, vis_x)
                pv = np.append(pv, prob_d[n_vis - 1] + frac * (prob_d[n_vis] - prob_d[n_vis - 1]))
                rv = np.append(rv, real_d[n_vis - 1] + frac * (real_d[n_vis] - real_d[n_vis - 1]))
        ax2.fill_between(xv, 0, rv, color=HEX_SKY, alpha=0.12, zorder=2)
        ax2.plot(xv, rv, color=HEX_SKY, lw=2.5, marker="o", markersize=4.8, zorder=4)
        ax2.plot(xv, pv, color=HEX_YELLOW, lw=1.9, linestyle="--", zorder=5)

    if bar_progress > 0.45:
        ax2_r.text(
            9.52,
            408 * bar_progress + 14,
            "398 / 398\ncobros en exceso",
            ha="right",
            va="bottom",
            color="#FCA5A5",
            fontsize=8.0,
            fontweight="bold",
            alpha=min(1.0, bar_progress * 1.4),
            zorder=6,
        )

    ax2.text(0.55, 48.2, "CONCENTRACIÓN DEL RIESGO (G1 MENOR → G10 MAYOR)", color="#F8FAFC", fontsize=8.5, fontweight="bold")
    ax2.plot([6.65, 7.05], [49.0, 49.0], color=HEX_SKY, lw=2.2, clip_on=False)
    ax2.text(7.16, 48.2, "Fallas reales", color="#CBD5E1", fontsize=8.0)
    ax2.plot([8.55, 8.95], [49.0, 49.0], color=HEX_YELLOW, lw=1.9, linestyle="--", clip_on=False)
    ax2.text(9.06, 48.2, "Estimación", color="#CBD5E1", fontsize=8.0)

    img = _fig_to_image(fig, dpi=dpi)
    plt.close(fig)
    return img


def _generate_fig2_model_intelligence(
    data: dict[str, Any],
    figures_dir: Path,
    animated: bool,
) -> tuple[Path, Path | None]:
    png_path = figures_dir / "fig2_model_intelligence.png"
    _render_fig2_frame(data, progress=1.0, dpi=350).save(png_path)
    gif_path: Path | None = None
    if animated:
        gif_path = figures_dir / "fig2_model_intelligence.gif"
        n_frames = 34
        frames = [
            _render_fig2_frame(data, progress=(idx / (n_frames - 1)), dpi=150)
            for idx in range(n_frames)
        ]
        _save_animated_gif(frames, gif_path, frame_ms=40, hold_ms=1600)
    return png_path, gif_path


# ---------------------------------------------------------------------------
# Figura 3 — Matriz de 1.000 Puntos + Motivos en Español Simple (Diapositiva 4)
# ---------------------------------------------------------------------------

def _render_fig3_frame(data: dict[str, Any], progress: float, dpi: int) -> Image.Image:
    ease = _ease_out_cubic(progress)
    fig = plt.figure(figsize=(6.30, 4.90), dpi=dpi, facecolor=HEX_CARBON)

    ax1 = fig.add_axes([0.02, 0.37, 0.96, 0.58], facecolor=HEX_CARBON)
    ax1.set_xlim(-1.2, 40.5)
    ax1.set_ylim(-2.6, 26.2)
    ax1.axis("off")

    n_cols, n_rows = 40, 25
    n_cierre = data["n_cierre"]
    n_crit = data["tier_counts"].get("CRITICA", 337)
    n_alta = data["tier_counts"].get("ALTA", 1881)
    n_media = data["tier_counts"].get("MEDIA", 7173)

    d_crit = max(12, round(1000 * n_crit / n_cierre))
    d_focus = round(1000 * (n_crit + n_alta) / n_cierre)
    if d_crit == 12 and d_focus == 82:
        d_crit = 13
    d_alta = d_focus - d_crit
    d_med = round(1000 * n_media / n_cierre)

    xs, ys, base_cols = [], [], []
    for idx in range(n_cols * n_rows):
        col = idx // n_rows
        row = (n_rows - 1) - (idx % n_rows)
        xs.append(col)
        ys.append(row)
        if idx < d_crit:
            base_cols.append(HEX_RED)
        elif idx < d_crit + d_alta:
            base_cols.append(HEX_YELLOW)
        elif idx < d_crit + d_alta + d_med:
            base_cols.append("#3B4960")
        else:
            base_cols.append("#1A2434")

    xs_arr = np.array(xs, dtype=float)
    ys_arr = np.array(ys, dtype=float)

    noise_mask = np.arange(1000) >= d_focus
    noise_alpha = 0.90 - 0.32 * ease
    noise_colors = [base_cols[i] for i in range(1000) if i >= d_focus]
    ax1.scatter(xs_arr[noise_mask], ys_arr[noise_mask], s=18, color=noise_colors, alpha=noise_alpha, edgecolors="none", zorder=2)

    show_focus = max(1, int(round(d_focus * min(1.0, ease * 1.15))))
    crit_idxs = [i for i in range(show_focus) if i < d_crit]
    alta_idxs = [i for i in range(show_focus) if i >= d_crit]

    if alta_idxs:
        ax1.scatter(xs_arr[alta_idxs], ys_arr[alta_idxs], s=52, color=HEX_YELLOW, alpha=0.22, edgecolors="none", zorder=3)
        ax1.scatter(xs_arr[alta_idxs], ys_arr[alta_idxs], s=22, color=HEX_YELLOW, alpha=0.98, edgecolors="none", zorder=4)
    if crit_idxs:
        ax1.scatter(xs_arr[crit_idxs], ys_arr[crit_idxs], s=66, color=HEX_RED, alpha=0.28, edgecolors="none", zorder=5)
        ax1.scatter(xs_arr[crit_idxs], ys_arr[crit_idxs], s=24, color=HEX_RED, alpha=1.0, edgecolors="#F8FAFC", linewidths=0.4, zorder=6)

    box_alpha = min(1.0, max(0.0, (ease - 0.15) / 0.70))
    focus_rect = patches.FancyBboxPatch(
        (-0.55, -0.55),
        4.10,
        25.1,
        boxstyle="round,pad=0.0,rounding_size=0.35",
        fill=False,
        edgecolor=HEX_YELLOW,
        lw=1.4,
        alpha=box_alpha,
        zorder=7,
    )
    ax1.add_patch(focus_rect)
    ax1.text(
        -0.55,
        25.3,
        f"FOCO 8,2 %  ({_fmt_int(data['n_focus'])} órdenes)",
        color=HEX_YELLOW,
        fontsize=8.6,
        fontweight="bold",
        alpha=box_alpha,
    )
    ax1.text(
        39.5,
        25.3,
        f"91,8 % seguimiento normal ({_fmt_int(n_cierre - data['n_focus'])} órdenes)",
        ha="right",
        color="#94A3B8",
        fontsize=8.1,
        alpha=box_alpha,
    )

    ax1.text(-0.55, -1.95, "1 punto ≈ 27 órdenes ·", color="#CBD5E1", fontsize=7.8)
    ax1.scatter([9.5], [-1.72], s=24, color=HEX_RED, clip_on=False)
    ax1.text(10.3, -1.95, f"{_fmt_int(n_crit)} Críticas", color="#FCA5A5", fontsize=7.8, fontweight="bold")
    ax1.scatter([18.2], [-1.72], s=24, color=HEX_YELLOW, clip_on=False)
    ax1.text(19.0, -1.95, f"{_fmt_int(n_alta)} Altas", color=HEX_YELLOW, fontsize=7.8, fontweight="bold")
    ax1.scatter([26.0], [-1.72], s=24, color="#64748B", clip_on=False)
    ax1.text(26.8, -1.95, f"{_fmt_int(n_media)} Med · {_fmt_int(data['tier_counts'].get('BAJA', 17793))} Bajas", color="#94A3B8", fontsize=7.8)

    ax2 = fig.add_axes([0.34, 0.075, 0.61, 0.24], facecolor=HEX_CARBON)
    fr = data["focus_reasons"]
    causes = [
        ("Descuadre y calidad (127 + 7)", fr.get("DESCUADRE_CONTABLE", 0) + fr.get("ANOMALIA_CALIDAD_DATO", 0), HEX_SKY),
        ("Facturado sin entrega", fr.get("FACTURADO_SIN_RECEPCION", 0), HEX_AMBER),
        ("Cobro exceso + entrega inc.", fr.get("SOBREFACTURACION_Y_RECEPCION_INCOMPLETA", 0), HEX_RED),
        ("Cobro en exceso", fr.get("SOBREFACTURACION", 0), "#F87171"),
        ("Entrega incompleta", fr.get("RECEPCION_INCOMPLETA", 0), HEX_YELLOW),
    ]
    cy = np.arange(len(causes))
    c_vals = [v * ease for _, v, _ in causes]
    c_cols = [c for _, _, c in causes]

    ax2.set_xlim(0, 1340)
    ax2.set_ylim(-0.55, len(causes) - 0.15)
    for sp in ("top", "right", "bottom"):
        ax2.spines[sp].set_visible(False)
    ax2.spines["left"].set_color(HEX_RULE)
    ax2.set_xticks([])
    ax2.set_yticks(cy)
    ax2.set_yticklabels([lbl for lbl, _, _ in causes], color="#F8FAFC", fontsize=8.2)
    ax2.tick_params(axis="y", length=0, pad=6)

    ax2.barh(cy, c_vals, height=0.58, color=c_cols, alpha=0.92)
    for idx, (_, raw_v, _) in enumerate(causes):
        pct_c = 100.0 * raw_v / data["n_focus"]
        ax2.text(
            c_vals[idx] + 22,
            idx,
            f"{_fmt_int(round(raw_v * ease))} ({_fmt_dec(pct_c, 1)} %)",
            va="center",
            ha="left",
            color="#F8FAFC",
            fontsize=8.0,
            fontweight="bold" if idx >= 3 else "normal",
        )
    fig.text(
        0.024,
        0.335,
        f"MOTIVOS EN FOCO ({_fmt_int(data['n_focus'])})  +  {_fmt_int(data['orphan_count'])} facturas sin orden aparte",
        color="#CBD5E1",
        fontsize=8.3,
        fontweight="bold",
    )

    img = _fig_to_image(fig, dpi=dpi)
    plt.close(fig)
    return img


def _generate_fig3_risk_concentration(
    data: dict[str, Any],
    figures_dir: Path,
    animated: bool,
) -> tuple[Path, Path | None]:
    png_path = figures_dir / "fig3_risk_concentration.png"
    _render_fig3_frame(data, progress=1.0, dpi=350).save(png_path)
    gif_path: Path | None = None
    if animated:
        gif_path = figures_dir / "fig3_risk_concentration.gif"
        n_frames = 34
        frames = [
            _render_fig3_frame(data, progress=(idx / (n_frames - 1)), dpi=150)
            for idx in range(n_frames)
        ]
        _save_animated_gif(frames, gif_path, frame_ms=40, hold_ms=1600)
    return png_path, gif_path


# ---------------------------------------------------------------------------
# Figura 4 — Pista Operativa Mensual en Español Claro (Diapositiva 5)
# ---------------------------------------------------------------------------

def _generate_fig4_operational_runway(data: dict[str, Any], figures_dir: Path) -> Path:
    """Genera la rutina mensual de cierre con círculos perfectos sin jerga técnica."""
    fig = plt.figure(figsize=(12.23, 2.74), dpi=350, facecolor=HEX_CARBON)
    ax = fig.add_axes([0.01, 0.02, 0.98, 0.96], facecolor=HEX_CARBON)
    ax.set_xlim(0, 120)
    ax.set_ylim(0, 28.0)
    ax.set_aspect("equal")
    ax.axis("off")

    y_track = 13.5
    ax.plot([12.0, 108.0], [y_track, y_track], color=HEX_RULE, lw=3.2, zorder=1)
    ax.plot([12.0, 60.0], [y_track, y_track], color="#38BDF8", lw=3.0, alpha=0.80, zorder=2)
    ax.plot([60.0, 108.0], [y_track, y_track], color=HEX_EMERALD, lw=3.0, alpha=0.88, zorder=2)

    for ax_pos in (24.0, 48.0, 72.0, 96.0):
        ax.annotate(
            "",
            xy=(ax_pos + 2.2, y_track),
            xytext=(ax_pos - 2.2, y_track),
            arrowprops={"arrowstyle": "->,head_width=0.34,head_length=0.45", "color": "#F8FAFC", "lw": 1.9},
            zorder=4,
        )

    arc_verts = [(84.0, 18.6), (70.0, 27.6), (26.0, 27.6), (12.0, 18.6)]
    arc_codes = [MplPath.MOVETO, MplPath.CURVE4, MplPath.CURVE4, MplPath.CURVE4]
    ax.add_patch(
        patches.PathPatch(
            MplPath(arc_verts, arc_codes),
            fill=False,
            edgecolor=HEX_EMERALD,
            lw=2.0,
            linestyle="--",
            zorder=2,
        )
    )
    ax.annotate(
        "",
        xy=(12.2, 18.6),
        xytext=(15.0, 20.6),
        arrowprops={"arrowstyle": "->,head_width=0.30,head_length=0.40", "color": HEX_EMERALD, "lw": 2.0},
        zorder=4,
    )
    ax.text(
        48.0,
        24.8,
        "LOS CASOS CONFIRMADOS REENTRENAN Y MEJORAN EL SISTEMA CADA TRIMESTRE",
        ha="center",
        va="center",
        color=HEX_EMERALD,
        fontsize=8.2,
        fontweight="bold",
        bbox={"boxstyle": "round,pad=0.28", "facecolor": "#0A241E", "edgecolor": HEX_EMERALD, "lw": 1.1},
        zorder=5,
    )

    milestones = [
        (
            12.0,
            "D-5",
            HEX_SKY,
            "GENERA ALERTAS",
            f"Corre automático en ≈ 9 s\nSepara {_fmt_int(data['n_focus'])} OC + {_fmt_int(data['orphan_count'])} sin orden",
        ),
        (
            36.0,
            "D-2",
            HEX_RED,
            "REVISIÓN DIRIGIDA",
            f"{_fmt_int(data['tier_counts'].get('CRITICA', 337))} Críticas + {_fmt_int(data['tier_counts'].get('ALTA', 1881))} Altas\nCasos con acción concreta",
        ),
        (
            60.0,
            "CIERRE",
            HEX_YELLOW,
            "SELLO CERO (0,0)",
            "Valida 8/8 controles contables\nantes de aprobar el cierre",
        ),
        (
            84.0,
            "FEEDBACK",
            HEX_EMERALD,
            "APRENDIZAJE REAL",
            "El equipo confirma qué casos\nsí tuvieron falla real",
        ),
        (
            108.0,
            "CONTROL",
            HEX_SKY,
            "SEGUIMIENTO",
            "Vigila mes a mes que la\nprecisión se mantenga",
        ),
    ]

    for mx, code, col, title, desc in milestones:
        ax.add_patch(patches.Circle((mx, y_track), 1.80, facecolor=HEX_CARBON, edgecolor=col, lw=2.8, zorder=5))
        ax.add_patch(patches.Circle((mx, y_track), 0.90, facecolor=col, edgecolor="none", zorder=6))
        ax.text(
            mx,
            y_track + 3.4,
            code,
            ha="center",
            va="center",
            color=col,
            fontsize=11.4,
            fontweight="bold",
            fontfamily=FONT_DISPLAY,
            zorder=6,
        )
        ax.text(
            mx,
            9.7,
            title,
            ha="center",
            va="top",
            color="#F8FAFC",
            fontsize=8.8,
            fontweight="bold",
            zorder=6,
        )
        ax.text(
            mx,
            7.0,
            desc,
            ha="center",
            va="top",
            color="#CBD5E1",
            fontsize=8.0,
            linespacing=1.28,
            zorder=6,
        )

    out_path = figures_dir / "fig4_operational_runway.png"
    _fig_to_image(fig, dpi=350).save(out_path)
    plt.close(fig)
    return out_path


# ---------------------------------------------------------------------------
# Helpers unificados de composición PowerPoint
# ---------------------------------------------------------------------------

def _set_bg(slide: Any, rgb: RGBColor) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb


def _add_rect(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    fill_rgb: RGBColor,
    line_rgb: RGBColor | None = None,
    line_pt: float = 0.0,
    name: str | None = None,
) -> Any:
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_rgb
    if line_rgb is not None and line_pt > 0:
        shape.line.color.rgb = line_rgb
        shape.line.width = Pt(line_pt)
    else:
        shape.line.fill.background()
    if name:
        shape.name = name
    return shape


def _add_textbox(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    name: str | None = None,
    anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
) -> Any:
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    if name:
        tb.name = name
    return tf


def _add_para(
    tf: Any,
    text: str,
    size: float,
    color: RGBColor,
    bold: bool = False,
    italic: bool = False,
    font: str = FONT_BODY,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    space_before: float = 0.0,
    space_after: float = 0.0,
    line_spacing: float = 1.15,
    first: bool = False,
) -> Any:
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.alignment = align
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    p.line_spacing = line_spacing
    run = p.add_run()
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return p


def _add_picture(
    slide: Any,
    img_path: Path,
    x: float,
    y: float,
    w: float,
    h: float,
    name: str,
) -> Any:
    pic = slide.shapes.add_picture(str(img_path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))
    pic.name = name
    return pic


def _add_slide_header(
    slide: Any,
    eyebrow: str,
    title: str,
    title_w: float = CONTENT_W,
    title_size: float = 23.0,
) -> None:
    """Encabezado editorial uniforme en coordenadas, tipografía y jerarquía."""
    tf = _add_textbox(slide, MARGIN_X, 0.34, title_w, 0.88, name="anim|auto|1|fade|0|1")
    _add_para(tf, eyebrow, size=9.6, color=RGB_YELLOW, bold=True, space_after=3, first=True)
    _add_para(
        tf,
        title,
        size=title_size,
        color=RGB_WHITE,
        bold=True,
        font=FONT_DISPLAY,
        line_spacing=1.06,
    )


# ---------------------------------------------------------------------------
# Construcción de las 5 Diapositivas 100 % Negocio y Decisiones (sin guion en notas)
# ---------------------------------------------------------------------------

def _build_slide_1(prs: Presentation, data: dict[str, Any], fig0_path: Path) -> None:
    """Slide 1: El Problema y la Solución en español cristalino."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide, RGB_CARBON)

    _add_rect(slide, 0.0, 0.0, 0.09, SLIDE_H, RGB_YELLOW)

    tf_eye = _add_textbox(slide, MARGIN_X, 0.56, 6.25, 0.30, name="anim|auto|1|fade|0|1")
    _add_para(
        tf_eye,
        "CIERRE MENSUAL DE COMPRAS  ·  PRIORIZACIÓN DE RIESGOS",
        size=10.5,
        color=RGB_YELLOW,
        bold=True,
        first=True,
    )

    tf_title = _add_textbox(slide, MARGIN_X, 1.06, 6.25, 1.85, name="anim|auto|2|ascend|80|2")
    _add_para(tf_title, "OPERACIÓN", size=54, color=RGB_WHITE, bold=True, font=FONT_DISPLAY, line_spacing=0.95, first=True)
    _add_para(tf_title, "CENTINELA", size=54, color=RGB_WHITE, bold=True, font=FONT_DISPLAY, line_spacing=0.95)

    _add_rect(slide, MARGIN_X, 3.00, 1.85, 0.05, RGB_YELLOW, name="anim|auto|3|wipe|140|3")

    tf_sub = _add_textbox(slide, MARGIN_X, 3.24, 6.25, 1.32, name="anim|c1|1|fade|0|4")
    _add_para(
        tf_sub,
        "«Revisar primero lo que realmente puede fallar.»",
        size=18.5,
        color=RGB_YELLOW,
        bold=True,
        space_after=8,
        first=True,
    )
    _add_para(
        tf_sub,
        f"Cada mes se acumulan más de 27.000 órdenes de compra. Centinela ordena el riesgo y enfoca al equipo en las {_fmt_int(data['n_focus'])} operaciones que requieren atención inmediata.",
        size=12.2,
        color=RGB_LIGHT,
        line_spacing=1.24,
    )

    anchors = [
        (MARGIN_X, 2.00, "1,32 M", RGB_WHITE, "registros integrados", "cuadre exacto (0,0)", RGB_EMERALD),
        (2.78, 2.02, _fmt_int(data["n_focus"]), RGB_YELLOW, "órdenes prioritarias", "solo 8,2 % del cierre actual", RGB_MUTED),
        (4.98, 2.02, "100 %", RGB_EMERALD, "cobros en exceso", "hallados en meses reales", RGB_MUTED),
    ]
    _add_rect(slide, 2.66, 5.00, 0.015, 1.12, RGB_RULE)
    _add_rect(slide, 4.86, 5.00, 0.015, 1.12, RGB_RULE)
    for idx, (ax_x, ax_w, big, big_c, l1, l2, l2_c) in enumerate(anchors, start=5):
        tf_a = _add_textbox(slide, ax_x, 4.90, ax_w, 1.32, name=f"anim|c2|{idx - 4}|ascend|{(idx - 5) * 90}|{idx}")
        _add_para(tf_a, big, size=34, color=big_c, bold=True, font=FONT_DISPLAY, line_spacing=0.98, space_after=2, first=True)
        _add_para(tf_a, l1, size=10.2, color=RGB_WHITE, bold=True, space_after=1)
        _add_para(tf_a, l2, size=9.4, color=l2_c)

    tf_foot = _add_textbox(slide, MARGIN_X, 6.72, 6.25, 0.30, name="anim|auto|4|fade|180|8")
    _add_para(
        tf_foot,
        "Santiago Jaramillo  ·  Propuesta analítica para el cierre mensual",
        size=9.2,
        color=RGB_DIM,
        first=True,
    )

    _add_picture(slide, fig0_path, 7.02, 0.40, 6.15, 6.70, name="anim|auto|2|zoom|60|9")


def _build_slide_2(prs: Presentation, data: dict[str, Any], fig1_path: Path) -> None:
    """Slide 2: Confianza en las cifras (Sankey en español simple + 4 hallazgos)."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide, RGB_CARBON)

    _add_slide_header(
        slide,
        eyebrow="01  ·  CONFIANZA EN LOS DATOS",
        title="Antes de priorizar riesgos, garantizamos que cada peso cuadre",
        title_w=8.85,
        title_size=22.5,
    )

    _add_rect(slide, 9.65, 0.40, 0.06, 0.78, RGB_EMERALD, name="anim|auto|2|wipe|60|2")
    tf_badge = _add_textbox(slide, 9.82, 0.37, 2.90, 0.85, name="anim|auto|2|fade|80|3")
    _add_para(tf_badge, "8 / 8 CONTROLES = 0,0", size=15.0, color=RGB_EMERALD, bold=True, font=FONT_DISPLAY, space_after=2, first=True)
    _add_para(tf_badge, "Sin cifras infladas ni datos del futuro", size=9.6, color=RGB_LIGHT)

    _add_rect(slide, MARGIN_X, 1.32, CONTENT_W, 0.015, RGB_RULE)

    _add_picture(slide, fig1_path, MARGIN_X, 1.44, 12.10, 4.34, name="anim|c1|1|fade|0|4")

    _add_rect(slide, 0.0, 5.84, SLIDE_W, SLIDE_H - 5.84, RGB_SURFACE)
    _add_rect(slide, 0.0, 5.84, SLIDE_W, 0.018, RGB_RULE)

    findings = [
        ("18.243 cobros fraccionados", "Se conservaron íntegros en el detalle porque son reales y hacen cuadrar las 75.000 facturas.", RGB_SKY),
        (f"{_fmt_int(data['descuadre_count'])} descuadres contables", "Facturas anuladas con saldo vivo o pagadas en cero, convertidas en señal de alerta.", RGB_RED),
        ("4 alertas de calidad", "Fecha imposible ('2026-13-05'), recepción -2, código con espacio y proveedor inexistente: preservados.", RGB_YELLOW),
        ("3 monedas respetadas", "Pesos, dólares y euros se evalúan por separado sin inventar una tasa de cambio.", RGB_EMERALD),
    ]
    col_w = 2.86
    gap_w = 0.21
    for idx, (title_f, body_f, acc_col) in enumerate(findings):
        fx = MARGIN_X + idx * (col_w + gap_w)
        if idx > 0:
            _add_rect(slide, fx - 0.11, 5.98, 0.014, 1.24, RGB_RULE)
        _add_rect(slide, fx, 5.98, 0.42, 0.045, acc_col, name=f"anim|c2|{idx + 1}|wipe|{idx * 60}|{5 + idx}")
        tf_f = _add_textbox(slide, fx, 6.08, col_w, 1.16, name=f"anim|c2|{idx + 5}|ascend|{idx * 70}|{9 + idx}")
        _add_para(tf_f, title_f, size=11.0, color=RGB_WHITE, bold=True, space_after=3, first=True)
        _add_para(tf_f, body_f, size=9.2, color=RGB_LIGHT, line_spacing=1.18)


def _build_slide_3(prs: Presentation, data: dict[str, Any], fig2_path: Path) -> None:
    """Slide 3: ¿Por qué funciona? — Antes vs. Después claro para negocio."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide, RGB_CARBON)

    _add_slide_header(
        slide,
        eyebrow="02  ·  PRUEBA CON MESES REALES (AGOSTO – SEPTIEMBRE · 27.368 ÓRDENES)",
        title="Hoy el indicador actual equivale al azar; Centinela atrapa el riesgo clave",
        title_w=CONTENT_W,
        title_size=22.5,
    )

    _add_rect(slide, MARGIN_X, 1.24, CONTENT_W, 0.015, RGB_RULE)

    _add_picture(slide, fig2_path, 0.58, 1.36, 7.90, 5.72, name="anim|c1|1|fade|0|2")

    _add_rect(slide, 8.64, 1.36, 0.015, 5.72, RGB_RULE)

    rx = 8.84
    rw = 3.87

    # 1. Impacto real frente al indicador actual
    tf_hero = _add_textbox(slide, rx, 1.32, rw, 1.78, name="anim|c1|2|ascend|90|3")
    _add_para(tf_hero, "10,5×", size=40, color=RGB_EMERALD, bold=True, font=FONT_DISPLAY, line_spacing=0.92, space_after=2, first=True)
    _add_para(tf_hero, "más captura de riesgo severo que el indicador actual", size=10.2, color=RGB_WHITE, bold=True, space_after=4)
    _add_para(
        tf_hero,
        "En meses reales atrapamos 220/220 casos de severidad alta (149 fallas + 71 alertas fuente) y 398/398 cobros en exceso arriba; 4 de cada 10 órdenes revisadas fallan de verdad (39,8 %).",
        size=8.8,
        color=RGB_LIGHT,
        line_spacing=1.18,
    )

    _add_rect(slide, rx, 3.16, rw, 0.012, RGB_RULE)

    # 2. Capacidad de detección por tipo de falla (escala intuitiva sin jerga)
    mc = data["model"]["oot_validation"]["multinomial_per_class_oot"]
    tf_auc_t = _add_textbox(slide, rx, 3.24, rw, 0.28, name="anim|c2|1|fade|0|4")
    _add_para(tf_auc_t, "¿QUÉ FALLAS DETECTA MEJOR? (0,5 AZAR → 1,0 IDEAL)", size=8.9, color=RGB_YELLOW, bold=True, first=True)

    auc_rows = [
        ("Cobros en exceso", mc["SOBREFACTURACION"]["roc_auc"], "398/398 en grupo 10", RGB_RED, 3.58),
        ("Entregas incompletas", mc["RECEPCION_INCOMPLETA"]["roc_auc"], "brecha física clara", RGB_YELLOW, 4.10),
        ("Registros tardíos", mc["REGISTRO_TARDIO"]["roc_auc"], "más humano y variable", RGB_SKY, 4.62),
    ]
    for idx, (cls_lbl, auc_v, cls_note, bar_c, row_y) in enumerate(auc_rows):
        tf_l = _add_textbox(slide, rx, row_y, 3.10, 0.28, name=f"anim|c2|{idx + 2}|fade|{idx * 50}|{5 + idx}")
        _add_para(tf_l, f"{cls_lbl}  ·  {cls_note}", size=8.8, color=RGB_LIGHT, first=True)

        tf_v = _add_textbox(slide, rx + 3.10, row_y - 0.05, rw - 3.10, 0.34, name=f"anim|c2|{idx + 5}|fade|{idx * 50}|{8 + idx}")
        _add_para(
            tf_v,
            _fmt_dec(round(auc_v + 1e-9, 2), 2),
            size=13.0,
            color=bar_c,
            bold=True,
            font=FONT_DISPLAY,
            align=PP_ALIGN.RIGHT,
            first=True,
        )

        _add_rect(slide, rx, row_y + 0.30, rw, 0.085, RGB_SURFACE)
        _add_rect(slide, rx, row_y + 0.30, rw * auc_v, 0.085, bar_c, name=f"anim|c2|{idx + 8}|wipe|{idx * 60}|{11 + idx}")

    _add_rect(slide, rx, 5.14, rw, 0.012, RGB_RULE)

    # 3. Cómo prioriza sin caja negra + velocidad
    tf_how = _add_textbox(slide, rx, 5.22, rw, 1.88, name="anim|c2|11|ascend|100|14")
    _add_para(tf_how, "CÓMO PRIORIZA (SIN CAJA NEGRA)", size=9.1, color=RGB_YELLOW, bold=True, space_after=4, first=True)
    _add_para(
        tf_how,
        "Combina el riesgo aprendido de meses anteriores, alertas fijas contables y el tamaño de cada orden en un puntaje claro de 0 a 100.",
        size=9.0,
        color=RGB_LIGHT,
        line_spacing=1.20,
        space_after=8,
    )
    bench_stages = {s["stage"]: s["elapsed_seconds"] for s in data["bench"]["stages"]}
    _add_para(
        tf_how,
        f"Cálculo completo en {_fmt_dec(bench_stages['3_model_and_scoring'], 1)} s (6,2× más rápido)",
        size=9.8,
        color=RGB_EMERALD,
        bold=True,
        space_after=2,
    )
    _add_para(
        tf_how,
        f"Integración {_fmt_dec(bench_stages['2_etl_sql_duckdb'], 1)} s  ·  Auditoría {_fmt_dec(bench_stages['1_audit'], 1)} s  ·  Total {_fmt_dec(data['bench']['metadata']['total_elapsed_seconds'], 1)} s",
        size=8.6,
        color=RGB_MUTED,
    )


def _build_slide_4(prs: Presentation, data: dict[str, Any], fig3_path: Path) -> None:
    """Slide 4: Qué hace el equipo el lunes (2.218 órdenes + 3 ejemplos concretos)."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide, RGB_CARBON)

    _add_slide_header(
        slide,
        eyebrow=f"03  ·  DECISIONES PARA EL CIERRE ACTUAL (OCTUBRE – NOVIEMBRE · {_fmt_int(data['n_cierre'])} ÓRDENES)",
        title=f"De {_fmt_int(data['n_cierre'])} órdenes vigentes a {_fmt_int(data['n_focus'])} casos concretos para revisar",
        title_w=CONTENT_W,
        title_size=23.0,
    )

    _add_rect(slide, MARGIN_X, 1.22, CONTENT_W, 0.015, RGB_RULE)

    tf_ratio = _add_textbox(slide, MARGIN_X, 1.28, 6.26, 0.88, name="anim|auto|2|ascend|60|2")
    p_hero = tf_ratio.paragraphs[0]
    p_hero.space_after = Pt(2)
    for txt, sz, col, bld in (
        (f"{_fmt_int(data['n_cierre'])}  →  ", 22, RGB_MUTED, False),
        (_fmt_int(data["n_focus"]), 30, RGB_YELLOW, True),
        ("   (solo 8,2 % del cierre)", 14.0, RGB_WHITE, True),
    ):
        r = p_hero.add_run()
        r.text = txt
        r.font.name = FONT_DISPLAY
        r.font.size = Pt(sz)
        r.font.bold = bld
        r.font.color.rgb = col

    m_cnt = data["focus_moneda_cnt"]
    m_sum = data["focus_moneda_sum"]
    _add_para(
        tf_ratio,
        f"Dinero en foco sin mezclar monedas: COP {_fmt_bill_cop(m_sum.get('COP', 0.0))} ({_fmt_int(m_cnt.get('COP', 0))}) · "
        f"USD {_fmt_dec(m_sum.get('USD', 0.0) / 1e6, 1)} M ({m_cnt.get('USD', 0)}) · EUR {_fmt_dec(m_sum.get('EUR', 0.0) / 1e6, 1)} M ({m_cnt.get('EUR', 0)})",
        size=9.0,
        color=RGB_LIGHT,
    )

    _add_picture(slide, fig3_path, 0.58, 2.18, 6.30, 4.90, name="anim|c1|1|fade|0|3")

    tf_doss_hdr = _add_textbox(slide, 7.08, 1.30, 5.63, 0.26, name="anim|c2|1|fade|0|4")
    _add_para(
        tf_doss_hdr,
        "3 CASOS REALES DEL CIERRE  (PRIORIDAD vs. RIESGO ESTIMADO)",
        size=9.0,
        color=RGB_YELLOW,
        bold=True,
        first=True,
    )

    c1 = data["cases"].get("OC00021826", {})
    c2 = data["cases"].get("OC00047048", {})
    c3 = data["cases"].get("OC00000334", {})

    def _fmt_badge(nivel: str) -> str:
        return "CRÍTICA" if nivel == "CRITICA" else nivel

    dossiers = [
        {
            "id": "OC00021826",
            "tag": f"{_fmt_badge(c1.get('nivel_prioridad', 'CRITICA'))}  ·  {c1.get('estado_orden', 'ABIERTA')}",
            "score": _fmt_dec(float(c1.get("puntaje_prioridad", 100.0)), 1),
            "prob": _fmt_pct(float(c1.get("prob_incidencia", 0.9937)), 1),
            "stripe": RGB_RED,
            "tag_col": RGB_RED,
            "evidence": "COP $627,1 M (top 32 % valor)  ·  Entrega 47,8 % vs. Factura 143,0 %  ·  Proveedor sin registro",
            "cause": "Cobro en exceso + entrega incompleta",
            "action": "Acción → Frenar cobro en exceso (+43 %) y exigir acta física antes del cierre.",
            "action_col": RGB_EMERALD,
            "y": 1.62,
        },
        {
            "id": "OC00047048",
            "tag": f"{_fmt_badge(c2.get('nivel_prioridad', 'CRITICA'))}  ·  {c2.get('estado_orden', 'ABIERTA')}",
            "score": _fmt_dec(float(c2.get("puntaje_prioridad", 48.43)), 1),
            "prob": _fmt_pct(float(c2.get("prob_incidencia", 0.4307)), 1),
            "stripe": RGB_RED,
            "tag_col": RGB_RED,
            "evidence": "COP $476,9 M (percentil 57)  ·  Entrega 0,0 % vs. Factura 93,4 %  ·  Contabilidad no cuadra",
            "cause": "Facturado sin entrega física + descuadre contable",
            "action": "Acción → Conciliar factura en libro contable y confirmar despacho real.",
            "action_col": RGB_EMERALD,
            "y": 3.46,
        },
        {
            "id": "OC00000334",
            "tag": f"{_fmt_badge(c3.get('nivel_prioridad', 'MEDIA'))}  ·  {c3.get('estado_orden', 'CERRADA')} · DATO INVÁLIDO",
            "score": _fmt_dec(float(c3.get("puntaje_prioridad", 22.48)), 1),
            "prob": _fmt_pct(float(c3.get("prob_incidencia", 0.1103)), 1),
            "stripe": RGB_YELLOW,
            "tag_col": RGB_YELLOW,
            "evidence": "COP $1.727,7 M (top 5 % valor)  ·  Entrega 100,0 % · Factura 0,0 %  ·  Fecha '2026-13-05'",
            "cause": "Orden de alto valor atrapada por regla fija ante fecha imposible",
            "action": "Acción → Corregir fecha inválida (muestra por qué IA + reglas supera usar solo IA).",
            "action_col": RGB_SKY,
            "y": 5.30,
        },
    ]

    for idx, d in enumerate(dossiers):
        dy = d["y"]
        dh = 1.68
        _add_rect(slide, 7.08, dy, 5.63, dh, RGB_SURFACE, line_rgb=RGB_RULE, line_pt=0.75)
        _add_rect(slide, 7.08, dy, 0.085, dh, d["stripe"], name=f"anim|c2|{idx + 2}|wipe|{idx * 80}|{5 + idx}")

        tf_d_l = _add_textbox(slide, 7.26, dy + 0.08, 3.55, 0.42, name=f"anim|c2|{idx + 5}|fade|{idx * 80}|{8 + idx}")
        p_id = tf_d_l.paragraphs[0]
        for txt, sz, col, bld, fnt in (
            (d["id"], 14.0, RGB_WHITE, True, FONT_DISPLAY),
            (f"   {d['tag']}", 8.7, d["tag_col"], True, FONT_BODY),
        ):
            r = p_id.add_run()
            r.text = txt
            r.font.name = fnt
            r.font.size = Pt(sz)
            r.font.bold = bld
            r.font.color.rgb = col

        tf_d_r = _add_textbox(slide, 10.82, dy + 0.07, 1.79, 0.46, name=f"anim|c2|{idx + 8}|fade|{idx * 80}|{11 + idx}")
        _add_para(
            tf_d_r,
            f"Prioridad {d['score']}",
            size=11.4,
            color=RGB_YELLOW if idx < 2 else RGB_WHITE,
            bold=True,
            align=PP_ALIGN.RIGHT,
            space_after=0,
            first=True,
        )
        _add_para(tf_d_r, f"Riesgo est. {d['prob']}", size=8.9, color=RGB_LIGHT, align=PP_ALIGN.RIGHT)

        tf_d_b = _add_textbox(slide, 7.26, dy + 0.54, 5.32, 1.08, name=f"anim|c2|{idx + 11}|ascend|{idx * 80}|{14 + idx}")
        _add_para(tf_d_b, d["cause"], size=9.6, color=RGB_WHITE, bold=True, space_after=3, first=True)
        _add_para(tf_d_b, d["evidence"], size=8.8, color=RGB_LIGHT, space_after=4)
        _add_para(tf_d_b, d["action"], size=8.9, color=d["action_col"], bold=True)


def _build_slide_5(prs: Presentation, data: dict[str, Any], fig4_path: Path) -> None:
    """Slide 5: Rutina mensual de cierre, decisiones del negocio y propuesta lista para piloto."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide, RGB_CARBON)

    _add_slide_header(
        slide,
        eyebrow="04  ·  PUESTA EN MARCHA  ·  PROPUESTA LISTA PARA PILOTO (AÚN NO PRODUCTIVA)",
        title="Rutina mensual de cierre con mejora continua",
        title_w=8.65,
        title_size=23.0,
    )

    _add_rect(slide, 9.42, 0.38, 0.06, 0.78, RGB_EMERALD, name="anim|auto|2|wipe|50|2")
    tf_rt = _add_textbox(slide, 9.56, 0.34, 3.18, 0.86, name="anim|auto|2|fade|70|3")
    _add_para(tf_rt, "Ejecución en ≈ 9 segundos", size=14.5, color=RGB_EMERALD, bold=True, font=FONT_DISPLAY, space_after=2, first=True)
    _add_para(
        tf_rt,
        f"Integración y priorización mensual\n(corrida con auditoría completa: {_fmt_dec(data['bench']['metadata']['total_elapsed_seconds'], 1)} s)",
        size=8.6,
        color=RGB_LIGHT,
        line_spacing=1.18,
    )

    _add_rect(slide, MARGIN_X, 1.32, CONTENT_W, 0.015, RGB_RULE)

    _add_picture(slide, fig4_path, 0.55, 1.38, 12.23, 2.74, name="anim|c1|1|fade|0|4")

    _add_rect(slide, 0.0, 4.16, SLIDE_W, SLIDE_H - 4.16, RGB_SURFACE)
    _add_rect(slide, 0.0, 4.16, SLIDE_W, 0.018, RGB_RULE)

    _add_rect(slide, 4.52, 4.38, 0.014, 1.98, RGB_RULE)
    _add_rect(slide, 8.66, 4.38, 0.014, 1.98, RGB_RULE)

    cols = [
        (
            MARGIN_X,
            3.74,
            "ESTADO ACTUAL Y LÍMITES CLAROS",
            RGB_EMERALD,
            [
                "• Solución validada con 15 pruebas automáticas y cero datos del futuro.",
                "• Propuesta lista para piloto controlado (aún no conectada al ERP).",
                "• Límites honestos: falta tasa de cambio oficial y el registro tardío varía más (0,69).",
            ],
        ),
        (
            4.72,
            3.76,
            "4 DECISIONES QUE NECESITAMOS DEL NEGOCIO",
            RGB_YELLOW,
            [
                "1. Fijar cuántas órdenes revisar por cierre (8,2 % vs. capacidad del equipo).",
                "2. Acordar tiempos para 337 críticas y dueño de 1.200 facturas sin orden.",
                "3. Definir tasa de cambio oficial (TRM) para consolidar divisas.",
                "4. Asignar responsable de confirmar hallazgos para retroalimentar el sistema.",
            ],
        ),
        (
            8.86,
            3.85,
            "LISTO PARA PILOTO INMEDIATO",
            RGB_SKY,
            [
                "• Explicaciones claras por orden en lenguaje humano (cero caja negra).",
                "• Corre liviano en Python y SQL sin servidores ni infraestructura costosa.",
                "• Listo para correr en paralelo desde el próximo cierre mensual.",
            ],
        ),
    ]

    for idx, (cx, cw, ctitle, ccol, bullets) in enumerate(cols):
        tf_c = _add_textbox(slide, cx, 4.36, cw, 2.02, name=f"anim|c2|{idx + 1}|ascend|{idx * 80}|{5 + idx}")
        _add_para(tf_c, ctitle, size=9.4, color=ccol, bold=True, space_after=5, first=True)
        for bullet in bullets:
            _add_para(tf_c, bullet, size=9.0, color=RGB_LIGHT, space_after=4, line_spacing=1.18)

    _add_rect(slide, MARGIN_X, 6.48, CONTENT_W, 0.015, RGB_RULE)
    tf_close = _add_textbox(slide, MARGIN_X, 6.56, 10.20, 0.56, name="anim|c2|4|fade|180|8")
    _add_para(
        tf_close,
        "«Centinela no reemplaza el criterio del auditor: reduce el universo de revisión para concentrar la atención en las operaciones prioritarias.»",
        size=11.6,
        color=RGB_YELLOW,
        bold=True,
        first=True,
    )
    tf_tag = _add_textbox(slide, 10.86, 6.62, 1.85, 0.42, name="anim|c2|5|fade|220|9")
    _add_para(
        tf_tag,
        "CENTINELA  ·  2026",
        size=9.2,
        color=RGB_DIM,
        bold=True,
        align=PP_ALIGN.RIGHT,
        first=True,
    )


def _assemble_presentation(
    data: dict[str, Any],
    fig0_path: Path,
    fig1_path: Path,
    fig2_path: Path,
    fig3_path: Path,
    fig4_path: Path,
    deck_path: Path,
) -> Path:
    """Ensambla las 5 diapositivas panorámicas en `deck_path` usando las 5 figuras."""
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    _build_slide_1(prs, data, fig0_path)
    _build_slide_2(prs, data, fig1_path)
    _build_slide_3(prs, data, fig2_path)
    _build_slide_4(prs, data, fig3_path)
    _build_slide_5(prs, data, fig4_path)
    deck_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(deck_path))
    return deck_path


# ---------------------------------------------------------------------------
# API pública, COM PowerPoint y CLI
# ---------------------------------------------------------------------------

def generate_figures_and_presentation(
    docs_dir: Path = DOCS_DIR,
    outputs_dir: Path = OUTPUTS_DIR,
    figures_dir: Path | None = None,
    pptx_path: Path | None = None,
    animated_charts: bool = False,
) -> dict[str, str]:
    """Genera las 5 figuras (y GIFs en 0, 2, 3 si animated_charts=True) y ensambla la presentación."""
    fig_dir = figures_dir if figures_dir is not None else (docs_dir / "figures")
    fig_dir.mkdir(parents=True, exist_ok=True)
    deck_path = pptx_path if pptx_path is not None else (docs_dir / "Operacion_Centinela_Final.pptx")

    data = _load_inputs(docs_dir, outputs_dir)
    fig0_png, fig0_gif = _generate_fig0_cover_radar(data, fig_dir, animated=animated_charts)
    fig1_png = _generate_fig1_architecture_sankey(data, fig_dir)
    fig2_png, fig2_gif = _generate_fig2_model_intelligence(data, fig_dir, animated=animated_charts)
    fig3_png, fig3_gif = _generate_fig3_risk_concentration(data, fig_dir, animated=animated_charts)
    fig4_png = _generate_fig4_operational_runway(data, fig_dir)

    _assemble_presentation(
        data,
        fig0_gif if (animated_charts and fig0_gif is not None) else fig0_png,
        fig1_png,
        fig2_gif if (animated_charts and fig2_gif is not None) else fig2_png,
        fig3_gif if (animated_charts and fig3_gif is not None) else fig3_png,
        fig4_png,
        deck_path,
    )

    artifacts: dict[str, str] = {
        "fig0": str(fig0_png),
        "fig1": str(fig1_png),
        "fig2": str(fig2_png),
        "fig3": str(fig3_png),
        "fig4": str(fig4_png),
        "pptx": str(deck_path),
    }
    if animated_charts and fig0_gif is not None and fig2_gif is not None and fig3_gif is not None:
        artifacts.update(
            {
                "fig0_gif": str(fig0_gif),
                "fig2_gif": str(fig2_gif),
                "fig3_gif": str(fig3_gif),
            }
        )
    return artifacts


def apply_native_animations(
    pptx_path: Path,
    pdf_path: Path | None = None,
    qa_png_dir: Path | None = None,
) -> None:
    """Aplica transiciones suaves y animaciones nativas vía PowerPoint COM en Windows."""
    ps_script = PROJECT_ROOT / "scripts" / "animate_presentation.ps1"
    if not ps_script.exists():
        raise FileNotFoundError(f"Falta el script de animación: {ps_script}")
    cmd = [
        "powershell",
        "-NoProfile",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(ps_script),
        "-PptxPath",
        str(pptx_path.resolve()),
    ]
    if pdf_path is not None:
        cmd.extend(["-PdfPath", str(pdf_path.resolve())])
    if qa_png_dir is not None:
        cmd.extend(["-QaPngDir", str(qa_png_dir.resolve())])
    subprocess.run(cmd, check=True)


def _normalize_slide_renders(raw_dir: Path, target_dir: Path) -> list[Path]:
    """Renombra exportaciones `Diapositiva1.PNG`..`5` o `Slide1.PNG`..`5` a `slide_1.png`..`slide_5.png`."""
    target_dir.mkdir(parents=True, exist_ok=True)
    exported = sorted(
        [p for p in raw_dir.iterdir() if p.is_file() and p.suffix.lower() == ".png"],
        key=lambda p: (int("".join(ch for ch in p.stem if ch.isdigit()) or "999"), p.name),
    )
    renders: list[Path] = []
    for idx, src_png in enumerate(exported, start=1):
        dst_png = target_dir / f"slide_{idx}.png"
        shutil.copy2(src_png, dst_png)
        renders.append(dst_png)
    return renders


def main(argv: list[str] | None = None) -> int:
    """Punto de entrada CLI para generar figuras, presentación animada, PDF y renders QA."""
    parser = argparse.ArgumentParser(description="Generador ejecutivo — Operación Centinela")
    parser.add_argument("--docs-dir", type=Path, default=DOCS_DIR)
    parser.add_argument("--outputs-dir", type=Path, default=OUTPUTS_DIR)
    parser.add_argument("--pptx", type=Path, default=DOCS_DIR / "Operacion_Centinela_Final.pptx")
    parser.add_argument(
        "--animated-charts",
        action="store_true",
        help="Genera GIFs animados sin bucle infinito para láminas 1, 3 y 4 manteniendo PNGs de 350 DPI para PDF.",
    )
    parser.add_argument(
        "--animate",
        action="store_true",
        help="Aplica transiciones y animaciones nativas en PowerPoint (requiere Office en Windows).",
    )
    parser.add_argument("--pdf", type=Path, default=None, help="Ruta opcional para exportar PDF con --animate.")
    parser.add_argument(
        "--renders-dir",
        type=Path,
        default=None,
        help="Carpeta opcional para exportar `slide_1.png`..`slide_5.png` con --animate.",
    )
    args = parser.parse_args(argv)

    artifacts = generate_figures_and_presentation(
        docs_dir=args.docs_dir,
        outputs_dir=args.outputs_dir,
        pptx_path=args.pptx,
        animated_charts=args.animated_charts,
    )

    if args.animate:
        if sys.platform != "win32":
            raise RuntimeError("La opción --animate requiere Microsoft PowerPoint en Windows.")
        needs_static_export = args.animated_charts and (args.pdf is not None or args.renders_dir is not None)
        if needs_static_export:
            apply_native_animations(Path(artifacts["pptx"]))
            data = _load_inputs(args.docs_dir, args.outputs_dir)
            with tempfile.TemporaryDirectory() as tmp_dir:
                tmp_path = Path(tmp_dir)
                static_deck = tmp_path / "static_deck.pptx"
                raw_png_dir = (tmp_path / "raw_renders") if args.renders_dir is not None else None
                if raw_png_dir is not None:
                    raw_png_dir.mkdir(parents=True, exist_ok=True)
                _assemble_presentation(
                    data,
                    Path(artifacts["fig0"]),
                    Path(artifacts["fig1"]),
                    Path(artifacts["fig2"]),
                    Path(artifacts["fig3"]),
                    Path(artifacts["fig4"]),
                    static_deck,
                )
                apply_native_animations(static_deck, pdf_path=args.pdf, qa_png_dir=raw_png_dir)
                if raw_png_dir is not None and args.renders_dir is not None:
                    _normalize_slide_renders(raw_png_dir, args.renders_dir)
        else:
            with tempfile.TemporaryDirectory() as tmp_dir:
                raw_png_dir = (Path(tmp_dir) / "raw_renders") if args.renders_dir is not None else None
                if raw_png_dir is not None:
                    raw_png_dir.mkdir(parents=True, exist_ok=True)
                apply_native_animations(Path(artifacts["pptx"]), pdf_path=args.pdf, qa_png_dir=raw_png_dir)
                if raw_png_dir is not None and args.renders_dir is not None:
                    _normalize_slide_renders(raw_png_dir, args.renders_dir)

    print("=== OPERACIÓN CENTINELA — PRESENTACIÓN EJECUTIVA NEGOCIO ===")
    for key, val in artifacts.items():
        print(f"  {key:9s}: {val}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
