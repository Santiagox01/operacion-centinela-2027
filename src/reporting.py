"""Generación de visualizaciones ejecutivas y reconstrucción integral de Operación Centinela (Paso 6)."""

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
# Paleta y tipografía ejecutiva "Operación Centinela"
# ---------------------------------------------------------------------------

FONT_DISPLAY = "Bahnschrift"
FONT_BODY = "Segoe UI"
FONT_MONO = "Consolas"

SLIDE_W = 13.333
SLIDE_H = 7.500

# Colores RGB (ppt + hex exactos para integración sin costuras con matplotlib/GIF)
HEX_COVER = "#090D14"
HEX_PAPER = "#F6F5F0"
HEX_NAVY = "#0A1322"
HEX_WAR = "#0B0F17"
HEX_FOOT = "#0B111A"
HEX_PANEL_DARK = "#111824"

RGB_COVER = RGBColor(0x09, 0x0D, 0x14)
RGB_PAPER = RGBColor(0xF6, 0xF5, 0xF0)
RGB_NAVY = RGBColor(0x0A, 0x13, 0x22)
RGB_WAR = RGBColor(0x0B, 0x0F, 0x17)
RGB_FOOT = RGBColor(0x0B, 0x11, 0x1A)
RGB_PANEL_DARK = RGBColor(0x11, 0x18, 0x24)

HEX_YELLOW = "#FDDA24"
HEX_GOLD_INK = "#B47A00"
HEX_EMERALD = "#10B981"
HEX_EMERALD_DARK = "#059669"
HEX_RED = "#EF4444"
HEX_SKY = "#38BDF8"
HEX_SKY_DARK = "#0284C7"

RGB_YELLOW = RGBColor(0xFD, 0xDA, 0x24)
RGB_GOLD_INK = RGBColor(0xB4, 0x7A, 0x00)
RGB_EMERALD = RGBColor(0x10, 0xB9, 0x81)
RGB_EMERALD_DARK = RGBColor(0x05, 0x96, 0x69)
RGB_RED = RGBColor(0xEF, 0x44, 0x44)
RGB_SKY = RGBColor(0x38, 0xBD, 0xF8)

RGB_WHITE = RGBColor(0xF8, 0xFA, 0xFC)
RGB_MUTED = RGBColor(0x94, 0xA3, 0xB8)
RGB_DIM = RGBColor(0x64, 0x74, 0x8B)
RGB_DARK = RGBColor(0x0F, 0x17, 0x2A)
RGB_SLATE = RGBColor(0x47, 0x55, 0x69)
RGB_RULE_DARK = RGBColor(0x1E, 0x29, 0x3B)
RGB_RULE_LIGHT = RGBColor(0xD6, 0xD3, 0xCD)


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
    """Carga JSONs y CSVs del pipeline para alimentar gráficos y diapositivas."""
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

    mov_fact = recon["reconciliation"].get("checks", [])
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
        "recon_checks": mov_fact,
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
# Figura 0 — Radar Polar Cinematográfico de Detección (Diapositiva 1)
# ---------------------------------------------------------------------------

def _render_fig0_frame(data: dict[str, Any], progress: float, dpi: int) -> Image.Image:
    ease = _ease_out_cubic(progress)
    fig = plt.figure(figsize=(6.15, 6.70), dpi=dpi, facecolor=HEX_COVER)
    ax = fig.add_axes([0.02, 0.02, 0.96, 0.96], facecolor=HEX_COVER)
    ax.set_xlim(-1.18, 1.18)
    ax.set_ylim(-1.26, 1.22)
    ax.set_aspect("equal")
    ax.axis("off")

    # Anillos concéntricos y ejes de coordenadas de sala de control
    for r in (0.30, 0.50, 0.72, 0.94):
        ring = patches.Circle((0, 0), r, fill=False, edgecolor="#162133", lw=0.95)
        ax.add_patch(ring)
    for angle_deg in range(0, 360, 45):
        rad = math.radians(angle_deg)
        ax.plot(
            [0.30 * math.cos(rad), 0.95 * math.cos(rad)],
            [0.30 * math.sin(rad), 0.95 * math.sin(rad)],
            color="#131C2B",
            lw=0.75,
        )

    # Pista exterior gris y arco esmeralda creciente (0 -> 100 % captura severa)
    outer_bg = patches.Arc((0, 0), 2.04, 2.04, theta1=0, theta2=360, edgecolor="#172233", lw=5.5)
    ax.add_patch(outer_bg)
    sweep_deg = 360.0 * ease
    if sweep_deg > 1.0:
        n_seg = max(8, int(sweep_deg / 3))
        th = np.linspace(math.pi / 2, math.pi / 2 - math.radians(sweep_deg), n_seg)
        ax.plot(1.02 * np.cos(th), 1.02 * np.sin(th), color=HEX_EMERALD, lw=5.5, solid_capstyle="round")

    # Cuña sectorial del 8,2 % de foco (29.4 grados centrados en 38 deg NE)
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
            alpha=0.11 * min(1.0, ease * 1.2),
            edgecolor=HEX_YELLOW,
            lw=1.3,
        )
        ax.add_patch(wedge)
        for deg in (sector_start, sector_start + revealed_span):
            rad = math.radians(deg)
            ax.plot(
                [0.30 * math.cos(rad), 0.96 * math.cos(rad)],
                [0.30 * math.sin(rad), 0.96 * math.sin(rad)],
                color=HEX_YELLOW,
                lw=1.25,
                alpha=0.80,
            )

    # Nube determinística representativa de las 27.184 órdenes
    rng = np.random.default_rng(2027)
    n_bg = 245
    ang_bg = rng.uniform(0, 2 * np.pi, n_bg)
    rad_bg = rng.uniform(0.34, 0.91, n_bg)
    # Excluir ángulos que caen en el haz principal para mayor nitidez
    in_beam = ((np.degrees(ang_bg) % 360) >= sector_start - 2) & (
        (np.degrees(ang_bg) % 360) <= sector_start + sector_span + 2
    )
    ang_bg = ang_bg[~in_beam]
    rad_bg = rad_bg[~in_beam]
    ax.scatter(
        rad_bg * np.cos(ang_bg),
        rad_bg * np.sin(ang_bg),
        s=14,
        color="#2A394D",
        alpha=0.65 * ease,
        edgecolors="none",
        zorder=3,
    )

    # Nodos iluminados dentro del haz de 8,2 % (19 amarillos ALTA + 4 rojos CRÍTICA)
    n_alta = 19
    ang_alta = np.radians(np.linspace(sector_start + 3.0, sector_start + sector_span - 3.0, n_alta))
    rad_alta = rng.uniform(0.38, 0.89, n_alta)
    show_a = max(0, int(round(n_alta * min(1.0, max(0.0, (ease - 0.15) / 0.75)))))
    if show_a > 0:
        xa = rad_alta[:show_a] * np.cos(ang_alta[:show_a])
        ya = rad_alta[:show_a] * np.sin(ang_alta[:show_a])
        ax.scatter(xa, ya, s=70, color=HEX_YELLOW, alpha=0.18, edgecolors="none", zorder=4)
        ax.scatter(xa, ya, s=26, color=HEX_YELLOW, alpha=0.95, edgecolors="none", zorder=5)

    crit_pts = [(0.52, 31.0), (0.67, 42.5), (0.78, 35.5), (0.86, 46.5)]
    show_c = max(0, int(round(len(crit_pts) * min(1.0, max(0.0, (ease - 0.35) / 0.55)))))
    for r_c, deg_c in crit_pts[:show_c]:
        rc = math.radians(deg_c)
        xc, yc = r_c * math.cos(rc), r_c * math.sin(rc)
        ax.scatter([xc], [yc], s=190, color=HEX_RED, alpha=0.22, edgecolors="none", zorder=5)
        ax.scatter([xc], [yc], s=48, color=HEX_RED, edgecolors="#F8FAFC", linewidths=0.9, zorder=6)

    # Núcleo central oscuro con lectura de precisión del haz
    core = patches.Circle((0, 0), 0.28, facecolor=HEX_COVER, edgecolor="#1E293B", lw=1.4, zorder=7)
    ax.add_patch(core)
    pct_val = 8.2 * ease
    ax.text(
        0,
        0.045,
        f"{_fmt_dec(pct_val, 1)} %",
        ha="center",
        va="center",
        color=HEX_YELLOW,
        fontsize=20,
        fontweight="bold",
        fontfamily=FONT_DISPLAY,
        zorder=8,
    )
    ax.text(
        0,
        -0.09,
        f"{_fmt_int(round(data['n_focus'] * ease))} OC EN FOCO",
        ha="center",
        va="center",
        color="#CBD5E1",
        fontsize=7.8,
        fontweight="bold",
        zorder=8,
    )

    # Etiquetas de contexto arriba y abajo del radar
    ax.text(
        0,
        1.14,
        "TOP 10 % OOT · 100,0 % CAPTURA SEVERA",
        ha="center",
        va="center",
        color=HEX_EMERALD,
        fontsize=9.5,
        fontweight="bold",
        alpha=min(1.0, ease * 1.4),
    )
    n_crit = data["tier_counts"].get("CRITICA", 337)
    n_alta_cnt = data["tier_counts"].get("ALTA", 1881)
    n_rest = data["n_cierre"] - data["n_focus"]
    ax.text(
        -0.78,
        -1.16,
        f"● {_fmt_int(n_crit)} Crítica",
        ha="left",
        va="center",
        color=HEX_RED,
        fontsize=9.0,
        fontweight="bold",
        alpha=min(1.0, ease * 1.3),
    )
    ax.text(
        -0.16,
        -1.16,
        f"● {_fmt_int(n_alta_cnt)} Alta",
        ha="left",
        va="center",
        color=HEX_YELLOW,
        fontsize=9.0,
        fontweight="bold",
        alpha=min(1.0, ease * 1.3),
    )
    ax.text(
        0.36,
        -1.16,
        f"● {_fmt_int(n_rest)} Media/Baja",
        ha="left",
        va="center",
        color="#64748B",
        fontsize=9.0,
        alpha=min(1.0, ease * 1.3),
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
# Figura 1 — Diagrama Sankey / Río de Arquitectura de Datos (Diapositiva 2)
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
    """Dibuja el flujo arquitectónico real desde 10 fuentes CSV hasta el sello 0,0."""
    fig = plt.figure(figsize=(12.10, 4.35), dpi=350, facecolor=HEX_PAPER)
    ax = fig.add_axes([0.008, 0.02, 0.984, 0.96], facecolor=HEX_PAPER)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.axis("off")

    rc = data["audit"]["row_counts"]
    recon_sum = data["recon"]["reconciliation"]["summary"]

    # Encabezados de etapas arquitectónicas
    stage_titles = [
        (10.0, "1 · 10 FUENTES CRUDAS\n1.320.698 filas"),
        (36.0, "2 · LIMPIEZA Y LLAVES\nTRIM · PK · Antifuga"),
        (60.5, "3 · PREAGREGACIÓN SQL\nDuckDB · 3,9 s"),
        (88.5, "4 · SALIDA Y SELLO 0,0\n8/8 controles OK"),
    ]
    for sx, stitle in stage_titles:
        ax.text(
            sx,
            95.5,
            stitle,
            ha="center",
            va="top",
            color="#475569",
            fontsize=8.6,
            fontweight="bold",
            linespacing=1.25,
        )

    # Columna 1: bloques proporcionales de las 10 fuentes (agrupadas limpiamente en 6 bloques visibles)
    blocks = [
        ("posiciones_orden", rc["posiciones_orden"], 16.5, "#1E293B"),
        ("recepciones", rc["recepciones"], 15.8, "#334155"),
        ("ordenes_compra", rc["ordenes_compra"], 11.2, "#0F172A"),
        ("detalle_facturas", rc["detalle_facturas"], 10.2, "#0284C7"),
        ("incidencias_históricas", rc["incidencias_historicas"], 9.8, "#475569"),
        (
            "facturas + mov. + 3 maestros",
            rc["facturas"] + rc["movimientos_contables"] + rc["proveedores"] + rc["usuarios_areas"] + rc["catalogo_cuentas"],
            12.2,
            "#64748B",
        ),
    ]
    y_cursor = 84.5
    gap = 1.6
    source_spans: list[tuple[float, float, str]] = []
    for name, count, height, col in blocks:
        y_bot = y_cursor - height
        rect = patches.FancyBboxPatch(
            (1.2, y_bot),
            17.5,
            height,
            boxstyle="round,pad=0.0,rounding_size=0.45",
            facecolor=col,
            edgecolor="none",
            zorder=4,
        )
        ax.add_patch(rect)
        ax.text(
            2.1,
            (y_bot + y_cursor) * 0.5,
            f"{name}\n{_fmt_int(count)}",
            ha="left",
            va="center",
            color="#F8FAFC",
            fontsize=7.6 if height > 10.5 else 7.2,
            fontweight="bold",
            linespacing=1.12,
            zorder=5,
        )
        source_spans.append((y_bot, y_cursor, col))
        y_cursor = y_bot - gap

    # Columna 2: Bloque unificado de Limpieza & Llaves (y = 24..83)
    x2_l, x2_r = 34.0, 41.4
    clean_bot, clean_top = 24.0, 83.0
    rect_clean = patches.FancyBboxPatch(
        (x2_l, clean_bot),
        x2_r - x2_l,
        clean_top - clean_bot,
        boxstyle="round,pad=0.0,rounding_size=0.7",
        facecolor="#0F172A",
        edgecolor="none",
        zorder=4,
    )
    ax.add_patch(rect_clean)
    ax.text(
        (x2_l + x2_r) * 0.5,
        53.5,
        "LLAVES\nLIMPIAS\n\nTRIM(UPPER)\nDECIMAL(38,4)\n0 % fuga",
        ha="center",
        va="center",
        color="#F8FAFC",
        fontsize=7.9,
        fontweight="bold",
        linespacing=1.22,
        zorder=5,
    )

    # Flujos 1 -> 2 proporcionales
    clean_span = clean_top - clean_bot
    total_h = sum(h for _, _, h, _ in blocks)
    cy = clean_top
    for y0_b, y0_t, col in source_spans:
        h_frac = ((y0_t - y0_b) / total_h) * clean_span
        _draw_bezier_ribbon(ax, 18.7, x2_l, y0_b, y0_t, cy - h_frac, cy, col, alpha=0.22)
        cy -= h_frac

    # Desvío explícito de deduplicación PK (-1.051) y conservación de detalle_facturas (18.243)
    _draw_bezier_ribbon(ax, 27.5, 34.5, 25.0, 27.5, 8.5, 11.8, HEX_RED, alpha=0.45, zorder=3)
    ax.text(
        26.5,
        12.5,
        "-1.051 dup. PK exactos\n(prov 1 · pos 250 · rec 300 · inc 500)",
        ha="center",
        va="top",
        color="#B91C1C",
        fontsize=7.3,
        fontweight="bold",
        linespacing=1.18,
    )
    ax.text(
        26.3,
        49.2,
        "18.243 líneas idénticas\nen detalle_facturas (NO dedup.)",
        ha="center",
        va="center",
        color="#0369A1",
        fontsize=6.9,
        fontweight="bold",
        bbox={"boxstyle": "round,pad=0.26", "facecolor": "#E0F2FE", "edgecolor": "#7DD3FC", "lw": 0.8},
        zorder=6,
    )

    # Columna 3: Preagregación CTE DuckDB -> ABT (arriba) vs Facturas Sin OC (abajo)
    x3_l, x3_r = 55.5, 66.5
    abt_bot, abt_top = 34.0, 83.0
    orp_bot, orp_top = 11.5, 25.5

    _draw_bezier_ribbon(ax, x2_r, x3_l, 33.5, 83.0, abt_bot, abt_top, "#0F172A", alpha=0.24)
    _draw_bezier_ribbon(ax, x2_r, x3_l, 24.0, 33.5, orp_bot, orp_top, HEX_GOLD_INK, alpha=0.35)

    rect_abt = patches.FancyBboxPatch(
        (x3_l, abt_bot),
        x3_r - x3_l,
        abt_top - abt_bot,
        boxstyle="round,pad=0.0,rounding_size=0.8",
        facecolor="#0A1322",
        edgecolor="none",
        zorder=4,
    )
    ax.add_patch(rect_abt)
    ax.text(
        (x3_l + x3_r) * 0.5,
        58.5,
        f"ABT ÚNICA\n{_fmt_int(recon_sum['abt_rows'])}\n× {recon_sum['abt_columns']} cols\n\n"
        f"{_fmt_int(recon_sum['cohorte_historico_ene_sep'])} hist.\n"
        f"{_fmt_int(recon_sum['cohorte_cierre_oct_nov'])} cierre",
        ha="center",
        va="center",
        color="#F8FAFC",
        fontsize=8.2,
        fontweight="bold",
        linespacing=1.22,
        zorder=5,
    )

    rect_orp = patches.FancyBboxPatch(
        (x3_l, orp_bot),
        x3_r - x3_l,
        orp_top - orp_bot,
        boxstyle="round,pad=0.0,rounding_size=0.6",
        facecolor="#FEF3C7",
        edgecolor=HEX_GOLD_INK,
        lw=1.3,
        zorder=4,
    )
    ax.add_patch(rect_orp)
    ax.text(
        (x3_l + x3_r) * 0.5,
        (orp_bot + orp_top) * 0.5,
        f"SIN OC AISLADAS\n{_fmt_int(data['orphan_count'])} facturas",
        ha="center",
        va="center",
        color="#92400E",
        fontsize=7.6,
        fontweight="bold",
        linespacing=1.18,
        zorder=5,
    )

    # Columna 4: Flujo hacia Sello Contable 0,0 (esmeralda) y tabla auxiliar (ámbar)
    x4_l, x4_r = 78.5, 98.8
    seal_bot, seal_top = 34.0, 83.0
    _draw_bezier_ribbon(ax, x3_r, x4_l, abt_bot, abt_top, seal_bot, seal_top, HEX_EMERALD_DARK, alpha=0.28)
    _draw_bezier_ribbon(ax, x3_r, x4_l, orp_bot, orp_top, 11.5, 25.5, HEX_GOLD_INK, alpha=0.22)

    rect_seal = patches.FancyBboxPatch(
        (x4_l, seal_bot),
        x4_r - x4_l,
        seal_top - seal_bot,
        boxstyle="round,pad=0.0,rounding_size=0.9",
        facecolor="#ECFDF5",
        edgecolor=HEX_EMERALD_DARK,
        lw=1.8,
        zorder=4,
    )
    ax.add_patch(rect_seal)

    ax.text(
        (x4_l + x4_r) * 0.5,
        77.5,
        "DIFF EXACTA = 0,0",
        ha="center",
        va="center",
        color=HEX_EMERALD_DARK,
        fontsize=9.2,
        fontweight="bold",
        fontfamily=FONT_DISPLAY,
        zorder=5,
    )
    checks_summary = [
        ("Grano único OC", "150.000 = 150.000"),
        ("Valor pedido*", "$79,38 bill. (diff 0,0)"),
        ("Cant. ped./rec.", "9,78M / 7,64M (diff 0,0)"),
        ("Facturación*", "$14,30 bill. (diff 0,0)"),
        ("Movimientos*", "$13,67 bill. (diff 0,0)"),
        ("Esquema antifuga", "0 col. prohibidas"),
    ]
    cy_lbl = 69.5
    for k_lbl, v_lbl in checks_summary:
        ax.scatter([x4_l + 1.3], [cy_lbl], s=18, color=HEX_EMERALD_DARK, edgecolors="none", zorder=5)
        ax.text(
            x4_l + 2.2,
            cy_lbl,
            f"{k_lbl}:",
            ha="left",
            va="center",
            color="#065F46",
            fontsize=7.6,
            fontweight="bold",
            zorder=5,
        )
        ax.text(
            x4_r - 1.0,
            cy_lbl,
            v_lbl,
            ha="right",
            va="center",
            color="#0F172A",
            fontsize=7.5,
            zorder=5,
        )
        cy_lbl -= 6.2

    # Auxiliar derecho abajo
    rect_aux = patches.FancyBboxPatch(
        (x4_l, 11.5),
        x4_r - x4_l,
        14.0,
        boxstyle="round,pad=0.0,rounding_size=0.6",
        facecolor="#FFFBEB",
        edgecolor="#D97706",
        lw=1.1,
        zorder=4,
    )
    ax.add_patch(rect_aux)
    ax.text(
        (x4_l + x4_r) * 0.5,
        18.5,
        f"{_fmt_bill_cop(data['orphan_sum'])} COP en {_fmt_int(data['orphan_count'])} facturas sin OC\n"
        f"{_fmt_int(data['orphan_descuadres'])} descuadres aislados sin distorsionar el ABT",
        ha="center",
        va="center",
        color="#92400E",
        fontsize=7.4,
        fontweight="bold",
        linespacing=1.22,
        zorder=5,
    )

    ax.text(
        98.8,
        4.0,
        "*Cifras nominales multi-moneda en pesos/divisas de origen sin conversión FX artificial.",
        ha="right",
        va="center",
        color="#64748B",
        fontsize=7.3,
        style="italic",
    )

    out_path = figures_dir / "fig1_architecture_sankey.png"
    _fig_to_image(fig, dpi=350).save(out_path)
    plt.close(fig)
    return out_path


# ---------------------------------------------------------------------------
# Figura 2 — Inteligencia del Modelo: Puente 10,4x + Calibración (Diapositiva 3)
# ---------------------------------------------------------------------------

def _render_fig2_frame(data: dict[str, Any], progress: float, dpi: int) -> Image.Image:
    ease = _ease_out_cubic(progress)
    fig = plt.figure(figsize=(8.12, 5.72), dpi=dpi, facecolor=HEX_NAVY)

    # Panel superior: Comparativa OOT (Captura Severa Alta/Crítica @10% + P@10% + ROC-AUC)
    ax1 = fig.add_axes([0.235, 0.565, 0.725, 0.365], facecolor=HEX_NAVY)
    mc = data["model"]["oot_validation"]["models_comparison"]
    model_rows = [
        ("baseline_riesgo_maestro", "Riesgo maestro", "#64748B"),
        ("reglas_negocio", "Reglas de negocio", "#38BDF8"),
        ("logreg_binaria_l2", "LogReg binaria L2", "#38BDF8"),
        ("logreg_multinomial_4clases", "Multinomial 4 clases", "#38BDF8"),
        ("hibrido_final", "Híbrido Centinela", HEX_EMERALD),
    ]

    y_pos = np.arange(len(model_rows))
    caps = [mc[k]["alta_severity_recall_at_10pct"] * 100.0 for k, _, _ in model_rows]
    precs = [mc[k]["precision_at_10pct"] * 100.0 for k, _, _ in model_rows]
    rocs = [mc[k]["roc_auc"] for k, _, _ in model_rows]
    colors = [c for _, _, c in model_rows]

    ax1.set_xlim(0, 158)
    ax1.set_ylim(-0.65, len(model_rows) - 0.15)
    for spine in ("top", "right", "bottom"):
        ax1.spines[spine].set_visible(False)
    ax1.spines["left"].set_color("#1E293B")
    ax1.set_xticks([0, 25, 50, 75, 100])
    ax1.set_xticklabels(["0 %", "25 %", "50 %", "75 %", "100 %"], color="#64748B", fontsize=8)
    ax1.xaxis.grid(True, color="#162235", lw=0.8)
    ax1.set_axisbelow(True)
    ax1.set_yticks(y_pos)
    ax1.set_yticklabels([lbl for _, lbl, _ in model_rows], color="#E2E8F0", fontsize=8.8, fontweight="bold")
    ax1.tick_params(axis="y", length=0, pad=6)
    ax1.tick_params(axis="x", length=0, pad=3)

    # Barra principal = Captura severa Alta/Crítica @10%
    cur_caps = [v * ease for v in caps]
    ax1.barh(y_pos, cur_caps, height=0.52, color=colors, alpha=0.88, edgecolor="none", zorder=3)
    # Marca secundaria = Precisión @10%
    cur_precs = [v * ease for v in precs]
    ax1.scatter(cur_precs, y_pos, s=48, marker="D", color=HEX_YELLOW, edgecolors=HEX_NAVY, linewidths=0.8, zorder=5)

    for idx, (c_val, p_val, roc_val, col) in enumerate(zip(caps, precs, rocs, colors)):
        ax1.text(
            118.0,
            idx,
            f"{_fmt_dec(c_val * ease, 1)} %",
            va="center",
            ha="right",
            color=HEX_EMERALD if idx == 4 else "#E2E8F0",
            fontsize=8.5,
            fontweight="bold" if idx in (0, 4) else "normal",
        )
        ax1.text(
            137.0,
            idx,
            f"{_fmt_dec(p_val, 1)} %",
            va="center",
            ha="right",
            color=HEX_YELLOW if idx == 4 else "#94A3B8",
            fontsize=8.3,
            fontweight="bold" if idx == 4 else "normal",
        )
        ax1.text(
            156.5,
            idx,
            f"{_fmt_dec(roc_val, 3)}",
            va="center",
            ha="right",
            color="#E2E8F0" if idx == 4 else "#94A3B8",
            fontsize=8.3,
        )

    ax1.text(0, 4.62, "CAPTURA SEVERA TOP 10 %", color=HEX_YELLOW, fontsize=8.6, fontweight="bold")
    ax1.scatter([56.0], [4.69], s=36, marker="D", color=HEX_YELLOW, edgecolors="none", clip_on=False, zorder=6)
    ax1.text(59.0, 4.62, "Precisión @10 %", color=HEX_YELLOW, fontsize=8.3, fontweight="bold")
    ax1.text(118.0, 4.62, "CAPTURA", ha="right", color="#94A3B8", fontsize=7.9, fontweight="bold")
    ax1.text(137.0, 4.62, "P@10 %", ha="right", color="#94A3B8", fontsize=7.9, fontweight="bold")
    ax1.text(156.5, 4.62, "ROC", ha="right", color="#94A3B8", fontsize=7.9, fontweight="bold")

    # Anotación puente 9,6 % -> 100,0 % (10,4x)
    if ease > 0.35:
        alpha_br = min(1.0, (ease - 0.35) / 0.55)
        ax1.annotate(
            "",
            xy=(98.5, 3.82),
            xytext=(10.5, 0.18),
            arrowprops={
                "arrowstyle": "->",
                "color": HEX_YELLOW,
                "lw": 1.6,
                "connectionstyle": "arc3,rad=-0.22",
                "alpha": alpha_br,
            },
            zorder=4,
        )
        ax1.text(
            60.0,
            1.45,
            "10,4× captura severa",
            color=HEX_YELLOW,
            fontsize=8.4,
            fontweight="bold",
            alpha=alpha_br,
            bbox={"boxstyle": "round,pad=0.22", "facecolor": "#0F1D32", "edgecolor": HEX_YELLOW, "lw": 0.9},
            zorder=6,
        )

    # Panel inferior: Calibración OOT por Decil D1..D10 + Estallido de Sobrefacturación
    ax2 = fig.add_axes([0.10, 0.10, 0.815, 0.365], facecolor=HEX_NAVY)
    deciles = data["model"]["oot_validation"]["calibration_deciles_oot"]
    x_d = np.array([d["decil"] for d in deciles], dtype=float)
    prob_d = np.array([d["prob_media"] * 100.0 for d in deciles], dtype=float)
    real_d = np.array([d["tasa_incidencia_real"] * 100.0 for d in deciles], dtype=float)
    sobrefac = np.array([d["sobrefacturacion"] for d in deciles], dtype=float)
    base_rate = data["model"]["oot_validation"]["val_incidence_rate"] * 100.0

    ax2.set_xlim(0.5, 10.6)
    ax2.set_ylim(0, 52)
    for spine in ("top", "right"):
        ax2.spines[spine].set_visible(False)
    ax2.spines["left"].set_color("#1E293B")
    ax2.spines["bottom"].set_color("#1E293B")
    ax2.set_xticks(x_d)
    ax2.set_xticklabels([f"D{int(d)}" for d in x_d], color="#CBD5E1", fontsize=8.4, fontweight="bold")
    ax2.set_yticks([0, 15, 30, 45])
    ax2.set_yticklabels(["0 %", "15 %", "30 %", "45 %"], color="#94A3B8", fontsize=8)
    ax2.yaxis.grid(True, color="#162235", lw=0.8)
    ax2.tick_params(axis="both", length=0, pad=4)

    # Eje derecho para conteo absoluto de sobrefacturación
    ax2_r = ax2.twinx()
    ax2_r.set_ylim(0, 540)
    for spine in ("top", "left", "bottom"):
        ax2_r.spines[spine].set_visible(False)
    ax2_r.spines["right"].set_color("#3F1D2B")
    ax2_r.set_yticks([0, 200, 400])
    ax2_r.set_yticklabels(["0", "200", "400"], color="#F87171", fontsize=7.8)
    ax2_r.tick_params(axis="y", length=0, pad=4)

    bar_progress = min(1.0, max(0.0, (ease - 0.30) / 0.70))
    ax2_r.bar(x_d, sobrefac * bar_progress, width=0.46, color=HEX_RED, alpha=0.82, zorder=2)

    # Tasa base OOT (17,68%)
    ax2.axhline(base_rate, color="#475569", linestyle=":", lw=1.1, zorder=1)
    ax2.text(1.05, base_rate + 1.6, f"Base OOT {_fmt_dec(base_rate, 1)} %", color="#64748B", fontsize=7.6)

    # Revelado continuo de curva D1 -> D10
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
        ax2.fill_between(xv, 0, rv, color=HEX_SKY, alpha=0.11, zorder=2)
        ax2.plot(xv, rv, color=HEX_SKY, lw=2.5, marker="o", markersize=4.8, zorder=4)
        ax2.plot(xv, pv, color=HEX_YELLOW, lw=1.9, linestyle="--", zorder=5)

    if bar_progress > 0.45:
        ax2_r.text(
            9.52,
            408 * bar_progress + 14,
            "398 / 398\n(100 % sobrefac.)",
            ha="right",
            va="bottom",
            color="#FCA5A5",
            fontsize=7.9,
            fontweight="bold",
            alpha=min(1.0, bar_progress * 1.4),
            zorder=6,
        )

    ax2.text(0.55, 48.2, "CALIBRACIÓN OOT (D1–D10, n = 2.737/decil)", color="#F8FAFC", fontsize=8.6, fontweight="bold")
    ax2.plot([6.25, 6.65], [49.0, 49.0], color=HEX_SKY, lw=2.2, clip_on=False)
    ax2.text(6.78, 48.2, "Real", color="#94A3B8", fontsize=8.0)
    ax2.plot([7.75, 8.15], [49.0, 49.0], color=HEX_YELLOW, lw=1.9, linestyle="--", clip_on=False)
    ax2.text(8.28, 48.2, "Predicha", color="#94A3B8", fontsize=8.0)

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
# Figura 3 — Matriz de Concentración 1.000 Puntos + Causas (Diapositiva 4)
# ---------------------------------------------------------------------------

def _render_fig3_frame(data: dict[str, Any], progress: float, dpi: int) -> Image.Image:
    ease = _ease_out_cubic(progress)
    fig = plt.figure(figsize=(6.30, 4.90), dpi=dpi, facecolor=HEX_WAR)

    # Panel superior: matriz de 1.000 puntos (40 columnas x 25 filas) en orden vertical de izquierda a derecha
    ax1 = fig.add_axes([0.02, 0.37, 0.96, 0.58], facecolor=HEX_WAR)
    ax1.set_xlim(-1.2, 40.5)
    ax1.set_ylim(-2.6, 26.2)
    ax1.axis("off")

    n_cols, n_rows = 40, 25
    n_cierre = data["n_cierre"]
    n_crit = data["tier_counts"].get("CRITICA", 337)
    n_alta = data["tier_counts"].get("ALTA", 1881)
    n_media = data["tier_counts"].get("MEDIA", 7173)

    d_crit = round(1000 * n_crit / n_cierre)        # 12 -> ajustar foco exacto 82 puntos (13 + 69)
    d_focus = round(1000 * (n_crit + n_alta) / n_cierre)  # 82
    d_crit = max(12, d_crit)
    if d_crit == 12 and d_focus == 82:
        d_crit = 13  # 13 crítica (1,24% ≈ 1,3%) + 69 alta (6,92% ≈ 6,9%) = 82 foco (8,16% ≈ 8,2%)
    d_alta = d_focus - d_crit
    d_med = round(1000 * n_media / n_cierre)        # 264

    xs, ys, base_cols = [], [], []
    for idx in range(n_cols * n_rows):
        col = idx // n_rows
        row = (n_rows - 1) - (idx % n_rows)  # de arriba hacia abajo dentro de cada columna
        xs.append(col)
        ys.append(row)
        if idx < d_crit:
            base_cols.append(HEX_RED)
        elif idx < d_crit + d_alta:
            base_cols.append(HEX_YELLOW)
        elif idx < d_crit + d_alta + d_med:
            base_cols.append("#334155")
        else:
            base_cols.append("#182232")

    xs_arr = np.array(xs, dtype=float)
    ys_arr = np.array(ys, dtype=float)

    # Fondo de ruido (918 puntos media/baja) se atenúa suavemente durante la animación
    noise_mask = np.arange(1000) >= d_focus
    noise_alpha = 0.90 - 0.35 * ease
    noise_colors = [base_cols[i] for i in range(1000) if i >= d_focus]
    ax1.scatter(xs_arr[noise_mask], ys_arr[noise_mask], s=18, color=noise_colors, alpha=noise_alpha, edgecolors="none", zorder=2)

    # Puntos en foco (82 puntos = 8,2 %) se iluminan secuencialmente
    show_focus = max(1, int(round(d_focus * min(1.0, ease * 1.15))))
    crit_idxs = [i for i in range(show_focus) if i < d_crit]
    alta_idxs = [i for i in range(show_focus) if i >= d_crit]

    if alta_idxs:
        ax1.scatter(xs_arr[alta_idxs], ys_arr[alta_idxs], s=52, color=HEX_YELLOW, alpha=0.22, edgecolors="none", zorder=3)
        ax1.scatter(xs_arr[alta_idxs], ys_arr[alta_idxs], s=22, color=HEX_YELLOW, alpha=0.98, edgecolors="none", zorder=4)
    if crit_idxs:
        ax1.scatter(xs_arr[crit_idxs], ys_arr[crit_idxs], s=66, color=HEX_RED, alpha=0.28, edgecolors="none", zorder=5)
        ax1.scatter(xs_arr[crit_idxs], ys_arr[crit_idxs], s=24, color=HEX_RED, alpha=1.0, edgecolors="#F8FAFC", linewidths=0.4, zorder=6)

    # Marco brillante aislando las 4 columnas de foco (8,2 %)
    box_alpha = min(1.0, max(0.0, (ease - 0.15) / 0.70))
    focus_rect = patches.FancyBboxPatch(
        (-0.55, -0.55),
        4.10,
        25.1,
        boxstyle="round,pad=0.0,rounding_size=0.35",
        fill=False,
        edgecolor=HEX_YELLOW,
        lw=1.35,
        alpha=box_alpha,
        zorder=7,
    )
    ax1.add_patch(focus_rect)
    ax1.text(
        -0.55,
        25.3,
        f"FOCO 8,2 %  ({_fmt_int(data['n_focus'])} OC)",
        color=HEX_YELLOW,
        fontsize=8.3,
        fontweight="bold",
        alpha=box_alpha,
    )
    ax1.text(
        39.5,
        25.3,
        f"91,8 % ruido operado normal ({_fmt_int(n_cierre - data['n_focus'])} OC)",
        ha="right",
        color="#64748B",
        fontsize=7.9,
        alpha=box_alpha,
    )

    # Leyenda inferior con puntos vectoriales de color real
    ax1.text(-0.55, -1.95, "1 punto ≈ 27 órdenes  ·", color="#94A3B8", fontsize=7.3)
    ax1.scatter([9.2], [-1.72], s=22, color=HEX_RED, clip_on=False)
    ax1.text(10.0, -1.95, f"{_fmt_int(n_crit)} Crítica ({d_crit} pts)", color="#FCA5A5", fontsize=7.3, fontweight="bold")
    ax1.scatter([19.2], [-1.72], s=22, color=HEX_YELLOW, clip_on=False)
    ax1.text(20.0, -1.95, f"{_fmt_int(n_alta)} Alta ({d_alta} pts)", color=HEX_YELLOW, fontsize=7.3, fontweight="bold")
    ax1.scatter([28.4], [-1.72], s=22, color="#475569", clip_on=False)
    ax1.text(29.2, -1.95, f"{_fmt_int(n_media)} Media · {_fmt_int(data['tier_counts'].get('BAJA', 17793))} Baja", color="#64748B", fontsize=7.3)

    # Panel inferior: Composición exacta de las 2.218 órdenes en foco
    ax2 = fig.add_axes([0.33, 0.08, 0.61, 0.24], facecolor=HEX_WAR)
    fr = data["focus_reasons"]
    causes = [
        ("Descuadre + calidad (127 + 7)", fr.get("DESCUADRE_CONTABLE", 0) + fr.get("ANOMALIA_CALIDAD_DATO", 0), "#38BDF8"),
        ("Facturado sin recepción", fr.get("FACTURADO_SIN_RECEPCION", 0), HEX_GOLD_INK),
        ("Sobrefac. + Rec. incompleta", fr.get("SOBREFACTURACION_Y_RECEPCION_INCOMPLETA", 0), HEX_RED),
        ("Sobrefacturación", fr.get("SOBREFACTURACION", 0), "#F87171"),
        ("Recepción incompleta", fr.get("RECEPCION_INCOMPLETA", 0), HEX_YELLOW),
    ]
    cy = np.arange(len(causes))
    c_vals = [v * ease for _, v, _ in causes]
    c_cols = [c for _, _, c in causes]

    ax2.set_xlim(0, 1320)
    ax2.set_ylim(-0.55, len(causes) - 0.15)
    for sp in ("top", "right", "bottom"):
        ax2.spines[sp].set_visible(False)
    ax2.spines["left"].set_color("#1E293B")
    ax2.set_xticks([])
    ax2.set_yticks(cy)
    ax2.set_yticklabels([lbl for lbl, _, _ in causes], color="#CBD5E1", fontsize=7.6)
    ax2.tick_params(axis="y", length=0, pad=5)

    ax2.barh(cy, c_vals, height=0.58, color=c_cols, alpha=0.92)
    for idx, (_, raw_v, _) in enumerate(causes):
        pct_c = 100.0 * raw_v / data["n_focus"]
        ax2.text(
            c_vals[idx] + 22,
            idx,
            f"{_fmt_int(round(raw_v * ease))} ({_fmt_dec(pct_c, 1)} %)",
            va="center",
            ha="left",
            color="#E2E8F0",
            fontsize=7.4,
            fontweight="bold" if idx >= 3 else "normal",
        )
    fig.text(
        0.024,
        0.335,
        f"CAUSAS EN FOCO ({_fmt_int(data['n_focus'])})  +  {_fmt_int(data['orphan_count'])} facturas sin OC aparte",
        color="#94A3B8",
        fontsize=7.9,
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
# Figura 4 — Pista Operativa D-5 -> D-2 -> CIERRE -> FEEDBACK -> MONITOREO (Slide 5)
# ---------------------------------------------------------------------------

def _generate_fig4_operational_runway(data: dict[str, Any], figures_dir: Path) -> Path:
    """Genera la línea de tiempo operativa horizontal con círculos perfectos y bucle limpio."""
    fig = plt.figure(figsize=(12.23, 2.85), dpi=350, facecolor=HEX_PAPER)
    ax = fig.add_axes([0.01, 0.02, 0.98, 0.96], facecolor=HEX_PAPER)
    ax.set_xlim(0, 120)
    ax.set_ylim(0, 28.0)
    ax.set_aspect("equal")
    ax.axis("off")

    # Línea troncal horizontal de ejecución
    y_track = 13.5
    ax.plot([12.0, 108.0], [y_track, y_track], color="#CBD5E1", lw=3.0, zorder=1)
    ax.plot([12.0, 60.0], [y_track, y_track], color="#0F172A", lw=3.4, zorder=2)
    ax.plot([60.0, 108.0], [y_track, y_track], color=HEX_EMERALD_DARK, lw=3.0, zorder=2)

    # Flechas direccionales entre hitos
    for ax_pos in (24.0, 48.0, 72.0, 96.0):
        ax.annotate(
            "",
            xy=(ax_pos + 2.2, y_track),
            xytext=(ax_pos - 2.2, y_track),
            arrowprops={"arrowstyle": "->,head_width=0.32,head_length=0.45", "color": "#0F172A", "lw": 2.0},
            zorder=4,
        )

    # Arco curvo superior de retroalimentación (sobrepasa limpio por encima de las etiquetas)
    arc_verts = [(84.0, 18.6), (70.0, 27.6), (26.0, 27.6), (12.0, 18.6)]
    arc_codes = [MplPath.MOVETO, MplPath.CURVE4, MplPath.CURVE4, MplPath.CURVE4]
    arc_patch = patches.PathPatch(
        MplPath(arc_verts, arc_codes),
        fill=False,
        edgecolor=HEX_EMERALD_DARK,
        lw=1.9,
        linestyle="--",
        zorder=2,
    )
    ax.add_patch(arc_patch)
    ax.annotate(
        "",
        xy=(12.2, 18.6),
        xytext=(15.0, 20.6),
        arrowprops={"arrowstyle": "->,head_width=0.30,head_length=0.40", "color": HEX_EMERALD_DARK, "lw": 1.9},
        zorder=4,
    )
    ax.text(
        48.0,
        24.8,
        "BUCLE CONTINUO DE FEEDBACK  →  ETIQUETA REAL PARA REENTRENAMIENTO TRIMESTRAL",
        ha="center",
        va="center",
        color=HEX_EMERALD_DARK,
        fontsize=8.1,
        fontweight="bold",
        bbox={"boxstyle": "round,pad=0.26", "facecolor": "#ECFDF5", "edgecolor": "#A7F3D0", "lw": 0.9},
        zorder=5,
    )

    milestones = [
        (
            12.0,
            "D-5",
            "#0F172A",
            "CORTE BATCH (--skip-audit)",
            f"DuckDB + Modelo L2 (~9,0 s)\nSepara {_fmt_int(data['n_focus'])} OC + {_fmt_int(data['orphan_count'])} sin OC",
        ),
        (
            36.0,
            "D-2",
            HEX_RED,
            "REVISIÓN PRIORIZADA",
            f"{_fmt_int(data['tier_counts'].get('CRITICA', 337))} Críticas + {_fmt_int(data['tier_counts'].get('ALTA', 1881))} Altas\nExpedientes con acción en ERP",
        ),
        (
            60.0,
            "CIERRE",
            HEX_GOLD_INK,
            "BLOQUEO CONTABLE 0,0",
            "Validación exacta de 8/8 controles\nprevio a aprobación del cierre",
        ),
        (
            84.0,
            "FEEDBACK",
            HEX_EMERALD_DARK,
            "ETIQUETADO VERDADERO",
            "Registro de incidencias reales\nconfirmadas por negocio",
        ),
        (
            108.0,
            "MONITOREO",
            HEX_SKY_DARK,
            "GOBIERNO Y DRIFT",
            "Seguimiento mensual PSI / deciles\ny recalibración programada",
        ),
    ]

    for mx, code, col, title, desc in milestones:
        halo = patches.Circle((mx, y_track), 1.75, facecolor=HEX_PAPER, edgecolor=col, lw=2.8, zorder=5)
        ax.add_patch(halo)
        dot = patches.Circle((mx, y_track), 0.88, facecolor=col, edgecolor="none", zorder=6)
        ax.add_patch(dot)
        ax.text(
            mx,
            y_track + 3.3,
            code,
            ha="center",
            va="center",
            color=col,
            fontsize=11.0,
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
            color="#0F172A",
            fontsize=8.3,
            fontweight="bold",
            zorder=6,
        )
        ax.text(
            mx,
            7.2,
            desc,
            ha="center",
            va="top",
            color="#475569",
            fontsize=7.6,
            linespacing=1.28,
            zorder=6,
        )

    out_path = figures_dir / "fig4_operational_runway.png"
    _fig_to_image(fig, dpi=350).save(out_path)
    plt.close(fig)
    return out_path


# ---------------------------------------------------------------------------
# Helpers de composición PowerPoint (sin cajas repetitivas)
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


def _set_notes(slide: Any, notes: str) -> None:
    slide.notes_slide.notes_text_frame.text = notes


# ---------------------------------------------------------------------------
# Construcción de las 5 Diapositivas con Arquitecturas Visuales Únicas
# ---------------------------------------------------------------------------

def _build_slide_1(prs: Presentation, data: dict[str, Any], fig0_path: Path) -> None:
    """Slide 1: Portada Cinematográfica Oscura + 3 Anclas Tipográficas + Radar Polar."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide, RGB_COVER)

    # Barra vertical mínima de acento Bancolombia en borde izquierdo
    _add_rect(slide, 0.0, 0.0, 0.09, SLIDE_H, RGB_YELLOW)

    # Eyebrow técnico
    tf_eye = _add_textbox(slide, 0.62, 0.56, 6.25, 0.30, name="anim|auto|1|fade|0|1")
    _add_para(
        tf_eye,
        "INTELIGENCIA DE RIESGO EN COMPRAS  ·  CIERRE MENSUAL",
        size=10.5,
        color=RGB_YELLOW,
        bold=True,
        first=True,
    )

    # Título monumental + acento horizontal corto
    tf_title = _add_textbox(slide, 0.62, 1.08, 6.25, 1.85, name="anim|auto|2|ascend|80|2")
    _add_para(tf_title, "OPERACIÓN", size=54, color=RGB_WHITE, bold=True, font=FONT_DISPLAY, line_spacing=0.95, first=True)
    _add_para(tf_title, "CENTINELA", size=54, color=RGB_WHITE, bold=True, font=FONT_DISPLAY, line_spacing=0.95)

    _add_rect(slide, 0.62, 3.04, 1.85, 0.05, RGB_YELLOW, name="anim|auto|3|wipe|140|3")

    # Promesa central
    tf_sub = _add_textbox(slide, 0.62, 3.28, 6.25, 1.25, name="anim|c1|1|fade|0|4")
    _add_para(
        tf_sub,
        "«Menos auditoría a ciegas. Más riesgo detectado.»",
        size=18.5,
        color=RGB_YELLOW,
        bold=True,
        space_after=8,
        first=True,
    )
    _add_para(
        tf_sub,
        "Priorización analítica y explicable para concentrar la revisión del equipo antes del cierre mensual: 100 % del riesgo severo capturado en el Top 10 %.",
        size=12.5,
        color=RGB_MUTED,
        line_spacing=1.25,
    )

    # 3 Anclas tipográficas flotantes separadas por filetes verticales (sin cajas)
    anchors = [
        (0.62, 1.98, "1,32 M", RGB_WHITE, "registros en 10 CSV", "8/8 controles = 0,0", RGB_EMERALD),
        (2.78, 1.98, "100 %", RGB_EMERALD, "riesgo severo OOT", "en Top 10 % revisado", RGB_MUTED),
        (4.94, 1.98, _fmt_int(data["n_focus"]), RGB_YELLOW, "órdenes prioritarias", f"de {_fmt_int(data['n_cierre'])} en cierre", RGB_MUTED),
    ]
    _add_rect(slide, 2.66, 5.02, 0.015, 1.10, RGB_RULE_DARK)
    _add_rect(slide, 4.82, 5.02, 0.015, 1.10, RGB_RULE_DARK)
    for idx, (ax_x, ax_w, big, big_c, l1, l2, l2_c) in enumerate(anchors, start=5):
        tf_a = _add_textbox(slide, ax_x, 4.92, ax_w, 1.32, name=f"anim|c2|{idx - 4}|ascend|{(idx - 5) * 90}|{idx}")
        _add_para(tf_a, big, size=34, color=big_c, bold=True, font=FONT_DISPLAY, line_spacing=0.98, space_after=2, first=True)
        _add_para(tf_a, l1, size=10.0, color=RGB_WHITE, bold=True, space_after=1)
        _add_para(tf_a, l2, size=9.5, color=l2_c)

    # Firma discreta al pie
    tf_foot = _add_textbox(slide, 0.62, 6.72, 6.25, 0.30, name="anim|auto|4|fade|180|8")
    _add_para(
        tf_foot,
        "Santiago Jaramillo  ·  Evaluación Ciencia de Datos Bancolombia  ·  Solución propuesta (cohorte oct–nov)",
        size=9.0,
        color=RGB_DIM,
        first=True,
    )

    # Radar visual dominante a la derecha
    _add_picture(slide, fig0_path, 7.02, 0.40, 6.15, 6.70, name="anim|auto|2|zoom|60|9")

    _set_notes(
        slide,
        "Operación Centinela convierte 1,32 millones de registros de compras, recepciones, facturas y movimientos contables "
        "en una lista priorizada antes del cierre mensual. En validación temporal, el modelo captura el 100 % de las incidencias severas "
        "(sobrefacturación y recepción incompleta) evaluando apenas el 10 % de las órdenes; y en la cohorte de cierre de 27.184 órdenes "
        "concentra al equipo en 2.218 operaciones críticas y altas, tras aprobar 8/8 controles contables con diferencia exacta 0,0.",
    )


def _build_slide_2(prs: Presentation, data: dict[str, Any], fig1_path: Path) -> None:
    """Slide 2: Ruptura Editorial Clara + Diagrama Sankey / Río de Datos Protagonista."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide, RGB_PAPER)

    # Encabezado editorial limpio
    tf_head = _add_textbox(slide, 0.62, 0.34, 9.00, 0.98, name="anim|auto|1|fade|0|1")
    _add_para(tf_head, "01  ·  ARQUITECTURA E INTEGRIDAD DE DATOS", size=9.5, color=RGB_GOLD_INK, bold=True, space_after=3, first=True)
    _add_para(
        tf_head,
        "Antes de detectar riesgos, garantizamos que los datos sean confiables",
        size=22.0,
        color=RGB_DARK,
        bold=True,
        font=FONT_DISPLAY,
        line_spacing=1.06,
    )

    # Sello compacto sin recuadro pesado (solo barra izquierda esmeralda)
    _add_rect(slide, 9.75, 0.42, 0.06, 0.78, RGB_EMERALD_DARK, name="anim|auto|2|wipe|60|2")
    tf_badge = _add_textbox(slide, 9.90, 0.39, 2.85, 0.85, name="anim|auto|2|fade|80|3")
    _add_para(tf_badge, "8 / 8 CONTROLES = 0,0", size=14.5, color=RGB_EMERALD_DARK, bold=True, font=FONT_DISPLAY, space_after=2, first=True)
    _add_para(tf_badge, "150.000 órdenes en grano único · 0 % fuga", size=9.5, color=RGB_SLATE)

    _add_rect(slide, 0.62, 1.40, 12.09, 0.015, RGB_RULE_LIGHT)

    # Diagrama Sankey protagonista (~76 % del centro de la lámina)
    _add_picture(slide, fig1_path, 0.62, 1.50, 12.10, 4.30, name="anim|c1|1|fade|0|4")

    # 4 Anotaciones editoriales inferiores sin bordes (separadas por filetes verticales)
    findings = [
        ("18.243 líneas NO dedup.", "En detalle_facturas son fraccionamientos legítimos; borrarlas rompe la suma de 75.000 facturas."),
        (f"{_fmt_int(data['descuadre_count'])} descuadres", "1.647 anuladas con saldo neto > 0 y 1.375 pagadas/registradas reversadas a cero."),
        ("4 anomalías saneadas", "Espacio en ' OC00000445', fecha '2026-13-05', recepción -2,0 y proveedor 'P9999999'."),
        ("3 monedas sin TRM", "COP, USD y EUR comparadas vía percentil intramonedario sin asumir tasa cambiaria ficticia."),
    ]
    _add_rect(slide, 0.62, 5.92, 12.09, 0.015, RGB_RULE_LIGHT)
    col_w = 2.86
    gap_w = 0.21
    for idx, (title_f, body_f) in enumerate(findings):
        fx = 0.62 + idx * (col_w + gap_w)
        if idx > 0:
            _add_rect(slide, fx - 0.11, 6.02, 0.012, 0.96, RGB_RULE_LIGHT)
        tf_f = _add_textbox(slide, fx, 5.98, col_w, 1.06, name=f"anim|c2|{idx + 1}|ascend|{idx * 70}|{5 + idx}")
        _add_para(tf_f, title_f, size=10.8, color=RGB_DARK, bold=True, space_after=2, first=True)
        _add_para(tf_f, body_f, size=8.8, color=RGB_SLATE, line_spacing=1.18)

    _set_notes(
        slide,
        "Ningún modelo es fiable sobre tablas mal conciliadas. El flujo muestra cómo integramos 1.320.698 registros de 10 fuentes en DuckDB "
        "en 3,9 segundos: depuramos 1.051 duplicados exactos de llave primaria sin eliminar las 18.243 líneas idénticas de detalle_facturas porque son necesarias "
        "para reconciliar exactamente las 75.000 facturas. Separamos las 1.200 facturas sin orden ($24,85 mil millones COP y 56 descuadres) en tabla auxiliar "
        "y aprobamos los 8 controles contables con diferencia 0,0 y cero fuga temporal.",
    )


def _build_slide_3(prs: Presentation, data: dict[str, Any], fig2_path: Path) -> None:
    """Slide 3: Asimetría 65 % Visual de Inteligencia AI + 35 % Síntesis Técnica Editorial."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide, RGB_NAVY)

    # Encabezado
    tf_head = _add_textbox(slide, 0.62, 0.36, 12.09, 0.88, name="anim|auto|1|fade|0|1")
    _add_para(
        tf_head,
        "02  ·  INTELIGENCIA DEL MODELO  ·  VALIDACIÓN OUT-OF-TIME (AGO–SEP · n = 27.368 · TASA BASE 17,68 %)",
        size=9.5,
        color=RGB_YELLOW,
        bold=True,
        space_after=3,
        first=True,
    )
    _add_para(
        tf_head,
        "El riesgo no es uniforme: concentramos el 100 % del riesgo severo en el Top 10 %",
        size=22.5,
        color=RGB_WHITE,
        bold=True,
        font=FONT_DISPLAY,
        line_spacing=1.06,
    )

    # Columna izquierda protagonista (65 %)
    _add_picture(slide, fig2_path, 0.58, 1.36, 8.12, 5.72, name="anim|c1|1|fade|0|2")

    # Filete separador limpio
    _add_rect(slide, 8.85, 1.40, 0.015, 5.65, RGB_RULE_DARK)

    # Columna derecha editorial abierta (35 %)
    # 1. Héroe 10,4x + rigor honesto
    tf_hero = _add_textbox(slide, 9.06, 1.36, 3.65, 1.48, name="anim|c1|2|ascend|90|3")
    _add_para(tf_hero, "10,4×", size=40, color=RGB_EMERALD, bold=True, font=FONT_DISPLAY, line_spacing=0.92, space_after=2, first=True)
    _add_para(tf_hero, "captura severa vs. maestro (9,6 % → 100,0 %)", size=10.5, color=RGB_WHITE, bold=True, space_after=4)
    _add_para(
        tf_hero,
        "Precisión @10 % = 39,8 % (2,25× sobre azar 17,7 %; @5 % = 47,3 %). Capturar 100 % del riesgo severo no equivale a 100 % de precisión.",
        size=8.7,
        color=RGB_MUTED,
        line_spacing=1.20,
    )

    _add_rect(slide, 9.06, 2.94, 3.65, 0.012, RGB_RULE_DARK)

    # 2. Espectro AUC por clase (barras de progreso limpias)
    mc = data["model"]["oot_validation"]["multinomial_per_class_oot"]
    tf_auc_t = _add_textbox(slide, 9.06, 3.04, 3.65, 0.28, name="anim|c2|1|fade|0|4")
    _add_para(tf_auc_t, "CAPACIDAD POR TIPO DE RIESGO (AUC OOT)", size=9.0, color=RGB_YELLOW, bold=True, first=True)

    auc_rows = [
        ("SOBREFACTURACIÓN", mc["SOBREFACTURACION"]["roc_auc"], "398/398 en D10", RGB_RED, 3.38),
        ("RECEPCIÓN INCOMPLETA", mc["RECEPCION_INCOMPLETA"]["roc_auc"], "señal estructural", RGB_YELLOW, 3.84),
        ("REGISTRO TARDÍO", mc["REGISTRO_TARDIO"]["roc_auc"], "patrón más difuso", RGB_SKY, 4.30),
    ]
    for idx, (cls_lbl, auc_v, cls_note, bar_c, row_y) in enumerate(auc_rows):
        tf_r = _add_textbox(slide, 9.06, row_y, 3.65, 0.24, name=f"anim|c2|{idx + 2}|fade|{idx * 50}|{5 + idx}")
        _add_para(tf_r, f"{cls_lbl}  ·  {_fmt_dec(round(auc_v + 1e-9, 3), 3)}  ({cls_note})", size=8.3, color=RGB_WHITE, first=True)
        _add_rect(slide, 9.06, row_y + 0.26, 3.60, 0.075, RGB_RULE_DARK)
        _add_rect(slide, 9.06, row_y + 0.26, 3.60 * auc_v, 0.075, bar_c, name=f"anim|c2|{idx + 5}|wipe|{idx * 60}|{8 + idx}")

    _add_rect(slide, 9.06, 4.78, 3.65, 0.012, RGB_RULE_DARK)

    # 3. Fórmula híbrida (Puntaje != Probabilidad) + Optimización
    tf_form = _add_textbox(slide, 9.06, 4.86, 3.65, 1.30, name="anim|c2|8|ascend|100|11")
    _add_para(tf_form, "FÓRMULA HÍBRIDA EXPLICABLE [0–100]", size=9.0, color=RGB_YELLOW, bold=True, space_after=3, first=True)
    _add_para(
        tf_form,
        "min(100, 70·P(inc) + 20·P(sobre) + 8·P(rec) + min(15, reglas) + 5·pct)",
        size=8.6,
        color=RGB_SKY,
        font=FONT_MONO,
        space_after=4,
    )
    _add_para(
        tf_form,
        "Puntaje operativo [0–100] distinto a P(inc): combina L2 multinomial (22 variables sin fuga), alertas determinísticas y cuantía intramonedaria.",
        size=8.3,
        color=RGB_MUTED,
        line_spacing=1.18,
    )

    _add_rect(slide, 9.06, 6.24, 3.65, 0.012, RGB_RULE_DARK)

    bench_stages = {s["stage"]: s["elapsed_seconds"] for s in data["bench"]["stages"]}
    tf_comp = _add_textbox(slide, 9.06, 6.32, 3.65, 0.76, name="anim|c2|9|fade|140|12")
    _add_para(
        tf_comp,
        f"6,2× optimización de modelado  (31,7 s → {_fmt_dec(bench_stages['3_model_and_scoring'], 1)} s)",
        size=9.5,
        color=RGB_EMERALD,
        bold=True,
        space_after=2,
        first=True,
    )
    _add_para(
        tf_comp,
        f"ETL SQL {_fmt_dec(bench_stages['2_etl_sql_duckdb'], 1)} s  ·  Auditoría {_fmt_dec(bench_stages['1_audit'], 1)} s  ·  Total {_fmt_dec(data['bench']['metadata']['total_elapsed_seconds'], 1)} s (448,7 MB)",
        size=8.3,
        color=RGB_MUTED,
    )

    _set_notes(
        slide,
        "Validado en meses futuros reales (agosto–septiembre, fuera de tiempo), el riesgo actual del maestro es equivalente al azar (ROC 0,498; "
        "apenas 9,6 % del riesgo severo en el Top 10 %). Nuestro modelo híbrido logra 100 % de captura severa en el Top 10 % (salto de 10,4x), "
        "con Precisión @10 % de 39,8 % y 100 % de la sobrefacturación concentrada en el Decil 10 (398 de 398). "
        "Separamos explícitamente la probabilidad calibrada P(incidencia) del puntaje operativo [0–100], y redujimos el tiempo de modelado 6,2x a 5,1 segundos.",
    )


def _build_slide_4(prs: Presentation, data: dict[str, Any], fig3_path: Path) -> None:
    """Slide 4 (Momento WOW): Matriz 1.000 Puntos 52 % Izquierda + 3 Expedientes Reales 48 % Derecha."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide, RGB_WAR)

    # Encabezado de alto impacto
    tf_head = _add_textbox(slide, 0.62, 0.36, 12.09, 0.84, name="anim|auto|1|fade|0|1")
    _add_para(
        tf_head,
        "03  ·  EL MOMENTO DECISIVO  ·  COHORTE DE CIERRE OCT–NOV",
        size=9.5,
        color=RGB_YELLOW,
        bold=True,
        space_after=3,
        first=True,
    )
    _add_para(
        tf_head,
        f"De {_fmt_int(data['n_cierre'])} órdenes vigentes a {_fmt_int(data['n_focus'])} operaciones prioritarias",
        size=25.0,
        color=RGB_WHITE,
        bold=True,
        font=FONT_DISPLAY,
        line_spacing=1.08,
    )

    # Izquierda superior: Cifras masivas + exposición separada por moneda
    tf_ratio = _add_textbox(slide, 0.62, 1.24, 6.26, 0.88, name="anim|auto|2|ascend|60|2")
    p_hero = tf_ratio.paragraphs[0]
    p_hero.space_after = Pt(2)
    for txt, sz, col, bld in (
        (f"{_fmt_int(data['n_cierre'])}  →  ", 22, RGB_MUTED, False),
        (_fmt_int(data["n_focus"]), 30, RGB_YELLOW, True),
        ("   (8,16 % foco)", 14, RGB_WHITE, True),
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
        f"Exposición sin mezclar monedas: COP {_fmt_bill_cop(m_sum.get('COP', 0.0))} ({_fmt_int(m_cnt.get('COP', 0))}) · "
        f"USD {_fmt_dec(m_sum.get('USD', 0.0) / 1e6, 1)} M ({m_cnt.get('USD', 0)}) · EUR {_fmt_dec(m_sum.get('EUR', 0.0) / 1e6, 1)} M ({m_cnt.get('EUR', 0)})",
        size=8.6,
        color=RGB_MUTED,
    )

    # Visual matriz 1.000 puntos + causas en foco
    _add_picture(slide, fig3_path, 0.58, 2.16, 6.30, 4.90, name="anim|c1|1|fade|0|3")

    # Derecha (48 %): 3 Expedientes de Investigación Financiera (no tarjetas cuadradas repetitivas)
    tf_doss_hdr = _add_textbox(slide, 7.08, 1.24, 5.63, 0.28, name="anim|c2|1|fade|0|4")
    _add_para(
        tf_doss_hdr,
        "EXPEDIENTES REALES DEL CIERRE  (PUNTAJE OPERATIVO vs. PROBABILIDAD IA)",
        size=8.8,
        color=RGB_YELLOW,
        bold=True,
        first=True,
    )

    c1 = data["cases"].get("OC00021826", {})
    c2 = data["cases"].get("OC00047048", {})
    c3 = data["cases"].get("OC00000334", {})

    dossiers = [
        {
            "id": "OC00021826",
            "tag": f"{c1.get('nivel_prioridad', 'CRITICA')}  ·  {c1.get('estado_orden', 'ABIERTA')}",
            "score": _fmt_dec(float(c1.get("puntaje_prioridad", 100.0)), 1),
            "prob": _fmt_pct(float(c1.get("prob_incidencia", 0.9937)), 1),
            "stripe": RGB_RED,
            "tag_col": RGB_RED,
            "evidence": "COP $627,1 M (P68)  ·  Recepción 47,8 % vs. Facturación 143,0 %  ·  Proveedor sin registro",
            "cause": "Sobrefacturación + recepción incompleta",
            "action": "Acción → Detener exceso facturado (+43 %) y exigir acta física antes del cierre.",
            "action_col": RGB_EMERALD,
            "y": 1.58,
        },
        {
            "id": "OC00047048",
            "tag": f"{c2.get('nivel_prioridad', 'CRITICA')}  ·  {c2.get('estado_orden', 'ABIERTA')}",
            "score": _fmt_dec(float(c2.get("puntaje_prioridad", 48.43)), 2),
            "prob": _fmt_pct(float(c2.get("prob_incidencia", 0.4307)), 1),
            "stripe": RGB_RED,
            "tag_col": RGB_RED,
            "evidence": "COP $476,9 M (P57)  ·  Recepción 0,0 % vs. Facturación 93,4 %  ·  Descuadre contable",
            "cause": "Facturación adelantada sin entrada física + movimiento neto inconsistente",
            "action": "Acción → Conciliar estado de factura en libro contable y verificar despacho real.",
            "action_col": RGB_EMERALD,
            "y": 3.44,
        },
        {
            "id": "OC00000334",
            "tag": f"{c3.get('nivel_prioridad', 'MEDIA')}  ·  {c3.get('estado_orden', 'CERRADA')} · CALIDAD DATO",
            "score": _fmt_dec(float(c3.get("puntaje_prioridad", 22.48)), 2),
            "prob": _fmt_pct(float(c3.get("prob_incidencia", 0.1103)), 1),
            "stripe": RGB_YELLOW,
            "tag_col": RGB_YELLOW,
            "evidence": "COP $1.727,7 M (P95)  ·  Recepción 100 % · Factura 0 %  ·  fecha_orden '2026-13-05'",
            "cause": "Anomalía estructural capturada por regla híbrida pese a baja probabilidad estadística",
            "action": "Acción → Corregir fecha inválida en ERP (demuestra por qué el híbrido supera al ML puro).",
            "action_col": RGB_SKY,
            "y": 5.30,
        },
    ]

    for idx, d in enumerate(dossiers):
        dy = d["y"]
        dh = 1.66
        _add_rect(slide, 7.08, dy, 5.63, dh, RGB_PANEL_DARK)
        _add_rect(slide, 7.08, dy, 0.08, dh, d["stripe"], name=f"anim|c2|{idx + 2}|wipe|{idx * 80}|{5 + idx}")

        # Cabecera izquierda del expediente
        tf_d_l = _add_textbox(slide, 7.26, dy + 0.08, 3.65, 0.42, name=f"anim|c2|{idx + 5}|fade|{idx * 80}|{8 + idx}")
        p_id = tf_d_l.paragraphs[0]
        for txt, sz, col, bld, fnt in (
            (d["id"], 13.5, RGB_WHITE, True, FONT_DISPLAY),
            (f"   {d['tag']}", 8.5, d["tag_col"], True, FONT_BODY),
        ):
            r = p_id.add_run()
            r.text = txt
            r.font.name = fnt
            r.font.size = Pt(sz)
            r.font.bold = bld
            r.font.color.rgb = col

        # Lectura numérica derecha: Puntaje [0-100] separado de Probabilidad IA
        tf_d_r = _add_textbox(slide, 10.95, dy + 0.07, 1.65, 0.44, name=f"anim|c2|{idx + 8}|fade|{idx * 80}|{11 + idx}")
        _add_para(
            tf_d_r,
            f"Puntaje {d['score']}",
            size=11.0,
            color=RGB_YELLOW if idx < 2 else RGB_WHITE,
            bold=True,
            align=PP_ALIGN.RIGHT,
            space_after=0,
            first=True,
        )
        _add_para(tf_d_r, f"Prob. IA {d['prob']}", size=8.4, color=RGB_MUTED, align=PP_ALIGN.RIGHT)

        # Evidencia y acción
        tf_d_b = _add_textbox(slide, 7.26, dy + 0.52, 5.32, 1.08, name=f"anim|c2|{idx + 11}|ascend|{idx * 80}|{14 + idx}")
        _add_para(tf_d_b, d["cause"], size=9.2, color=RGB_WHITE, bold=True, space_after=2, first=True)
        _add_para(tf_d_b, d["evidence"], size=8.3, color=RGB_MUTED, space_after=4)
        _add_para(tf_d_b, d["action"], size=8.5, color=d["action_col"], bold=True)

    _set_notes(
        slide,
        "Esta lámina responde qué hace el equipo el lunes antes del cierre. De 27.184 órdenes vigentes, la matriz de 1.000 puntos muestra cómo "
        "apenas el 8,2 % (2.218 órdenes: 337 Críticas y 1.881 Altas) concentra las fallas accionables, mientras el 91,8 % restante es ruido operativo normal. "
        "Expresamos la exposición por moneda ($1,02 billones en COP, 21,2 M USD y 4,8 M EUR) sin inventar una tasa de cambio. "
        "Y los tres expedientes prueban la utilidad real: OC00021826 con 143 % facturado, OC00047048 con 93,4 % facturado y cero recepción, "
        "y OC00000334 de $1,73 mil millones salvada por regla de calidad ante fecha inválida '2026-13-05'.",
    )


def _build_slide_5(prs: Presentation, data: dict[str, Any], fig4_path: Path) -> None:
    """Slide 5: Split Horizontal Editorial (56 % Runway Claro / 44 % Gobierno, Decisiones y Cierre Oscuro)."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide, RGB_FOOT)

    # Lienzo superior claro (exacto #F6F5F0 sobre y = 0..4.15)
    _add_rect(slide, 0.0, 0.0, SLIDE_W, 4.15, RGB_PAPER)

    tf_head = _add_textbox(slide, 0.62, 0.30, 8.65, 0.84, name="anim|auto|1|fade|0|1")
    _add_para(
        tf_head,
        "04  ·  OPERACIÓN FUTURA  ·  MODELO PROPUESTO (PENDIENTE DE DESPLIEGUE)",
        size=9.5,
        color=RGB_GOLD_INK,
        bold=True,
        space_after=2,
        first=True,
    )
    _add_para(
        tf_head,
        "Rutina quincenal hacia producción con gobierno continuo",
        size=24.0,
        color=RGB_DARK,
        bold=True,
        font=FONT_DISPLAY,
        line_spacing=1.08,
    )

    _add_rect(slide, 9.48, 0.36, 0.055, 0.72, RGB_EMERALD_DARK, name="anim|auto|2|wipe|50|2")
    tf_rt = _add_textbox(slide, 9.62, 0.34, 3.12, 0.78, name="anim|auto|2|fade|70|3")
    _add_para(tf_rt, "Ejecución recurrente ≈ 9,0 s", size=14.0, color=RGB_EMERALD_DARK, bold=True, font=FONT_DISPLAY, space_after=2, first=True)
    _add_para(
        tf_rt,
        f"con --skip-audit  (completo {_fmt_dec(data['bench']['metadata']['total_elapsed_seconds'], 1)} s)",
        size=9.0,
        color=RGB_SLATE,
    )

    # Línea de tiempo operativa dominante
    _add_picture(slide, fig4_path, 0.55, 1.20, 12.23, 2.85, name="anim|c1|1|fade|0|4")

    # Mitad inferior oscura (#0B111A): 3 columnas abiertas de Gobierno + Decisiones + Alcance
    _add_rect(slide, 4.52, 4.35, 0.012, 1.98, RGB_RULE_DARK)
    _add_rect(slide, 8.66, 4.35, 0.012, 1.98, RGB_RULE_DARK)

    cols = [
        (
            0.62,
            3.72,
            "GOBIERNO DE IA Y LIMITACIONES HONESTAS",
            RGB_EMERALD,
            [
                "• 15 pruebas pytest automatizadas y esquema 0 % fuga.",
                "• Modelo explicable L2 (22 variables auditables).",
                "• Aún propuesto (sin despliegue activo en ERP).",
                "• Registro tardío (AUC 0,692) y ausencia de TRM entre monedas requieren mejora futura.",
            ],
        ),
        (
            4.72,
            3.76,
            "4 DECISIONES PENDIENTES CON EL NEGOCIO",
            RGB_YELLOW,
            [
                "1. Fijar cupo operativo en producción (8,2 % actual vs. capacidad semanal del equipo).",
                "2. Definir SLA para 337 órdenes críticas y dueño de 1.200 facturas sin OC.",
                "3. Aprobar TRM corporativa oficial para consolidador multi-moneda.",
                "4. Asignar responsable de capturar etiquetas reales en el ERP.",
            ],
        ),
        (
            8.86,
            3.85,
            "DISPONIBILIDAD Y ENTREGA INMEDIATA",
            RGB_SKY,
            [
                "• Código modular reproducible en Python + DuckDB sin infraestructura costosa.",
                "• Salidas listas: CSV priorizado, auxiliares sin OC y reportes JSON auditados.",
                "• Listo para piloto controlado desde el próximo cierre.",
            ],
        ),
    ]

    for idx, (cx, cw, ctitle, ccol, bullets) in enumerate(cols):
        tf_c = _add_textbox(slide, cx, 4.34, cw, 2.02, name=f"anim|c2|{idx + 1}|ascend|{idx * 80}|{5 + idx}")
        _add_para(tf_c, ctitle, size=9.2, color=ccol, bold=True, space_after=5, first=True)
        for bullet in bullets:
            _add_para(tf_c, bullet, size=8.7, color=RGB_MUTED, space_after=3, line_spacing=1.16)

    # Franja final con declaración estratégica memorable
    _add_rect(slide, 0.62, 6.46, 12.09, 0.015, RGB_RULE_DARK)
    tf_close = _add_textbox(slide, 0.62, 6.56, 9.80, 0.56, name="anim|c2|4|fade|180|8")
    _add_para(
        tf_close,
        "«Centinela no reemplaza el criterio del auditor: elimina el ruido del 92 % restante para que cada hora proteja el cierre.»",
        size=12.5,
        color=RGB_YELLOW,
        bold=True,
        first=True,
    )
    tf_tag = _add_textbox(slide, 10.50, 6.62, 2.21, 0.42, name="anim|c2|5|fade|220|9")
    _add_para(
        tf_tag,
        "OPERACIÓN CENTINELA  ·  2026",
        size=9.0,
        color=RGB_DIM,
        bold=True,
        align=PP_ALIGN.RIGHT,
        first=True,
    )

    _set_notes(
        slide,
        "Para cerrar, Operación Centinela es hoy una solución propuesta lista para piloto, aún no productiva. Su ciclo de cinco hitos —D-5 corte automático en "
        "~9 segundos con --skip-audit, D-2 gestión de prioridades, cierre con validación 0,0, captura de feedback real y monitoreo de drift— evita que el modelo "
        "se degrade en el tiempo. Dejamos transparentadas sus limitaciones actuales (registro tardío con AUC 0,692 y ausencia de TRM entre monedas) y cuatro decisiones "
        "puntuales que corresponden a los dueños de Compras y Contabilidad antes del despliegue.",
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

    print("=== OPERACIÓN CENTINELA — PRESENTACIÓN EJECUTIVA RECONSTRUIDA ===")
    for key, val in artifacts.items():
        print(f"  {key:9s}: {val}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
