"""Generación de gráficos ejecutivos (350 DPI + GIFs animados) y presentación ejecutiva (Paso 6).

Construye 4 figuras en modo oscuro con doble salida —PNG estático a 350 DPI (PDF) y GIF animado
*cubic ease-out* de reproducción única— e integra una presentación 16:9 de comité directivo
con paleta carbón oscuro y azul noche, acento Bancolombia amarillo, verde esmeralda para
resultados positivos y rojo exclusivo para alertas y riesgos críticos.
"""

from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Callable

import matplotlib
matplotlib.use("Agg")
import matplotlib.patches as mpatches
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import numpy as np
import pandas as pd
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Inches, Pt

from src.config import DOCS_DIR, OUTPUTS_DIR, PROJECT_ROOT

# Paleta ejecutiva "Centro de Operaciones de Riesgo" (Bancolombia)
BG_CARBON = RGBColor(0x0E, 0x13, 0x1B)
BG_NAVY_DEEP = RGBColor(0x0B, 0x11, 0x1A)
BG_NAVY = RGBColor(0x13, 0x1E, 0x2E)
BG_SURFACE = RGBColor(0x19, 0x26, 0x3A)
HAIRLINE = RGBColor(0x23, 0x33, 0x4A)

YELLOW = RGBColor(0xFD, 0xDA, 0x24)
EMERALD = RGBColor(0x00, 0xD1, 0x8F)
ALERT_RED = RGBColor(0xFF, 0x4D, 0x5E)

TEXT_WHITE = RGBColor(0xF8, 0xFA, 0xFC)
TEXT_LIGHT = RGBColor(0xCB, 0xD5, 0xE1)
TEXT_MUTED = RGBColor(0x94, 0xA3, 0xB8)

TINT_EMERALD = RGBColor(0x0F, 0x2A, 0x28)
TINT_RED = RGBColor(0x2B, 0x16, 0x20)
TINT_YELLOW = RGBColor(0x2A, 0x25, 0x15)
TINT_CONCLUSION = RGBColor(0x14, 0x24, 0x38)

HEX_CARBON = "#0E131B"
HEX_NAVY = "#131E2E"
HEX_SURFACE = "#19263A"
HEX_TRACK = "#223044"
HEX_GRID = "#24354C"
HEX_SPINE = "#334763"
HEX_YELLOW = "#FDDA24"
HEX_EMERALD = "#00D18F"
HEX_RED = "#FF4D5E"
HEX_TEXT = "#F8FAFC"
HEX_TEXT_LIGHT = "#CBD5E1"
HEX_MUTED = "#94A3B8"
HEX_BAR_GRAY_1 = "#475569"
HEX_BAR_GRAY_2 = "#64748B"
HEX_BAR_GRAY_3 = "#94A3B8"


class _SeqCounter:
    """Generador determinístico de secuencia por diapositiva para tags de animación."""

    def __init__(self) -> None:
        self._n = 0

    def tag(self, group: str, step: int, effect: str, delay_ms: int = 0) -> str:
        """Retorna un identificador único `anim|<grupo>|<paso>|<efecto>|<delay_ms>|<seq>`."""
        self._n += 1
        return f"anim|{group}|{step:02d}|{effect}|{delay_ms}|{self._n:03d}"


def _disable_shadow(shape: Any) -> Any:
    """Elimina por completo las sombras heredadas de tema en PowerPoint."""
    shape.shadow.inherit = False
    el = shape._element
    style = el.find(qn("p:style"))
    if style is not None:
        eff_ref = style.find(qn("a:effectRef"))
        if eff_ref is not None:
            eff_ref.set("idx", "0")
    sp_pr = el.spPr
    for old_eff in sp_pr.findall(qn("a:effectLst")):
        sp_pr.remove(old_eff)
    sp_pr.append(parse_xml(f"<a:effectLst {nsdecls('a')}/>"))
    return shape


def _corner_radius(width: float, height: float, target_in: float = 0.14) -> float:
    """Convierte un radio físico en pulgadas a ajuste proporcional uniforme para tarjetería Bento."""
    return min(0.5, target_in / max(min(width, height), 0.1))


def _apply_soft_shadow(
    shape: Any,
    blur_pt: float = 14.0,
    dist_pt: float = 3.0,
    alpha_pct: float = 8.0,
) -> Any:
    """Aplica elevación difusa estilo Figma en OpenXML sin sombras duras de Office."""
    _disable_shadow(shape)
    sp_pr = shape._element.spPr
    for old_eff in sp_pr.findall(qn("a:effectLst")):
        sp_pr.remove(old_eff)
    blur_emu = int(round(blur_pt * 12700))
    dist_emu = int(round(dist_pt * 12700))
    alpha_val = int(round(alpha_pct * 1000))
    sp_pr.append(
        parse_xml(
            f'<a:effectLst {nsdecls("a")}>'
            f'  <a:outerShdw blurRad="{blur_emu}" dist="{dist_emu}" dir="5400000" algn="ctr" rotWithShape="0">'
            f'    <a:srgbClr val="1C1A18"><a:alpha val="{alpha_val}"/></a:srgbClr>'
            f"  </a:outerShdw>"
            f"</a:effectLst>"
        )
    )
    return shape


def _set_linear_gradient(
    shape: Any,
    start_rgb: RGBColor,
    end_rgb: RGBColor,
    angle_deg: float = 135.0,
) -> Any:
    """Configura un relleno degradado lineal sutil usando la API nativa de python-pptx."""
    fill = shape.fill
    fill.gradient()
    fill.gradient_angle = angle_deg
    fill.gradient_stops[0].position = 0.0
    fill.gradient_stops[0].color.rgb = start_rgb
    fill.gradient_stops[1].position = 1.0
    fill.gradient_stops[1].color.rgb = end_rgb
    return shape


def _set_slide_bg(slide: Any, color: RGBColor) -> None:
    """Fija el color sólido del fondo de diapositiva sin bordes blancos."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def _set_notes(slide: Any, text: str) -> None:
    """Escribe las notas de orador en la vista de moderador para la defensa de 5 minutos."""
    slide.notes_slide.notes_text_frame.text = text.strip()


def _tag_shape(shape: Any, name: str | None) -> Any:
    """Asigna el nombre semántico a una forma o imagen cuando está definido."""
    if name:
        shape.name = name
    return shape


def _add_rect(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_color: RGBColor,
    border_color: RGBColor | None = None,
    border_pt: float = 0.75,
    rounded: bool = False,
    radius: float = 0.06,
    name: str | None = None,
) -> Any:
    """Crea un rectángulo o cápsula limpia sin sombra heredada de Office."""
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(width), Inches(height))
    if rounded and len(shp.adjustments) > 0:
        shp.adjustments[0] = radius
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill_color
    if border_color is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = border_color
        shp.line.width = Pt(border_pt)
    return _tag_shape(_disable_shadow(shp), name)


def _add_card(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_color: RGBColor = BG_NAVY,
    border_color: RGBColor | None = None,
    border_pt: float = 0.6,
    corner_in: float = 0.14,
    shadow: bool = True,
    gradient_end: RGBColor | None = None,
    gradient_angle: float = 135.0,
    name: str | None = None,
) -> Any:
    """Primitiva única para superficies Bento redondeadas con elevación suave opcional."""
    radius = _corner_radius(width, height, target_in=corner_in)
    shp = _add_rect(
        slide,
        left,
        top,
        width,
        height,
        fill_color,
        border_color=border_color,
        border_pt=border_pt,
        rounded=True,
        radius=radius,
        name=name,
    )
    if gradient_end is not None:
        _set_linear_gradient(shp, fill_color, gradient_end, angle_deg=gradient_angle)
    if shadow:
        _apply_soft_shadow(shp, blur_pt=16.0, dist_pt=4.0, alpha_pct=28.0)
    return shp


def _add_textbox(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str = "",
    font_name: str = "Segoe UI",
    font_size: float = 11,
    color: RGBColor = TEXT_LIGHT,
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    letter_spacing_pt: float = 0.0,
    name: str | None = None,
) -> Any:
    """Agrega caja de texto limpia con ajuste automático y tracking opcional."""
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.name = font_name
    r.font.size = Pt(font_size)
    r.font.bold = bold
    r.font.color.rgb = color
    if letter_spacing_pt > 0:
        r._r.get_or_add_rPr().set("spc", str(int(round(letter_spacing_pt * 100))))
    return _tag_shape(tb, name)


def _add_rich_textbox(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    runs: list[tuple[str, str, float, RGBColor, bool]],
    align: PP_ALIGN = PP_ALIGN.LEFT,
    letter_spacing_pt: float = 0.0,
    name: str | None = None,
) -> Any:
    """Agrega caja de texto con múltiples estilos para titulares bicolores y jerarquía tipográfica."""
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = align
    for txt, fname, fsize, col, is_bold in runs:
        r = p.add_run()
        r.text = txt
        r.font.name = fname
        r.font.size = Pt(fsize)
        r.font.color.rgb = col
        r.font.bold = is_bold
        if letter_spacing_pt > 0:
            r._r.get_or_add_rPr().set("spc", str(int(round(letter_spacing_pt * 100))))
    return _tag_shape(tb, name)


def _load_inputs(docs_dir: Path, outputs_dir: Path) -> dict[str, Any]:
    """Carga los JSON verificados en `docs/` y las salidas en `outputs/`."""
    return {
        "audit": json.loads((docs_dir / "audit_summary.json").read_text(encoding="utf-8")),
        "recon": json.loads((docs_dir / "reconciliation_report.json").read_text(encoding="utf-8")),
        "eval": json.loads((docs_dir / "model_evaluation.json").read_text(encoding="utf-8")),
        "bench": json.loads((docs_dir / "pipeline_benchmark.json").read_text(encoding="utf-8")),
        "res": pd.read_csv(outputs_dir / "resultado_priorizacion.csv"),
        "orp": pd.read_csv(outputs_dir / "facturas_sin_orden.csv"),
    }


def _ease_out_cubic(t: float) -> float:
    """Curva de aceleración cúbica con desaceleración suave al final."""
    t_c = max(0.0, min(1.0, float(t)))
    return 1.0 - (1.0 - t_c) ** 3


def _staggered_progress(global_t: float, idx: int, total: int, span: float = 0.62) -> float:
    """Calcula el progreso escalonado [0, 1] para barras en cascada."""
    start = (1.0 - span) * (idx / max(total - 1, 1))
    local = (global_t - start) / span
    return _ease_out_cubic(local)


def _figure_to_rgb_image(fig: matplotlib.figure.Figure) -> Image.Image:
    """Captura el lienzo de Matplotlib como imagen PIL RGB de dimensiones fijas."""
    fig.canvas.draw()
    rgba = np.asarray(fig.canvas.buffer_rgba())
    return Image.fromarray(rgba, mode="RGBA").convert("RGB")


def _fmt_es(val: float, decimals: int = 0) -> str:
    """Formatea números con separador de miles '.' y decimal ',' para presentación ejecutiva."""
    return f"{val:,.{decimals}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _save_single_play_gif(
    frames: list[Image.Image],
    out_path: Path,
    frame_ms: int = 40,
    preview_first_ms: int = 20,
    final_hold_ms: int = 120,
) -> None:
    """Guarda un GIF de reproducción única (sin NETSCAPE2.0) con vista previa completa en Frame 0."""
    # Frame 0 muestra la gráfica completa en Vista Normal/miniaturas y dura 20 ms bajo el Fade inicial.
    ordered = [frames[-1]] + frames
    durations = [preview_first_ms] + [frame_ms] * (len(frames) - 1) + [final_hold_ms]
    # MEDIANCUT preserva exacto el color de fondo dominante (#0E131B / #131E2E) sin halos ni costuras.
    q_frames = [
        img.quantize(colors=256, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.NONE)
        for img in ordered
    ]
    out_path.parent.mkdir(parents=True, exist_ok=True)
    # Se omite `loop` a propósito para evitar bucles infinitos y detenerse en el fotograma final.
    q_frames[0].save(
        out_path,
        format="GIF",
        save_all=True,
        append_images=q_frames[1:],
        duration=durations,
        optimize=True,
        disposal=2,
    )


def _export_chart_assets(
    draw_fn: Callable[[matplotlib.figure.Figure, float], None],
    figsize: tuple[float, float],
    facecolor: str,
    png_path: Path,
    gif_path: Path | None = None,
    n_frames: int = 42,
    png_dpi: int = 350,
    gif_dpi: int = 160,
    frame_ms: int = 40,
) -> None:
    """Renderiza el PNG estático de alta resolución y, si se solicita, su GIF animado."""
    png_path.parent.mkdir(parents=True, exist_ok=True)
    fig_png = plt.figure(figsize=figsize, dpi=png_dpi, facecolor=facecolor)
    draw_fn(fig_png, 1.0)
    fig_png.savefig(png_path, dpi=png_dpi, facecolor=facecolor)
    plt.close(fig_png)

    if gif_path is not None:
        fig_anim = plt.figure(figsize=figsize, dpi=gif_dpi, facecolor=facecolor)
        frames: list[Image.Image] = []
        for t in np.linspace(0.0, 1.0, n_frames):
            fig_anim.clear()
            fig_anim.patch.set_facecolor(facecolor)
            draw_fn(fig_anim, float(t))
            frames.append(_figure_to_rgb_image(fig_anim))
        plt.close(fig_anim)
        _save_single_play_gif(frames, gif_path, frame_ms=frame_ms)


def _generate_fig0_cover_ring(
    res_df: pd.DataFrame,
    eval_rep: dict[str, Any],
    png_path: Path,
    gif_path: Path | None = None,
) -> None:
    """Gráfico 0 (Portada): Anillos radiales en modo oscuro sobre fondo #0E131B."""
    total = len(res_df)
    n_crit = int((res_df["nivel_prioridad"] == "CRITICA").sum())
    n_alta = int((res_df["nivel_prioridad"] == "ALTA").sum())
    n_focus = n_crit + n_alta
    pct_focus = n_focus / total * 100.0
    pct_crit = n_crit / total * 100.0
    pct_alta = n_alta / total * 100.0
    alta_rec = eval_rep["oot_validation"]["models_comparison"]["hibrido_final"]["alta_severity_recall_at_10pct"] * 100.0

    def _draw(fig: matplotlib.figure.Figure, progress: float) -> None:
        ax = fig.add_subplot(111)
        fig.subplots_adjust(left=0.0, right=1.0, top=1.0, bottom=0.0)
        ax.set_facecolor(HEX_CARBON)

        # Geometría concéntrica integrada dentro de la figura para evitar halos en GIF
        ax.add_patch(mpatches.Circle((0, 0), 1.16, facecolor="#131D2B", edgecolor="#23334A", linewidth=0.9))
        ax.add_patch(mpatches.Circle((0, 0), 1.01, facecolor="#172334", edgecolor="none"))
        ax.add_patch(mpatches.Circle((0, 0), 0.56, facecolor="none", edgecolor="#273952", linewidth=0.8))

        ax.add_patch(mpatches.Wedge((0, 0), 0.90, 0, 360, width=0.10, facecolor=HEX_TRACK, edgecolor="none"))
        ax.add_patch(mpatches.Wedge((0, 0), 0.73, 0, 360, width=0.13, facecolor=HEX_TRACK, edgecolor="none"))

        e = _ease_out_cubic(progress)
        if e > 0.005:
            theta_em = 360.0 * (alta_rec / 100.0) * e
            ax.add_patch(mpatches.Wedge((0, 0), 0.90, 90.0 - theta_em, 90.0, width=0.10, facecolor=HEX_EMERALD, edgecolor="none"))

            ang_crit = 360.0 * (pct_crit / 100.0) * e
            ang_alta = 360.0 * (pct_alta / 100.0) * e
            ax.add_patch(mpatches.Wedge((0, 0), 0.73, 90.0 - ang_crit, 90.0, width=0.13, facecolor=HEX_RED, edgecolor="none"))
            ax.add_patch(mpatches.Wedge((0, 0), 0.73, 90.0 - ang_crit - ang_alta, 90.0 - ang_crit, width=0.13, facecolor=HEX_YELLOW, edgecolor="none"))

        ax.text(0, 0.14, f"{_fmt_es(pct_focus * e, 1)} %", ha="center", va="center", fontsize=34, fontweight="bold", color=HEX_YELLOW, fontname="Bahnschrift")
        ax.text(0, -0.09, f"{_fmt_es(round(n_focus * e), 0)} órdenes", ha="center", va="center", fontsize=12.5, fontweight="bold", color=HEX_TEXT, fontname="Segoe UI")
        ax.text(0, -0.25, "foco del cierre\nCRÍTICA + ALTA", ha="center", va="center", fontsize=9.2, color=HEX_MUTED, fontname="Segoe UI")

        leg_alpha = max(0.0, min(1.0, (progress - 0.60) / 0.35))
        legend_items = [
            (HEX_EMERALD, f"{alta_rec:.0f} % Sev. Alta (OOT Top 10 %)"),
            (HEX_YELLOW, f"{_fmt_es(n_alta, 0)} Alta"),
            (HEX_RED, f"{_fmt_es(n_crit, 0)} Crítica"),
        ]
        xs = [-1.14, 0.24, 1.14]
        for (col, lbl), xpos in zip(legend_items, xs):
            ha_align = "left" if xpos < -0.5 else ("center" if xpos < 0.5 else "right")
            ax.text(xpos, -1.24, f"● {lbl}", ha=ha_align, va="center", fontsize=8.4, fontweight="bold", color=col, fontname="Segoe UI", alpha=leg_alpha)

        ax.set_xlim(-1.26, 1.26)
        ax.set_ylim(-1.32, 1.20)
        ax.set_aspect("equal")
        ax.axis("off")

    _export_chart_assets(_draw, (4.6, 4.6), HEX_CARBON, png_path, gif_path=gif_path, n_frames=42, frame_ms=40)


def _generate_fig1_oot_comparison(
    eval_rep: dict[str, Any],
    png_path: Path,
    gif_path: Path | None = None,
) -> None:
    """Gráfico 1: Comparación OOT en modo oscuro (ROC-AUC y Captura Sev. Alta @10 %)."""
    cmp_data = eval_rep["oot_validation"]["models_comparison"]
    order_keys = [
        ("baseline_riesgo_maestro", "Baseline\n(riesgo maestro)"),
        ("reglas_negocio", "Reglas puras\nde negocio"),
        ("logreg_binaria_l2", "LogReg\nBinaria L2"),
        ("logreg_multinomial_4clases", "LogReg\nMultinomial"),
        ("hibrido_final", "Híbrido Final\n(Elegido)"),
    ]
    labels = [lbl for _, lbl in order_keys]
    aucs = [cmp_data[k]["roc_auc"] for k, _ in order_keys]
    alta_r = [cmp_data[k]["alta_severity_recall_at_10pct"] * 100.0 for k, _ in order_keys]
    prec_10 = cmp_data["hibrido_final"]["precision_at_10pct"] * 100.0
    lift_10 = cmp_data["hibrido_final"]["lift_at_10pct"]
    colors = [HEX_RED, HEX_BAR_GRAY_1, HEX_BAR_GRAY_2, HEX_BAR_GRAY_3, HEX_EMERALD]
    y_pos = np.arange(len(labels))

    def _draw(fig: matplotlib.figure.Figure, progress: float) -> None:
        ax1 = fig.add_subplot(1, 2, 1)
        ax2 = fig.add_subplot(1, 2, 2, sharey=ax1)
        fig.subplots_adjust(left=0.22, right=0.97, top=0.84, bottom=0.12, wspace=0.18)

        scales = [_staggered_progress(progress, i, len(labels), span=0.62) for i in range(len(labels))]
        aucs_cur = [val * sc for val, sc in zip(aucs, scales)]
        alta_cur = [val * sc for val, sc in zip(alta_r, scales)]

        bars1 = ax1.barh(y_pos, aucs_cur, color=colors, height=0.54)
        ax1.axvline(0.50, color=HEX_RED, linestyle="--", linewidth=1.2)
        ax1.text(0.508, -0.60, "Azar 0,50", fontsize=8.5, fontweight="bold", color=HEX_RED, fontname="Segoe UI")
        ax1.set_xlim(0.0, 0.86)
        ax1.set_ylim(4.55, -0.82)
        ax1.set_title("ROC-AUC OOT (Ago–Sep)", fontsize=11.0, fontweight="bold", color=HEX_TEXT, fontname="Segoe UI", pad=10)
        ax1.set_yticks(y_pos)
        ax1.set_yticklabels(labels, fontsize=9.0, color=HEX_TEXT_LIGHT, fontname="Segoe UI")
        ax1.grid(axis="x", color=HEX_GRID, alpha=0.65, linestyle=":")
        for i, (b, val, sc) in enumerate(zip(bars1, aucs_cur, scales)):
            if sc > 0.04:
                fw = "bold" if i in (0, 4) else "normal"
                col = HEX_EMERALD if i == 4 else (HEX_RED if i == 0 else HEX_TEXT_LIGHT)
                ax1.text(val + 0.015, b.get_y() + b.get_height() / 2, _fmt_es(val, 3), va="center", fontsize=9.2, fontweight=fw, color=col, fontname="Bahnschrift")

        bars2 = ax2.barh(y_pos, alta_cur, color=colors, height=0.54)
        ax2.set_xlim(0.0, 128.0)
        ax2.set_title(
            f"Captura Sev. Alta @Top 10 %\n(Precisión {_fmt_es(prec_10, 1)} % · Lift {_fmt_es(lift_10, 2)}×)",
            fontsize=10.0,
            fontweight="bold",
            color=HEX_TEXT,
            fontname="Segoe UI",
            pad=7,
        )
        ax2.grid(axis="x", color=HEX_GRID, alpha=0.65, linestyle=":")
        for i, (b, val, sc) in enumerate(zip(bars2, alta_cur, scales)):
            if sc > 0.04:
                fw = "bold" if i in (0, 4) else "normal"
                col = HEX_EMERALD if i == 4 else (HEX_RED if i == 0 else HEX_TEXT_LIGHT)
                ax2.text(val + 2.2, b.get_y() + b.get_height() / 2, f"{_fmt_es(val, 1)} %", va="center", fontsize=9.2, fontweight=fw, color=col, fontname="Bahnschrift")

        for ax in (ax1, ax2):
            ax.set_facecolor(HEX_NAVY)
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)
            ax.spines["left"].set_color(HEX_SPINE)
            ax.spines["bottom"].set_color(HEX_SPINE)
            ax.tick_params(colors=HEX_MUTED, labelsize=8.5)
        ax1.tick_params(axis="y", colors=HEX_TEXT_LIGHT, labelsize=9.0)
        ax2.tick_params(axis="y", labelleft=False)

    _export_chart_assets(_draw, (6.2, 4.0), HEX_NAVY, png_path, gif_path=gif_path, n_frames=42, frame_ms=40)


def _generate_fig2_calibration_deciles(
    eval_rep: dict[str, Any],
    png_path: Path,
    gif_path: Path | None = None,
) -> None:
    """Gráfico 2: Calibración OOT en modo oscuro sin traslape de ejes y trazado continuo."""
    cal = pd.DataFrame(eval_rep["oot_validation"]["calibration_deciles_oot"]).sort_values("decil")
    deciles = cal["decil"].to_numpy(dtype=float)
    prob_pct = cal["prob_media"].to_numpy(dtype=float) * 100.0
    real_pct = cal["tasa_incidencia_real"].to_numpy(dtype=float) * 100.0
    sf_vals = cal["sobrefacturacion"].to_numpy(dtype=float)
    d10_sf = int(cal.loc[cal["decil"] == 10, "sobrefacturacion"].iloc[0])
    total_sf = int(sf_vals.sum())
    y2_max = max(float(sf_vals.max()) * 1.24, 10.0)

    def _draw(fig: matplotlib.figure.Figure, progress: float) -> None:
        ax1 = fig.add_subplot(111)
        ax2 = ax1.twinx()
        fig.subplots_adjust(left=0.12, right=0.87, top=0.87, bottom=0.15)

        bar_p = _ease_out_cubic(max(0.0, min(1.0, (progress - 0.52) / 0.38)))
        ax2.bar(
            deciles,
            sf_vals * bar_p,
            color="#5C1D28",
            edgecolor=HEX_RED,
            linewidth=1.2,
            alpha=0.90,
            width=0.58,
            label="Casos Sobrefacturación (der.)",
            zorder=1,
        )
        ax2.set_ylabel("Casos Sobrefacturación", fontsize=9.2, color=HEX_RED, fontweight="bold", fontname="Segoe UI")
        ax2.set_ylim(0, y2_max)
        ax2.tick_params(axis="y", left=False, labelleft=False, right=True, labelright=True, colors=HEX_RED, labelsize=8.5)
        ax2.spines["top"].set_visible(False)
        ax2.spines["left"].set_visible(False)
        ax2.spines["right"].set_color(HEX_SPINE)

        ax1.set_zorder(ax2.get_zorder() + 1)
        ax1.patch.set_visible(False)

        curve_p = _ease_out_cubic(max(0.0, min(1.0, (progress - 0.20) / 0.58)))
        if curve_p > 0.005:
            x_end = 1.0 + 9.0 * curve_p
            mask = deciles <= x_end + 1e-9
            xs_line = deciles[mask].tolist()
            p_line = prob_pct[mask].tolist()
            r_line = real_pct[mask].tolist()
            if x_end < 10.0 and x_end > xs_line[-1] + 1e-6:
                xs_line.append(x_end)
                p_line.append(float(np.interp(x_end, deciles, prob_pct)))
                r_line.append(float(np.interp(x_end, deciles, real_pct)))
            xs_pts = deciles[mask]
            p_pts = prob_pct[mask]
            r_pts = real_pct[mask]
        else:
            xs_line, p_line, r_line = [], [], []
            xs_pts, p_pts, r_pts = [], [], []

        ax1.plot(xs_line, p_line, linewidth=2.4, color=HEX_YELLOW, label="Prob. predicha media (%)")
        ax1.plot(xs_pts, p_pts, linestyle="None", marker="o", markersize=5.5, markeredgecolor=HEX_NAVY, markeredgewidth=1.0, color=HEX_YELLOW)
        ax1.plot(xs_line, r_line, linewidth=2.2, linestyle="--", color=HEX_EMERALD, label="Incidencia real OOT (%)")
        ax1.plot(xs_pts, r_pts, linestyle="None", marker="s", markersize=5.0, markeredgecolor=HEX_NAVY, markeredgewidth=1.0, color=HEX_EMERALD)

        ax1.set_ylabel("Tasa de incidencia (%)", fontsize=9.2, color=HEX_TEXT, fontweight="bold", fontname="Segoe UI")
        ax1.set_xlim(0.4, 10.6)
        ax1.set_ylim(0, 48)
        ax1.tick_params(axis="y", left=True, labelleft=True, right=False, labelright=False, colors=HEX_TEXT_LIGHT, labelsize=8.5)
        ax1.tick_params(axis="x", colors=HEX_TEXT_LIGHT, labelsize=8.8)
        ax1.spines["top"].set_visible(False)
        ax1.spines["right"].set_visible(False)
        ax1.spines["left"].set_color(HEX_SPINE)
        ax1.spines["bottom"].set_color(HEX_SPINE)
        ax1.set_xticks(deciles)
        ax1.set_xlabel("Decil de riesgo predicho (1 = menor, 10 = mayor)", fontsize=9.2, color=HEX_MUTED, fontname="Segoe UI")
        ax1.grid(axis="y", color=HEX_GRID, alpha=0.65, linestyle=":")
        ax1.set_title("Calibración OOT y concentración en Decil 10", fontsize=11.0, fontweight="bold", color=HEX_TEXT, fontname="Segoe UI", pad=9)

        ann_alpha = max(0.0, min(1.0, (progress - 0.80) / 0.18))
        if ann_alpha > 0.01:
            ax2.annotate(
                f"{d10_sf}/{total_sf} (100 %)\nen Decil 10 (Top 10 % OOT)",
                xy=(10, d10_sf * bar_p),
                xytext=(5.2, d10_sf * 0.84),
                arrowprops={"arrowstyle": "->", "color": HEX_TEXT, "lw": 1.2, "alpha": ann_alpha},
                fontsize=8.6,
                fontweight="bold",
                color=HEX_TEXT,
                fontname="Segoe UI",
                alpha=ann_alpha,
                bbox={"boxstyle": "round,pad=0.35", "facecolor": HEX_SURFACE, "edgecolor": HEX_RED, "lw": 1.1, "alpha": ann_alpha},
            )

        lines1, labels1 = ax1.get_legend_handles_labels()
        lines2, labels2 = ax2.get_legend_handles_labels()
        leg = ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", fontsize=8.3, frameon=False)
        for txt in leg.get_texts():
            txt.set_color(HEX_TEXT_LIGHT)

    _export_chart_assets(_draw, (6.2, 4.0), HEX_NAVY, png_path, gif_path=gif_path, n_frames=50, frame_ms=40)


def _generate_fig3_cierre_priorizacion(
    res_df: pd.DataFrame,
    png_path: Path,
    gif_path: Path | None = None,
) -> None:
    """Gráfico 3: Priorización del cierre y causas críticas optimizado para proyección."""
    tiers = ["CRITICA", "ALTA", "MEDIA", "BAJA"]
    tier_labels = ["CRÍTICA", "ALTA", "MEDIA", "BAJA"]
    tier_counts = [int((res_df["nivel_prioridad"] == t).sum()) for t in tiers]
    tier_colors = [HEX_RED, HEX_YELLOW, HEX_BAR_GRAY_2, "#334155"]
    total = len(res_df)
    max_cnt = max(tier_counts)

    ca = res_df[res_df["nivel_prioridad"].isin(["CRITICA", "ALTA"])]
    reason_meta = {
        "RECEPCION_INCOMPLETA": ("Recepción incompleta", HEX_BAR_GRAY_3),
        "SOBREFACTURACION": ("Sobrefacturación", HEX_RED),
        "SOBREFACTURACION_Y_RECEPCION_INCOMPLETA": ("Sobrefact. + Rec. inc.", HEX_RED),
        "FACTURADO_SIN_RECEPCION": ("Facturado sin recepción", HEX_YELLOW),
        "DESCUADRE_CONTABLE": ("Descuadre contable", HEX_RED),
        "ANOMALIA_CALIDAD_DATO": ("Calidad de dato", HEX_BAR_GRAY_1),
    }
    rc = ca["razon_principal"].value_counts()
    r_labels = [reason_meta.get(str(k), (str(k), HEX_BAR_GRAY_3))[0] for k in rc.index]
    r_colors = [reason_meta.get(str(k), (str(k), HEX_BAR_GRAY_3))[1] for k in rc.index]
    r_vals = [int(v) for v in rc.values]
    y_pos = np.arange(len(r_labels))

    def _draw(fig: matplotlib.figure.Figure, progress: float) -> None:
        ax1 = fig.add_subplot(1, 2, 1)
        ax2 = fig.add_subplot(1, 2, 2)
        fig.subplots_adjust(left=0.07, right=0.98, top=0.85, bottom=0.14, wspace=0.52)

        ax1.axvspan(-0.42, 1.42, color="#252418", alpha=0.85, zorder=0)
        tier_scales = [_staggered_progress(progress, i, len(tiers), span=0.65) for i in range(len(tiers))]
        counts_cur = [cnt * sc for cnt, sc in zip(tier_counts, tier_scales)]
        bars1 = ax1.bar(tier_labels, counts_cur, color=tier_colors, width=0.52, zorder=2)
        ax1.set_xlim(-0.55, 3.55)
        ax1.set_ylim(0, max_cnt * 1.24)
        box_alpha = max(0.0, min(1.0, (progress - 0.62) / 0.30))
        if box_alpha > 0.01:
            ax1.text(
                0.5,
                max_cnt * 0.66,
                f"Foco prioritario:\n{_fmt_es(len(ca), 0)} ({_fmt_es(len(ca)/total*100, 1)} %)",
                ha="center",
                va="center",
                fontsize=8.8,
                fontweight="bold",
                color=HEX_YELLOW,
                fontname="Segoe UI",
                alpha=box_alpha,
                bbox={"boxstyle": "round,pad=0.35", "facecolor": HEX_SURFACE, "edgecolor": HEX_YELLOW, "lw": 1.0, "alpha": box_alpha},
            )
        ax1.set_title(f"Niveles en cierre (n = {_fmt_es(total, 0)})", fontsize=10.8, fontweight="bold", color=HEX_TEXT, fontname="Segoe UI", pad=9)
        ax1.set_ylabel("Órdenes", fontsize=9.0, color=HEX_MUTED, fontname="Segoe UI")
        ax1.yaxis.set_major_locator(mticker.MultipleLocator(5000))
        ax1.yaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"{int(x / 1000)}k" if x >= 1000 else "0"))
        ax1.grid(axis="y", color=HEX_GRID, alpha=0.65, linestyle=":", zorder=1)
        for i, (b, cnt, cur, sc) in enumerate(zip(bars1, tier_counts, counts_cur, tier_scales)):
            if sc > 0.05:
                pct_cur = (cnt / total * 100.0) * sc
                txt_col = HEX_RED if i == 0 else (HEX_YELLOW if i == 1 else HEX_TEXT_LIGHT)
                ax1.text(
                    b.get_x() + b.get_width() / 2,
                    cur + max_cnt * 0.02,
                    f"{_fmt_es(round(cur), 0)}\n({_fmt_es(pct_cur, 1)} %)",
                    ha="center",
                    va="bottom",
                    fontsize=8.5,
                    fontweight="bold",
                    color=txt_col,
                    fontname="Bahnschrift",
                )

        r_scales = [_staggered_progress(progress, j, len(r_vals), span=0.62) for j in range(len(r_vals))]
        r_cur = [v * sc for v, sc in zip(r_vals, r_scales)]
        bars2 = ax2.barh(y_pos, r_cur, color=r_colors, height=0.58)
        ax2.set_yticks(y_pos)
        ax2.set_yticklabels(r_labels, fontsize=9.0, color=HEX_TEXT_LIGHT, fontname="Segoe UI")
        ax2.invert_yaxis()
        ax2.set_xlim(0, max(r_vals) * 1.34)
        ax2.set_title(f"Causas del foco Crítica + Alta (n = {_fmt_es(len(ca), 0)})", fontsize=10.8, fontweight="bold", color=HEX_TEXT, fontname="Segoe UI", pad=9)
        ax2.grid(axis="x", color=HEX_GRID, alpha=0.65, linestyle=":")
        for b, v, cur, sc, r_c in zip(bars2, r_vals, r_cur, r_scales, r_colors):
            if sc > 0.05:
                pct_r = (v / len(ca) * 100.0) * sc
                ax2.text(
                    cur + max(r_vals) * 0.02,
                    b.get_y() + b.get_height() / 2,
                    f"{_fmt_es(round(cur), 0)} ({_fmt_es(pct_r, 1)} %)",
                    va="center",
                    fontsize=8.5,
                    fontweight="bold",
                    color=HEX_TEXT if r_c != HEX_RED else HEX_RED,
                    fontname="Bahnschrift",
                )

        for ax in (ax1, ax2):
            ax.set_facecolor(HEX_NAVY)
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)
            ax.spines["left"].set_color(HEX_SPINE)
            ax.spines["bottom"].set_color(HEX_SPINE)
            ax.tick_params(colors=HEX_MUTED, labelsize=8.5)
        ax1.tick_params(axis="x", colors=HEX_TEXT_LIGHT, labelsize=9.0)
        ax2.tick_params(axis="y", colors=HEX_TEXT_LIGHT, labelsize=9.0)

    _export_chart_assets(_draw, (9.2, 3.25), HEX_NAVY, png_path, gif_path=gif_path, n_frames=45, frame_ms=40)


def _add_editorial_header(
    slide: Any,
    kicker: str,
    title_runs: list[tuple[str, str, float, RGBColor, bool]],
) -> None:
    """Agrega encabezado minimalista en modo oscuro con acento Bancolombia y titular bicolor."""
    _add_rect(slide, 0.0, 0.0, 13.333, 0.045, YELLOW)
    _add_textbox(
        slide,
        0.52,
        0.21,
        12.29,
        0.24,
        text=kicker,
        font_name="Bahnschrift",
        font_size=9.5,
        color=YELLOW,
        bold=True,
        letter_spacing_pt=1.4,
    )
    _add_rich_textbox(slide, 0.52, 0.46, 12.29, 0.52, title_runs)
    _add_rect(slide, 0.52, 1.03, 12.29, 0.012, HAIRLINE)


def _add_footer(slide: Any, slide_num: int) -> None:
    """Agrega pie de página discreto consistente en modo oscuro."""
    _add_textbox(
        slide,
        0.52,
        7.14,
        9.80,
        0.22,
        text="Operación Centinela  ·  Inteligencia de Riesgos para Cierre Mensual  ·  Santiago Jaramillo",
        font_size=8.6,
        color=TEXT_MUTED,
    )
    _add_textbox(
        slide,
        11.40,
        7.14,
        1.41,
        0.22,
        text=f"{slide_num} / 5",
        font_name="Bahnschrift",
        font_size=9.5,
        color=YELLOW,
        bold=True,
        align=PP_ALIGN.RIGHT,
    )


def _extract_metric(text: str, pattern: str, default: str = "N/D") -> str:
    """Extrae un porcentaje o indicador de una cadena de explicación sin fallar."""
    m = re.search(pattern, text)
    if not m:
        return default
    return m.group(1).replace(".", ",")


def _format_compact_money_es(val: float, moneda: str) -> str:
    """Formatea montos monetarios en millones en notación española limpia."""
    if abs(val) >= 1_000_000:
        return f"${_fmt_es(val / 1_000_000, 1)} M {moneda}"
    return f"${_fmt_es(val, 0)} {moneda}"


def _build_slide_1(prs: Presentation, data: dict[str, Any], fig0_path: Path) -> None:
    """Diapositiva 1: Portada de comité directivo — El problema y la promesa."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_slide_bg(slide, BG_CARBON)
    seq = _SeqCounter()

    # Plano arquitectónico azul noche profundo a la izquierda; el anillo derecho conserva #0E131B exacto
    _add_rect(slide, 0.09, 0.0, 7.62, 7.5, BG_NAVY_DEEP)
    _add_rect(slide, 0.0, 0.0, 0.09, 7.5, YELLOW)

    _add_textbox(
        slide,
        0.62,
        0.60,
        6.80,
        0.24,
        text="OPERACIÓN CENTINELA  ·  INTELIGENCIA DE RIESGO PARA CIERRE MENSUAL",
        font_name="Bahnschrift",
        font_size=9.5,
        color=YELLOW,
        bold=True,
        letter_spacing_pt=1.3,
    )
    _add_rect(slide, 0.62, 0.96, 0.90, 0.04, YELLOW)

    _add_rich_textbox(
        slide,
        0.62,
        1.16,
        6.85,
        1.55,
        runs=[
            ("Menos auditoría a ciegas.\n", "Segoe UI", 36, TEXT_WHITE, True),
            ("Más riesgo detectado.", "Segoe UI", 36, YELLOW, True),
        ],
    )
    _add_textbox(
        slide,
        0.62,
        2.82,
        6.75,
        0.95,
        text="Identificamos y explicamos qué operaciones de compra revisar primero antes del cierre mensual para proteger la integridad contable.",
        font_size=14.0,
        color=TEXT_LIGHT,
    )
    _add_rect(slide, 0.62, 3.96, 5.80, 0.012, HAIRLINE)
    _add_textbox(
        slide,
        0.62,
        4.10,
        6.75,
        0.28,
        text="Santiago Jaramillo  ·  Evaluación Talento B Bancolombia 2027-1  ·  Propuesta analítica",
        font_size=10.0,
        color=TEXT_MUTED,
    )

    pic = slide.shapes.add_picture(str(fig0_path), Inches(8.10), Inches(0.20), width=Inches(4.72))
    _tag_shape(pic, seq.tag("auto", 1, "fade", 50))

    res = data["res"]
    ev = data["eval"]
    cmp_h = ev["oot_validation"]["models_comparison"]["hibrido_final"]
    ca_cnt = int(res["nivel_prioridad"].isin(["CRITICA", "ALTA"]).sum())
    n_crit = int((res["nivel_prioridad"] == "CRITICA").sum())
    alta_r = cmp_h["alta_severity_recall_at_10pct"] * 100.0
    prec_10 = cmp_h["precision_at_10pct"] * 100.0

    # Franja inferior unificada sin 4 cajas repetidas (separada por divisores verticales)
    _add_card(
        slide,
        0.62,
        5.26,
        12.19,
        1.58,
        fill_color=BG_NAVY,
        border_color=HAIRLINE,
        border_pt=0.65,
        corner_in=0.14,
        shadow=True,
        name=seq.tag("auto", 2, "ascend", 140),
    )

    kpis = [
        ("1,32 M", "Registros integrados", "150.000 órdenes · 10 fuentes", YELLOW),
        (f"{alta_r:.0f} %", "Captura severa @Top 10 %", f"Validación OOT · {_fmt_es(prec_10, 1)} % precisión", EMERALD),
        (_fmt_es(ca_cnt, 0), "Órdenes Crítica + Alta", f"{_fmt_es(ca_cnt/len(res)*100, 1)} % del cierre · {n_crit} Críticas", ALERT_RED),
        ("0,0", "Diferencia contable exacta", "8/8 controles DECIMAL(38,4)", EMERALD),
    ]
    col_w = 12.19 / 4.0
    for idx, (val, lbl, det, accent) in enumerate(kpis):
        cx = 0.62 + idx * col_w
        delay = 180 + idx * 110
        step = idx + 2
        _add_rect(slide, cx + 0.24, 5.44, 0.42, 0.04, accent, name=seq.tag("auto", step, "ascend", delay))
        _add_textbox(slide, cx + 0.24, 5.52, col_w - 0.44, 0.54, text=val, font_name="Bahnschrift", font_size=30, color=accent, bold=True, name=seq.tag("auto", step, "ascend", delay))
        _add_textbox(slide, cx + 0.24, 6.10, col_w - 0.44, 0.25, text=lbl, font_size=11.0, color=TEXT_WHITE, bold=True, name=seq.tag("auto", step, "ascend", delay))
        _add_textbox(slide, cx + 0.24, 6.38, col_w - 0.44, 0.26, text=det, font_size=9.0, color=TEXT_MUTED, name=seq.tag("auto", step, "ascend", delay))
        if idx < 3:
            _add_rect(slide, cx + col_w, 5.46, 0.012, 1.18, HAIRLINE, name=seq.tag("auto", step, "ascend", delay))

    _add_footer(slide, 1)
    _set_notes(
        slide,
        "[0:00–0:45 · INICIO AUTOMÁTICO] Buenos días. Presento Operación Centinela: una solución de inteligencia de riesgos diseñada para dejar de auditar compras a ciegas antes del cierre mensual.\n"
        "Integramos 1.320.698 registros de 10 fuentes sobre 150.000 órdenes con diferencia contable exacta de 0,0 en 8/8 controles.\n"
        "En validación fuera de tiempo, el modelo captura el 100 % de las incidencias severas dentro del Top 10 % (con 39,8 % de precisión global, no 100 % de precisión), y sobre las 27.184 órdenes vigentes de cierre concentra el foco accionable en 2.218 operaciones Crítica y Alta (8,2 % del universo).",
    )


def _build_slide_2(prs: Presentation, data: dict[str, Any]) -> None:
    """Diapositiva 2: La confianza en los datos — pipeline, hallazgos críticos y bóveda 0,0."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_slide_bg(slide, BG_CARBON)
    seq = _SeqCounter()
    _add_editorial_header(
        slide,
        "01  ·  CONFIANZA E INTEGRIDAD DE DATOS",
        [
            ("Antes de detectar riesgos, ", "Segoe UI", 22.0, TEXT_WHITE, True),
            ("garantizamos que los datos sean confiables", "Segoe UI", 22.0, EMERALD, True),
        ],
    )

    # Diagrama de pipeline superior (Auto)
    _add_rect(slide, 1.40, 1.63, 10.50, 0.02, HAIRLINE, name=seq.tag("auto", 1, "fade", 20))
    flow = [
        ("01", "Fuentes crudas", "10 CSV · 1.320.698 filas texto", False),
        ("02", "Limpieza y llaves", "Llaves limpias · 1.051 PKs exactas", False),
        ("03", "Preagregación", "CTEs por id_orden sin multiplicar", False),
        ("04", "ABT y auxiliar", "150.000 órdenes + 1.200 sin OC", False),
        ("05", "8 controles aprobados", "DECIMAL(38,4) diff = 0,0", True),
    ]
    for idx, (num, title, desc, is_final) in enumerate(flow):
        left = 0.52 + idx * 2.498
        delay = 40 + idx * 85
        step = idx + 1
        bg = TINT_EMERALD if is_final else BG_NAVY
        brd = EMERALD if is_final else HAIRLINE
        _add_card(
            slide,
            left,
            1.24,
            2.29,
            0.78,
            fill_color=bg,
            border_color=brd,
            border_pt=0.9 if is_final else 0.6,
            corner_in=0.11,
            shadow=True,
            name=seq.tag("auto", step, "fade", delay),
        )
        circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(left + 0.12), Inches(1.35), Inches(0.26), Inches(0.26))
        circle.fill.solid()
        circle.fill.fore_color.rgb = EMERALD if is_final else YELLOW
        circle.line.fill.background()
        _disable_shadow(circle)
        _tag_shape(circle, seq.tag("auto", step, "fade", delay))
        tf_b = circle.text_frame
        tf_b.word_wrap = False
        tf_b.margin_left = Inches(0.0)
        tf_b.margin_right = Inches(0.0)
        tf_b.margin_top = Inches(0.0)
        tf_b.margin_bottom = Inches(0.0)
        tf_b.vertical_anchor = MSO_ANCHOR.MIDDLE
        pb = tf_b.paragraphs[0]
        pb.text = num
        pb.alignment = PP_ALIGN.CENTER
        pb.font.name = "Bahnschrift"
        pb.font.size = Pt(8.8)
        pb.font.bold = True
        pb.font.color.rgb = BG_CARBON

        _add_textbox(slide, left + 0.44, 1.35, 1.74, 0.24, text=title, font_size=10.2, color=TEXT_WHITE, bold=True, name=seq.tag("auto", step, "fade", delay))
        _add_textbox(slide, left + 0.12, 1.66, 2.05, 0.26, text=desc, font_size=8.6, color=TEXT_MUTED, name=seq.tag("auto", step, "fade", delay))

    # Lista editorial izquierda sin exceso de recuadros (Click 1)
    _add_textbox(
        slide,
        0.52,
        2.24,
        7.00,
        0.26,
        text="Hallazgos técnicos críticos resueltos sin alterar cifras contables",
        font_size=11.5,
        color=TEXT_LIGHT,
        bold=True,
        name=seq.tag("c1", 1, "ascend", 0),
    )

    findings = [
        ("18.243", YELLOW, "Detalle de facturas NO se deduplica", "Son líneas fraccionadas válidas: suman exactamente las 75.000 facturas (diff = 0,0). Sí se depuran 1.051 PKs exactas en 4 tablas."),
        ("3.022", ALERT_RED, "Descuadres contables reales detectados", "1.647 facturas anuladas conservan saldo neto activo y 1.375 vigentes quedaron en cero tras reverso; generan bandera directa."),
        ("4 señales", TEXT_WHITE, "Anomalías preservadas sin borrar órdenes", "Espacio en ' OC00000445' (+3 cruces), fecha '2026-13-05', recepción -2,0 y proveedor huérfano P9999999 (51,6 % inc.)."),
        ("0 % fuga", EMERALD, "Bloqueo anti-leakage y multimoneda sin TRM inventada", "Variables pos-cierre excluidas desde SQL y tests; ratios adimensionales y percentil de valor dentro de COP, USD y EUR."),
    ]
    for idx, (stat, stat_col, f_title, f_desc) in enumerate(findings):
        ry = 2.66 + idx * 1.05
        delay = idx * 80
        step = idx + 1
        tb_s = _add_textbox(slide, 0.52, ry + 0.06, 1.64, 0.42, text=stat, font_name="Bahnschrift", font_size=22, color=stat_col, bold=True, name=seq.tag("c1", step, "ascend", delay))
        tb_s.text_frame.word_wrap = False
        _add_textbox(slide, 2.24, ry, 5.32, 0.25, text=f_title, font_size=11.0, color=TEXT_WHITE, bold=True, name=seq.tag("c1", step, "ascend", delay))
        _add_textbox(slide, 2.24, ry + 0.28, 5.32, 0.56, text=f_desc, font_size=9.3, color=TEXT_MUTED, name=seq.tag("c1", step, "ascend", delay))
        if idx < len(findings) - 1:
            _add_rect(slide, 0.52, ry + 0.94, 7.04, 0.012, HAIRLINE, name=seq.tag("c1", step, "ascend", delay))

    # Panel derecho único de conciliación exacta (Click 2)
    _add_card(
        slide,
        7.90,
        2.24,
        4.91,
        4.62,
        fill_color=BG_NAVY,
        border_color=HAIRLINE,
        border_pt=0.65,
        corner_in=0.14,
        shadow=True,
        name=seq.tag("c2", 1, "ascend", 0),
    )
    _add_rect(slide, 8.14, 2.40, 0.56, 0.045, EMERALD, name=seq.tag("c2", 1, "ascend", 0))
    _add_textbox(slide, 8.14, 2.46, 1.02, 0.62, text="0,0", font_name="Bahnschrift", font_size=36, color=EMERALD, bold=True, name=seq.tag("c2", 1, "ascend", 0))
    _add_textbox(slide, 9.24, 2.52, 3.35, 0.26, text="8/8 controles aprobados", font_size=12.5, color=TEXT_WHITE, bold=True, name=seq.tag("c2", 1, "ascend", 0))
    _add_textbox(slide, 9.24, 2.79, 3.35, 0.24, text="DECIMAL(38,4) · Control nominal multi-moneda", font_size=8.8, color=TEXT_MUTED, name=seq.tag("c2", 1, "ascend", 0))
    _add_rect(slide, 8.14, 3.16, 4.43, 0.012, HAIRLINE, name=seq.tag("c2", 1, "ascend", 0))

    recon_items = [
        ("Unicidad por orden", "150.000 filas"),
        ("Valor pedido (nominal)", "$79,38 bill."),
        ("Cantidad pedida", "9.784.193 uds"),
        ("Cantidad recibida", "7.639.879 uds"),
        ("Facturación (73,8k + 1,2k)", "$14,30 bill."),
        ("Movimientos netos", "$13,67 bill."),
    ]
    for idx, (r_lbl, r_val) in enumerate(recon_items):
        ry = 3.24 + idx * 0.44
        _add_textbox(slide, 8.14, ry + 0.06, 2.25, 0.25, text=r_lbl, font_size=9.4, color=TEXT_LIGHT, name=seq.tag("c2", 1, "ascend", 0))
        _add_textbox(slide, 10.42, ry + 0.06, 1.80, 0.25, text=r_val, font_name="Bahnschrift", font_size=10.2, color=TEXT_WHITE, bold=True, align=PP_ALIGN.RIGHT, name=seq.tag("c2", 1, "ascend", 0))
        _add_textbox(slide, 12.26, ry + 0.05, 0.31, 0.25, text="✓", font_name="Bahnschrift", font_size=11.0, color=EMERALD, bold=True, align=PP_ALIGN.RIGHT, name=seq.tag("c2", 1, "ascend", 0))
        if idx < len(recon_items) - 1:
            _add_rect(slide, 8.14, ry + 0.39, 4.43, 0.01, HAIRLINE, name=seq.tag("c2", 1, "ascend", 0))

    _add_card(
        slide,
        8.14,
        5.96,
        4.43,
        0.72,
        fill_color=TINT_YELLOW,
        border_color=YELLOW,
        border_pt=0.65,
        corner_in=0.10,
        shadow=False,
        name=seq.tag("c2", 1, "ascend", 0),
    )
    _add_rich_textbox(
        slide,
        8.28,
        6.06,
        4.15,
        0.52,
        runs=[
            ("1.200 facturas sin orden ", "Segoe UI", 9.0, YELLOW, True),
            ("($24,85 mil M COP · 56 descuadres) aisladas en facturas_sin_orden.csv.", "Segoe UI", 8.9, TEXT_LIGHT, False),
        ],
        name=seq.tag("c2", 1, "ascend", 0),
    )

    _add_footer(slide, 2)
    _set_notes(
        slide,
        "[0:45–1:55] Antes de detectar riesgos, garantizamos que los datos sean 100 % confiables.\n"
        "[INICIO]: Nuestro flujo en DuckDB y SQL lee las 10 fuentes en texto crudo, normaliza llaves, preagrega cada tabla hija antes de cruzar por id_orden y genera la tabla analítica de 150.000 órdenes más el auxiliar de facturas sin orden.\n"
        "[CLICK 1]: Detectamos cuatro trampas críticas: 18.243 filas repetidas en detalle_facturas NO deben deduplicarse porque suman exactamente las 75.000 facturas; identificamos 3.022 descuadres contables reales; preservamos anomalías puntuales como banderas sin descartar registros; y bloqueamos toda fuga temporal tratando COP, USD y EUR sin TRM inventadas.\n"
        "[CLICK 2]: Los 8 controles en DECIMAL(38,4) aprueban con 0,0 de diferencia nominal multi-moneda, incluyendo las 1.200 facturas sin orden.",
    )


def _build_slide_3(prs: Presentation, data: dict[str, Any], fig1_path: Path, fig2_path: Path) -> None:
    """Diapositiva 3: La inteligencia del modelo — gráficos OOT protagonistas, fórmula y cómputo."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_slide_bg(slide, BG_CARBON)
    seq = _SeqCounter()
    _add_editorial_header(
        slide,
        "02  ·  INTELIGENCIA DEL MODELO Y VALIDACIÓN OOT",
        [
            ("El riesgo no está distribuido uniformemente: ", "Segoe UI", 21.5, TEXT_WHITE, True),
            ("podemos identificar dónde se concentra", "Segoe UI", 21.5, YELLOW, True),
        ],
    )

    _add_card(slide, 0.52, 1.20, 6.08, 3.96, fill_color=BG_NAVY, border_color=HAIRLINE, border_pt=0.65, corner_in=0.14, shadow=True, name=seq.tag("auto", 1, "fade", 50))
    _tag_shape(slide.shapes.add_picture(str(fig1_path), Inches(0.60), Inches(1.26), width=Inches(5.92)), seq.tag("auto", 1, "fade", 50))

    _add_card(slide, 6.74, 1.20, 6.07, 3.96, fill_color=BG_NAVY, border_color=HAIRLINE, border_pt=0.65, corner_in=0.14, shadow=True, name=seq.tag("auto", 2, "fade", 350))
    _tag_shape(slide.shapes.add_picture(str(fig2_path), Inches(6.82), Inches(1.26), width=Inches(5.91)), seq.tag("auto", 2, "fade", 350))

    ev = data["eval"]
    per_cls = ev["oot_validation"]["multinomial_per_class_oot"]

    # Dock de inteligencia unificado inferior (Click 1)
    _add_card(
        slide,
        0.52,
        5.32,
        12.29,
        1.58,
        fill_color=BG_NAVY,
        border_color=HAIRLINE,
        border_pt=0.65,
        corner_in=0.14,
        shadow=True,
        name=seq.tag("c1", 1, "ascend", 0),
    )

    _add_textbox(
        slide,
        0.72,
        5.42,
        5.85,
        0.22,
        text="FÓRMULA HÍBRIDA [0–100]  ·  Puntaje ordena prioridad; P(inc) es probabilidad",
        font_name="Bahnschrift",
        font_size=8.6,
        color=YELLOW,
        bold=True,
        name=seq.tag("c1", 1, "ascend", 0),
    )

    tokens = [
        ("70·P(inc)", "Riesgo global", EMERALD),
        ("20·P(Sobre)", "Sev. alta", ALERT_RED),
        ("8·P(Rec)", "Entregas", EMERALD),
        ("Ctrl ≤15", "Cont./dato", YELLOW),
        ("Valor ≤5", "Percentil", TEXT_LIGHT),
    ]
    for idx, (term, sub, accent) in enumerate(tokens):
        tx = 0.72 + idx * 1.18
        _add_card(
            slide,
            tx,
            5.72,
            1.04,
            0.78,
            fill_color=BG_SURFACE,
            border_color=HAIRLINE,
            border_pt=0.5,
            corner_in=0.09,
            shadow=False,
            name=seq.tag("c1", 1, "ascend", 0),
        )
        _add_rect(slide, tx + 0.14, 5.81, 0.34, 0.04, accent, name=seq.tag("c1", 1, "ascend", 0))
        _add_textbox(slide, tx + 0.04, 5.91, 0.96, 0.25, text=term, font_name="Bahnschrift", font_size=10.2, color=TEXT_WHITE, bold=True, align=PP_ALIGN.CENTER, name=seq.tag("c1", 1, "ascend", 0))
        _add_textbox(slide, tx + 0.04, 6.20, 0.96, 0.22, text=sub, font_size=8.0, color=TEXT_MUTED, align=PP_ALIGN.CENTER, name=seq.tag("c1", 1, "ascend", 0))
        if idx < len(tokens) - 1:
            _add_textbox(slide, tx + 1.04, 5.94, 0.14, 0.30, text="+", font_name="Bahnschrift", font_size=11.5, color=YELLOW, bold=True, align=PP_ALIGN.CENTER, name=seq.tag("c1", 1, "ascend", 0))

    _add_textbox(
        slide,
        0.72,
        6.58,
        5.85,
        0.22,
        text="Entreno OOT Ene–Jul (95.448) → Validación Ago–Sep (27.368) · Scoring final: Ene–Sep (122.816).",
        font_size=8.3,
        color=TEXT_MUTED,
        name=seq.tag("c1", 1, "ascend", 0),
    )

    _add_rect(slide, 6.72, 5.48, 0.012, 1.24, HAIRLINE, name=seq.tag("c1", 1, "ascend", 0))

    # Centro: AUC por clase
    _add_textbox(
        slide,
        6.92,
        5.42,
        2.74,
        0.22,
        text="AUC OOT POR CLASE (AGO–SEP)",
        font_name="Bahnschrift",
        font_size=8.6,
        color=YELLOW,
        bold=True,
        name=seq.tag("c1", 1, "ascend", 0),
    )
    cls_bars = [
        ("Sobrefacturación", float(per_cls["SOBREFACTURACION"]["roc_auc"]), EMERALD),
        ("Rec. Incompleta", float(per_cls["RECEPCION_INCOMPLETA"]["roc_auc"]), EMERALD),
        ("Registro Tardío", float(per_cls["REGISTRO_TARDIO"]["roc_auc"]), YELLOW),
    ]
    for idx, (c_name, auc_val, c_col) in enumerate(cls_bars):
        ry = 5.74 + idx * 0.36
        _add_textbox(slide, 6.92, ry, 1.95, 0.20, text=c_name, font_size=8.8, color=TEXT_LIGHT, name=seq.tag("c1", 1, "ascend", 0))
        _add_textbox(slide, 8.92, ry, 0.72, 0.20, text=_fmt_es(auc_val, 3), font_name="Bahnschrift", font_size=9.5, color=TEXT_WHITE, bold=True, align=PP_ALIGN.RIGHT, name=seq.tag("c1", 1, "ascend", 0))
        _add_rect(slide, 6.92, ry + 0.22, 2.72, 0.075, BG_SURFACE, name=seq.tag("c1", 1, "ascend", 0))
        _add_rect(slide, 6.92, ry + 0.22, max(0.20, 2.72 * auc_val), 0.075, c_col, name=seq.tag("c1", 1, "ascend", 0))

    _add_rect(slide, 9.82, 5.48, 0.012, 1.24, HAIRLINE, name=seq.tag("c1", 1, "ascend", 0))

    # Derecha: Optimización computacional transparente (Click 1 paso 2)
    _add_textbox(
        slide,
        10.02,
        5.42,
        2.62,
        0.22,
        text="OPTIMIZACIÓN COMPUTACIONAL",
        font_name="Bahnschrift",
        font_size=8.6,
        color=YELLOW,
        bold=True,
        name=seq.tag("c1", 2, "zoom", 180),
    )
    _add_rich_textbox(
        slide,
        10.02,
        5.68,
        2.62,
        0.48,
        runs=[
            ("6,2× ", "Bahnschrift", 25, EMERALD, True),
            ("en modelado", "Segoe UI", 11.0, TEXT_WHITE, True),
        ],
        name=seq.tag("c1", 2, "zoom", 180),
    )
    _add_textbox(
        slide,
        10.02,
        6.18,
        2.62,
        0.64,
        text=f"Modelado/scoring: 31,7 s → {_fmt_es(ev['metadata']['elapsed_seconds'], 1)} s (448,7 MB)\nETL SQL: 3,9 s · Flujo total: 25,3 s",
        font_size=8.7,
        color=TEXT_LIGHT,
        name=seq.tag("c1", 2, "zoom", 180),
    )

    _add_footer(slide, 3)
    _set_notes(
        slide,
        "[1:55–3:00] El riesgo no está distribuido uniformemente: la validación fuera de tiempo de Ago–Sep demuestra dónde se concentra.\n"
        "[INICIO]: Mientras el riesgo maestro opera al azar (AUC 0,498 y 9,6 % de severidad alta en Top 10 %), el modelo híbrido captura el 100 % de las incidencias de severidad alta en el Top 10 % (con 39,8 % de precisión global y lift 2,25x). A la derecha, la curva calibrada sigue la tasa real y concentra los 398 casos de sobrefacturación en el decil 10.\n"
        "[CLICK 1]: Combinamos probabilidades multinomiales calibradas P(inc) con controles contables en un puntaje de prioridad [0–100] sin confundir ambos conceptos. Alcanzamos AUC 0,994 en sobrefacturación y 0,915 en recepción incompleta, reduciendo el tiempo de modelado y scoring 6,2 veces de 31,7 s a 5,1 s (ETL 3,9 s; flujo total con auditoría 25,3 s).",
    )


def _build_slide_4(prs: Presentation, data: dict[str, Any], fig3_path: Path) -> None:
    """Diapositiva 4: El impacto en las decisiones — foco 8,2 %, exposición y 3 casos reales."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_slide_bg(slide, BG_CARBON)
    seq = _SeqCounter()
    _add_editorial_header(
        slide,
        "03  ·  IMPACTO EN LAS DECISIONES DE CIERRE",
        [
            ("De ", "Segoe UI", 22.0, TEXT_WHITE, True),
            ("27.184 órdenes vigentes", "Segoe UI", 22.0, TEXT_LIGHT, True),
            (" a ", "Segoe UI", 22.0, TEXT_WHITE, True),
            ("2.218 operaciones prioritarias", "Segoe UI", 22.0, YELLOW, True),
        ],
    )

    res = data["res"]
    ca = res[res["nivel_prioridad"].isin(["CRITICA", "ALTA"])]
    n_crit = int((res["nivel_prioridad"] == "CRITICA").sum())
    pct_ca = len(ca) / len(res) * 100.0
    cop_ca_bill = ca.loc[ca["moneda"] == "COP", "valor_pedido_total"].sum() / 1e12
    usd_ca_m = ca.loc[ca["moneda"] == "USD", "valor_pedido_total"].sum() / 1e6
    usd_ca_n = int((ca["moneda"] == "USD").sum())
    eur_ca_m = ca.loc[ca["moneda"] == "EUR", "valor_pedido_total"].sum() / 1e6
    eur_ca_n = int((ca["moneda"] == "EUR").sum())

    # Columna hero izquierda (Auto)
    _add_card(slide, 0.52, 1.20, 3.16, 3.14, fill_color=BG_NAVY, border_color=HAIRLINE, border_pt=0.65, corner_in=0.14, shadow=True, name=seq.tag("auto", 1, "fade", 50))
    _add_rect(slide, 0.74, 1.36, 0.52, 0.045, YELLOW, name=seq.tag("auto", 1, "fade", 50))
    _add_textbox(slide, 0.74, 1.44, 2.72, 0.56, text=f"{_fmt_es(pct_ca, 1)} %", font_name="Bahnschrift", font_size=38, color=YELLOW, bold=True, name=seq.tag("auto", 1, "fade", 50))
    _add_textbox(slide, 0.74, 2.04, 2.72, 0.24, text="del cierre concentra el foco", font_size=10.5, color=TEXT_WHITE, bold=True, name=seq.tag("auto", 1, "fade", 50))
    _add_textbox(slide, 0.74, 2.28, 2.72, 0.22, text=f"{_fmt_es(len(ca), 0)} de {_fmt_es(len(res), 0)} órdenes", font_size=9.0, color=TEXT_MUTED, name=seq.tag("auto", 1, "fade", 50))

    _add_rect(slide, 0.74, 2.58, 2.72, 0.012, HAIRLINE, name=seq.tag("auto", 1, "fade", 50))
    _add_rich_textbox(
        slide,
        0.74,
        2.66,
        2.72,
        0.48,
        runs=[
            (f"{n_crit} ", "Bahnschrift", 24, ALERT_RED, True),
            ("CRÍTICAS (1,2 %)", "Segoe UI", 10.5, TEXT_WHITE, True),
        ],
        name=seq.tag("auto", 1, "fade", 50),
    )

    _add_rect(slide, 0.74, 3.18, 2.72, 0.012, HAIRLINE, name=seq.tag("auto", 1, "fade", 50))
    _add_textbox(slide, 0.74, 3.26, 2.72, 0.38, text=f"${_fmt_es(cop_ca_bill, 2)} bill. COP", font_name="Bahnschrift", font_size=20, color=YELLOW, bold=True, name=seq.tag("auto", 1, "fade", 50))
    _add_textbox(slide, 0.74, 3.64, 2.72, 0.22, text="exposición en foco Crítica + Alta", font_size=9.2, color=TEXT_LIGHT, name=seq.tag("auto", 1, "fade", 50))
    _add_textbox(
        slide,
        0.74,
        3.88,
        2.72,
        0.34,
        text=f"+ USD {_fmt_es(usd_ca_m, 1)} M ({usd_ca_n}) y EUR {_fmt_es(eur_ca_m, 1)} M ({eur_ca_n}) sin TRM",
        font_size=8.3,
        color=TEXT_MUTED,
        name=seq.tag("auto", 1, "fade", 50),
    )

    # Gráfico animado protagonista derecho (Auto paso 2)
    _add_card(slide, 3.86, 1.20, 8.95, 3.14, fill_color=BG_NAVY, border_color=HAIRLINE, border_pt=0.65, corner_in=0.14, shadow=True, name=seq.tag("auto", 2, "fade", 160))
    _tag_shape(slide.shapes.add_picture(str(fig3_path), Inches(3.94), Inches(1.22), width=Inches(8.79)), seq.tag("auto", 2, "fade", 160))

    # 3 Casos reales como análisis de riesgo accionable (Click 1)
    top_crit = res.iloc[0]
    top_desc = res[res["razon_principal"] == "DESCUADRE_CONTABLE"].iloc[0]
    anom = res[res["id_orden"] == "OC00000334"].iloc[0]

    reason_human = {
        "SOBREFACTURACION_Y_RECEPCION_INCOMPLETA": "Sobrefacturación y rec. incompleta",
        "DESCUADRE_CONTABLE": "Descuadre contable activo",
        "ANOMALIA_CALIDAD_DATO": "Calidad de dato: fecha '2026-13-05'",
    }

    cases = [
        (top_crit, ALERT_RED, TINT_RED, "CRÍTICA"),
        (top_desc, ALERT_RED, TINT_RED, "CRÍTICA"),
        (anom, YELLOW, TINT_YELLOW, "MEDIA"),
    ]

    for idx, (row, accent, action_bg, lvl_label) in enumerate(cases):
        left = 0.52 + idx * 4.20
        delay = idx * 150
        step = idx + 1

        _add_card(slide, left, 4.50, 3.89, 2.40, fill_color=BG_NAVY, border_color=HAIRLINE, border_pt=0.65, corner_in=0.14, shadow=True, name=seq.tag("c1", step, "ascend", delay))
        _add_rect(slide, left + 0.18, 4.62, 0.50, 0.045, accent, name=seq.tag("c1", step, "ascend", delay))

        pill_fg = BG_CARBON if accent == YELLOW else TEXT_WHITE
        badge = _add_rect(slide, left + 0.18, 4.74, 1.88, 0.26, accent, rounded=True, radius=0.50, name=seq.tag("c1", step, "ascend", delay))
        tf_b = badge.text_frame
        tf_b.vertical_anchor = MSO_ANCHOR.MIDDLE
        pb = tf_b.paragraphs[0]
        pb.text = f"{lvl_label} · Puntaje {_fmt_es(float(row['puntaje_prioridad']), 1)}"
        pb.alignment = PP_ALIGN.CENTER
        pb.font.name = "Bahnschrift"
        pb.font.size = Pt(8.8)
        pb.font.bold = True
        pb.font.color.rgb = pill_fg

        _add_textbox(
            slide,
            left + 2.12,
            4.75,
            1.59,
            0.24,
            text=f"Estado: {row['estado_orden']}",
            font_size=8.8,
            color=TEXT_MUTED,
            bold=True,
            align=PP_ALIGN.RIGHT,
            name=seq.tag("c1", step, "ascend", delay),
        )
        _add_textbox(
            slide,
            left + 0.18,
            5.06,
            1.68,
            0.32,
            text=str(row["id_orden"]),
            font_name="Bahnschrift",
            font_size=15.5,
            color=TEXT_WHITE,
            bold=True,
            name=seq.tag("c1", step, "ascend", delay),
        )
        _add_textbox(
            slide,
            left + 1.84,
            5.09,
            1.87,
            0.28,
            text=_format_compact_money_es(float(row["valor_pedido_total"]), str(row["moneda"])),
            font_name="Bahnschrift",
            font_size=11.0,
            color=YELLOW,
            bold=True,
            align=PP_ALIGN.RIGHT,
            name=seq.tag("c1", step, "ascend", delay),
        )

        raw_exp = str(row["explicacion_para_negocio"])
        recep_pct = _extract_metric(raw_exp, r"recepción al ([0-9]+(?:\.[0-9]+)?%)")
        fact_pct = _extract_metric(raw_exp, r"facturación al ([0-9]+(?:\.[0-9]+)?%)")
        pct_moneda = int(round(float(row["percentil_valor_moneda"]) * 100))
        act = raw_exp.split("Acción: ")[-1].rstrip(".") if "Acción: " in raw_exp else ""
        if act:
            act = act[0].upper() + act[1:]
        r_lbl = reason_human.get(str(row["razon_principal"]), str(row["razon_principal"]))

        _add_textbox(slide, left + 0.18, 5.40, 3.53, 0.24, text=r_lbl, font_size=10.0, color=accent, bold=True, name=seq.tag("c1", step, "ascend", delay))

        # Barra única de 3 métricas separadas por líneas finas (sin sub-tarjetas encajonadas)
        _add_card(slide, left + 0.18, 5.70, 3.53, 0.52, fill_color=BG_SURFACE, border_color=HAIRLINE, border_pt=0.5, corner_in=0.09, shadow=False, name=seq.tag("c1", step, "ascend", delay))
        third_chip = ("Facturado", fact_pct) if fact_pct != "0,0%" else ("Percentil", f"P{pct_moneda}")
        mini_kpis = [
            ("Prob. IA", f"{_fmt_es(float(row['prob_incidencia']) * 100.0, 1)} %"),
            ("Recepción", recep_pct.replace("%", " %")),
            (third_chip[0], third_chip[1].replace("%", " %")),
        ]
        sub_w = 3.53 / 3.0
        for k_idx, (m_lbl, m_val) in enumerate(mini_kpis):
            mx = left + 0.18 + k_idx * sub_w
            _add_textbox(slide, mx + 0.04, 5.74, sub_w - 0.08, 0.18, text=m_lbl, font_size=7.8, color=TEXT_MUTED, align=PP_ALIGN.CENTER, name=seq.tag("c1", step, "ascend", delay))
            _add_textbox(slide, mx + 0.04, 5.93, sub_w - 0.08, 0.24, text=m_val, font_name="Bahnschrift", font_size=10.2, color=TEXT_WHITE, bold=True, align=PP_ALIGN.CENTER, name=seq.tag("c1", step, "ascend", delay))
            if k_idx < 2:
                _add_rect(slide, mx + sub_w, 5.78, 0.01, 0.36, HAIRLINE, name=seq.tag("c1", step, "ascend", delay))

        _add_card(slide, left + 0.18, 6.32, 3.53, 0.46, fill_color=action_bg, corner_in=0.09, shadow=False, name=seq.tag("c1", step, "ascend", delay))
        tb_act = _add_textbox(
            slide,
            left + 0.28,
            6.34,
            3.33,
            0.42,
            text=f"→ {act}.",
            font_size=8.6,
            color=TEXT_WHITE,
            bold=True,
            name=seq.tag("c1", step, "ascend", delay),
        )
        tb_act.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE

    _add_footer(slide, 4)
    _set_notes(
        slide,
        "[3:00–4:05] Así pasamos de 27.184 órdenes vigentes a 2.218 operaciones prioritarias para el equipo de cierre.\n"
        "[INICIO]: Este 8,2 % del universo agrupa las 337 órdenes críticas y $1,02 billones COP (más USD 21,2 M y EUR 4,8 M sin convertir por falta de TRM), dominadas por recepción incompleta y sobrefacturación.\n"
        "[CLICK 1]: Cada analista recibe puntaje, probabilidad estimada e instrucción concreta: OC00021826 (puntaje 100,0, prob. IA 99,4 %) alerta sobrefacturación al 143 % con recepción al 47,8 %; OC00047048 (puntaje 48,4, prob. IA 43,1 %) dispara alerta de descuadre contable; y OC00000334 (MEDIA, puntaje 22,5) captura la fecha inválida '2026-13-05' antes del cierre.",
    )


def _build_slide_5(prs: Presentation) -> None:
    """Diapositiva 5: Gobierno, línea de tiempo de 5 hitos y conclusión ejecutiva."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_slide_bg(slide, BG_CARBON)
    seq = _SeqCounter()
    _add_editorial_header(
        slide,
        "04  ·  GOBIERNO, IMPLEMENTACIÓN Y EVOLUCIÓN",
        [
            ("De un análisis puntual a un ", "Segoe UI", 21.5, TEXT_WHITE, True),
            ("sistema recurrente de inteligencia", "Segoe UI", 21.5, EMERALD, True),
            (" para el cierre mensual", "Segoe UI", 21.5, TEXT_WHITE, True),
        ],
    )

    # Línea de tiempo operativa superior de 5 hitos exactos (Auto)
    _add_card(slide, 0.52, 1.20, 12.29, 1.66, fill_color=BG_NAVY, border_color=HAIRLINE, border_pt=0.65, corner_in=0.14, shadow=True, name=seq.tag("auto", 1, "wipe", 40))
    line_track = _add_rect(slide, 1.35, 1.56, 10.60, 0.035, YELLOW, name=seq.tag("auto", 1, "wipe", 90))
    _set_linear_gradient(line_track, YELLOW, EMERALD, angle_deg=0.0)

    timeline = [
        ("D-5", "Alerta temprana", "Corrida --skip-audit (≈9,0 s)", YELLOW, BG_CARBON),
        ("D-2", "Corte de cierre", "TRM oficial + facturas sin OC", YELLOW, BG_CARBON),
        ("Cierre", "Revisión focalizada", "Atención de 2.218 órdenes", EMERALD, BG_CARBON),
        ("Feedback humano", "Captura de hallazgos", "Nuevas etiquetas verificadas", EMERALD, BG_CARBON),
        ("Monitoreo mensual", "Drift PSI y reentreno", "Vigilancia continua de ratios", TEXT_WHITE, BG_CARBON),
    ]
    for idx, (tag, t_title, t_desc, p_bg, p_fg) in enumerate(timeline):
        cx = 0.68 + idx * 2.41
        delay = 110 + idx * 90
        step = idx + 2
        pw = 1.62 if len(tag) > 10 else 1.24
        px = cx + (2.30 - pw) / 2.0
        pill = _add_rect(slide, px, 1.39, pw, 0.34, p_bg, rounded=True, radius=0.50, name=seq.tag("auto", step, "ascend", delay))
        tf_r = pill.text_frame
        tf_r.vertical_anchor = MSO_ANCHOR.MIDDLE
        pr = tf_r.paragraphs[0]
        pr.text = tag
        pr.alignment = PP_ALIGN.CENTER
        pr.font.name = "Bahnschrift"
        pr.font.size = Pt(9.2)
        pr.font.bold = True
        pr.font.color.rgb = p_fg

        _add_textbox(slide, cx, 1.80, 2.30, 0.24, text=t_title, font_size=10.2, color=TEXT_WHITE, bold=True, align=PP_ALIGN.CENTER, name=seq.tag("auto", step, "ascend", delay))
        _add_textbox(slide, cx, 2.05, 2.30, 0.30, text=t_desc, font_size=8.6, color=TEXT_MUTED, align=PP_ALIGN.CENTER, name=seq.tag("auto", step, "ascend", delay))

    _add_rect(slide, 0.74, 2.45, 11.85, 0.01, HAIRLINE, name=seq.tag("auto", 1, "fade", 200))
    _add_textbox(
        slide,
        0.74,
        2.53,
        11.85,
        0.24,
        text="Propuesta aún no desplegada en producción  ·  Modo recurrente --skip-audit ≈ 9,0 s (ETL 3,9 s + scoring 5,1 s)  |  Flujo completo con auditoría: 25,3 s.",
        font_size=8.5,
        color=TEXT_LIGHT,
        align=PP_ALIGN.CENTER,
        name=seq.tag("auto", 1, "fade", 200),
    )

    # Panel izquierdo: Gobierno de IA, validación y limitaciones (Click 1)
    _add_card(slide, 0.52, 3.00, 6.02, 2.80, fill_color=BG_NAVY, border_color=HAIRLINE, border_pt=0.65, corner_in=0.14, shadow=True, name=seq.tag("c1", 1, "fade", 0))
    _add_rect(slide, 0.74, 3.14, 0.50, 0.045, EMERALD, name=seq.tag("c1", 1, "fade", 0))
    _add_textbox(slide, 0.74, 3.24, 5.56, 0.28, text="Gobierno de IA, validación y limitaciones", font_size=12.5, color=TEXT_WHITE, bold=True, name=seq.tag("c1", 1, "fade", 0))

    gov_items = [
        ("✓", EMERALD, "Validación independiente:", "diseño modular en DuckDB, SQL y SciPy auditado línea a línea."),
        ("✓", EMERALD, "Correcciones críticas:", "no deduplicar detalle_facturas y aritmética DECIMAL(38,4) por deriva float64."),
        ("✓", EMERALD, "15 pruebas pytest:", "unitarias, negativas anti-fuga, 1,32 M filas, E2E y generación de reportes."),
        ("!", ALERT_RED, "Limitaciones actuales:", "sin TRM oficial, sin etiquetas Oct–Nov y AUC 0,692 en Registro Tardío."),
    ]
    for idx, (ico, col, g_lbl, g_txt) in enumerate(gov_items):
        gy = 3.64 + idx * 0.51
        _add_textbox(slide, 0.74, gy, 0.26, 0.26, text=ico, font_name="Bahnschrift", font_size=11.0, color=col, bold=True, name=seq.tag("c1", 1, "fade", 0))
        _add_rich_textbox(
            slide,
            1.02,
            gy,
            5.30,
            0.42,
            runs=[
                (f"{g_lbl} ", "Segoe UI", 9.3, TEXT_WHITE, True),
                (g_txt, "Segoe UI", 9.1, TEXT_MUTED, False),
            ],
            name=seq.tag("c1", 1, "fade", 0),
        )

    # Panel derecho: 4 decisiones pendientes del dueño funcional (Click 1 paso 2)
    _add_card(slide, 6.78, 3.00, 6.03, 2.80, fill_color=BG_NAVY, border_color=HAIRLINE, border_pt=0.65, corner_in=0.14, shadow=True, name=seq.tag("c1", 2, "fade", 120))
    _add_rect(slide, 7.00, 3.14, 0.50, 0.045, YELLOW, name=seq.tag("c1", 2, "fade", 120))
    _add_textbox(slide, 7.00, 3.24, 5.58, 0.28, text="4 decisiones pendientes del dueño funcional", font_size=12.5, color=TEXT_WHITE, bold=True, name=seq.tag("c1", 2, "fade", 120))

    decisions = [
        ("1", "TRM oficial de cierre:", "tasa autorizada para consolidar exposición en COP, USD y EUR."),
        ("2", "Cuentas que no admiten recepción:", "4 cuentas en 0 muestran ~78 % con recepciones; validar regla contable."),
        ("3", "1.200 facturas sin orden ($24,85 mil M):", "confirmar si son gastos sin OC o error de captura (56 descuadres)."),
        ("4", "Capacidad del equipo de cierre:", "calibrar umbral operativo (8,2 % = 2.218 vs. Top 10 % = 2.718 OC)."),
    ]
    for idx, (num, d_lbl, d_txt) in enumerate(decisions):
        dy = 3.64 + idx * 0.51
        _add_textbox(slide, 7.00, dy, 0.28, 0.26, text=f"{num}.", font_name="Bahnschrift", font_size=10.5, color=YELLOW, bold=True, name=seq.tag("c1", 2, "fade", 120))
        _add_rich_textbox(
            slide,
            7.28,
            dy,
            5.30,
            0.42,
            runs=[
                (f"{d_lbl} ", "Segoe UI", 9.3, TEXT_WHITE, True),
                (d_txt, "Segoe UI", 9.1, TEXT_MUTED, False),
            ],
            name=seq.tag("c1", 2, "fade", 120),
        )

    # Conclusión ejecutiva contundente (Click 2)
    _add_card(
        slide,
        0.52,
        5.96,
        12.29,
        0.92,
        fill_color=TINT_CONCLUSION,
        border_color=EMERALD,
        border_pt=0.75,
        corner_in=0.12,
        shadow=True,
        name=seq.tag("c2", 1, "ascend", 0),
    )
    _add_rect(slide, 0.52, 6.12, 0.07, 0.60, YELLOW, name=seq.tag("c2", 1, "ascend", 0))
    _add_rich_textbox(
        slide,
        0.78,
        6.10,
        11.82,
        0.64,
        runs=[
            ("CONCLUSIÓN EJECUTIVA  ·  ", "Bahnschrift", 10.5, YELLOW, True),
            (
                "Operación Centinela transforma 1,32 millones de registros en decisiones auditables antes del cierre mensual: 0,0 de diferencia contable en 8/8 controles, 100 % de captura de severidad alta en el Top 10 % OOT y un foco accionable de 2.218 órdenes listo para evolucionar a monitoreo continuo.",
                "Segoe UI",
                10.2,
                TEXT_WHITE,
                False,
            ),
        ],
        name=seq.tag("c2", 1, "ascend", 0),
    )

    _add_footer(slide, 5)
    _set_notes(
        slide,
        "[4:05–5:00] Cerramos con la hoja de ruta propuesta para convertir este análisis en un sistema recurrente de inteligencia mensual.\n"
        "[INICIO]: La solución aún no está en producción, pero su ejecución recurrente con --skip-audit tarda cerca de 9 segundos (3,9 s de ETL y 5,1 s de scoring) para operar de D-5 a D-2, revisar las 2.218 órdenes en cierre, capturar retroalimentación humana y vigilar drift PSI mes a mes.\n"
        "[CLICK 1]: Documentamos con transparencia la auditoría de IA, las 15 pruebas pytest, nuestras limitaciones y las 4 decisiones funcionales pendientes, incluida la TRM oficial y la regla de las cuentas sin recepción.\n"
        "[CLICK 2]: En síntesis: entregamos integridad contable exacta (0,0), 100 % de captura severa en Top 10 % OOT y un foco accionable de 2.218 órdenes para proteger el cierre mensual de Bancolombia.",
    )


def _assemble_presentation(
    data: dict[str, Any],
    fig0_path: Path,
    fig1_path: Path,
    fig2_path: Path,
    fig3_path: Path,
    deck_path: Path,
) -> Path:
    """Ensambla las 5 diapositivas panorámicas en `deck_path` usando las figuras indicadas."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    _build_slide_1(prs, data, fig0_path)
    _build_slide_2(prs, data)
    _build_slide_3(prs, data, fig1_path, fig2_path)
    _build_slide_4(prs, data, fig3_path)
    _build_slide_5(prs)

    deck_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(deck_path))
    return deck_path


def generate_figures_and_presentation(
    docs_dir: Path = DOCS_DIR,
    outputs_dir: Path = OUTPUTS_DIR,
    figures_dir: Path | None = None,
    pptx_path: Path | None = None,
    animated_charts: bool = False,
) -> dict[str, str]:
    """Genera las 4 figuras de alta resolución (y GIFs opcionales) y la presentación de 5 diapositivas."""
    fig_dir = figures_dir or (docs_dir / "figures")
    deck_path = pptx_path or (docs_dir / "Presentacion_Operacion_Centinela.pptx")

    data = _load_inputs(docs_dir, outputs_dir)
    fig0 = fig_dir / "fig0_cover_ring.png"
    fig1 = fig_dir / "fig1_oot_comparison.png"
    fig2 = fig_dir / "fig2_calibration_deciles.png"
    fig3 = fig_dir / "fig3_cierre_priorizacion.png"

    fig0_gif = fig_dir / "fig0_cover_ring.gif" if animated_charts else None
    fig1_gif = fig_dir / "fig1_oot_comparison.gif" if animated_charts else None
    fig2_gif = fig_dir / "fig2_calibration_deciles.gif" if animated_charts else None
    fig3_gif = fig_dir / "fig3_cierre_priorizacion.gif" if animated_charts else None

    _generate_fig0_cover_ring(data["res"], data["eval"], fig0, gif_path=fig0_gif)
    _generate_fig1_oot_comparison(data["eval"], fig1, gif_path=fig1_gif)
    _generate_fig2_calibration_deciles(data["eval"], fig2, gif_path=fig2_gif)
    _generate_fig3_cierre_priorizacion(data["res"], fig3, gif_path=fig3_gif)

    _assemble_presentation(
        data,
        fig0_gif or fig0,
        fig1_gif or fig1,
        fig2_gif or fig2,
        fig3_gif or fig3,
        deck_path,
    )

    artifacts: dict[str, str] = {
        "fig0": str(fig0),
        "fig1": str(fig1),
        "fig2": str(fig2),
        "fig3": str(fig3),
        "pptx": str(deck_path),
    }
    if animated_charts:
        artifacts.update(
            {
                "fig0_gif": str(fig0_gif),
                "fig1_gif": str(fig1_gif),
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


def main(argv: list[str] | None = None) -> int:
    """Punto de entrada CLI para regenerar figuras ejecutivas y presentación."""
    parser = argparse.ArgumentParser(description="Generador de figuras y presentación — Operación Centinela")
    parser.add_argument("--docs-dir", type=Path, default=DOCS_DIR)
    parser.add_argument("--outputs-dir", type=Path, default=OUTPUTS_DIR)
    parser.add_argument("--pptx", type=Path, default=DOCS_DIR / "Presentacion_Operacion_Centinela.pptx")
    parser.add_argument(
        "--animated-charts",
        action="store_true",
        help="Genera GIFs animados con ease-out y los incrusta en el PPTX manteniendo PNGs para PDF.",
    )
    parser.add_argument(
        "--animate",
        action="store_true",
        help="Aplica animaciones y transiciones nativas en PowerPoint (requiere Office en Windows).",
    )
    parser.add_argument("--pdf", type=Path, default=None, help="Ruta opcional para exportar PDF con --animate.")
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
        if args.animated_charts and args.pdf is not None:
            # Animar el PPTX con GIFs y exportar el PDF desde una copia temporal con PNGs a 350 DPI.
            apply_native_animations(Path(artifacts["pptx"]))
            data = _load_inputs(args.docs_dir, args.outputs_dir)
            with tempfile.TemporaryDirectory() as tmp_dir:
                static_deck = Path(tmp_dir) / "static_deck.pptx"
                _assemble_presentation(
                    data,
                    Path(artifacts["fig0"]),
                    Path(artifacts["fig1"]),
                    Path(artifacts["fig2"]),
                    Path(artifacts["fig3"]),
                    static_deck,
                )
                apply_native_animations(static_deck, pdf_path=args.pdf)
        else:
            apply_native_animations(Path(artifacts["pptx"]), pdf_path=args.pdf)
    print("=== OPERACIÓN CENTINELA — REPORTES Y PRESENTACIÓN (PASO 6) ===")
    for key, val in artifacts.items():
        print(f"  {key:9s}: {val}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
