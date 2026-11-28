"""Generación de gráficos ejecutivos (350 DPI + GIFs animados) y presentación de 5 diapositivas (Paso 6).

Construye 4 figuras limpias con Matplotlib en doble salida: PNG estático de alta
resolución (350 DPI, para PDF e impresión) y GIF animado con suavizado cúbico de
reproducción única (para exposición en vivo), además de una presentación 16:9
(`docs/Presentacion_Operacion_Centinela.pptx`) con identidad visual inspirada en
Bancolombia, cero sombras por defecto de Office, etiquetas semánticas de animación
nativa (`anim|<grupo>|<paso>|<efecto>|<delay_ms>|<seq>`) y notas de orador para
defensa en 5 minutos.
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

# Paleta editorial ejecutiva Bancolombia (superficies cálidas, oscuros profundos y elevación sutil)
OBSIDIAN = RGBColor(0x2C, 0x2A, 0x29)
OBSIDIAN_LEFT = RGBColor(0x25, 0x23, 0x22)
OBSIDIAN_DEEP = RGBColor(0x20, 0x1E, 0x1D)
DARK_CARD = RGBColor(0x36, 0x33, 0x31)
DARK_SURFACE = RGBColor(0x38, 0x35, 0x34)
DARK_GOLD_BG = RGBColor(0x38, 0x34, 0x2A)
DARK_TERMINAL = RGBColor(0x1C, 0x1A, 0x19)
DARK_BORDER = RGBColor(0x4E, 0x4B, 0x49)
HAIRLINE_DARK = RGBColor(0x45, 0x42, 0x40)
DOT_DARK = RGBColor(0x3D, 0x3A, 0x38)

YELLOW = RGBColor(0xFD, 0xDA, 0x24)
SOFT_GOLD_TEXT = RGBColor(0xFF, 0xE8, 0x75)
TEAL = RGBColor(0x00, 0xC3, 0x89)
CORAL = RGBColor(0xE0, 0x3E, 0x52)
AMBER = RGBColor(0xF5, 0x9E, 0x0B)
INDIGO = RGBColor(0x29, 0x33, 0x5C)
BLUE = RGBColor(0x1D, 0x6F, 0xA5)

CANVAS_WARM = RGBColor(0xF3, 0xF2, 0xEE)
IVORY = RGBColor(0xF7, 0xF7, 0xF5)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BORDER_GRAY = RGBColor(0xE5, 0xE5, 0xE2)
HAIRLINE_LIGHT = RGBColor(0xE9, 0xE7, 0xE0)
BODY_INK = RGBColor(0x3E, 0x3C, 0x3B)
MUTED_SLATE = RGBColor(0x75, 0x73, 0x70)
LIGHT_MUTED = RGBColor(0xB8, 0xB5, 0xB0)

SOFT_YELLOW_BG = RGBColor(0xFE, 0xF9, 0xDB)
SOFT_TEAL_BG = RGBColor(0xE8, 0xFA, 0xF3)
SOFT_MINT_CARD = RGBColor(0xEE, 0xF8, 0xF4)
SOFT_MINT_BORDER = RGBColor(0xC8, 0xEB, 0xDD)
SOFT_CORAL_BG = RGBColor(0xFD, 0xEE, 0xF0)
SOFT_BLUE_BG = RGBColor(0xEE, 0xF4, 0xFA)

HEX_OBSIDIAN = "#2C2A29"
HEX_DARK_TRACK = "#43403E"
HEX_YELLOW = "#FDDA24"
HEX_TEAL = "#00C389"
HEX_CORAL = "#E03E52"
HEX_AMBER = "#F59E0B"
HEX_INDIGO = "#29335C"
HEX_SLATE = "#757370"
HEX_GRAY_BAR = "#CBD2D9"
HEX_MID_BAR = "#9AA5B1"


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
    fill_color: RGBColor = WHITE,
    border_color: RGBColor | None = None,
    border_pt: float = 0.6,
    corner_in: float = 0.14,
    shadow: bool = True,
    gradient_end: RGBColor | None = None,
    gradient_angle: float = 135.0,
    name: str | None = None,
) -> Any:
    """Primitiva única para tarjetas Bento redondeadas con elevación suave y degradado opcional."""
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
        _apply_soft_shadow(shp)
    return shp


def _add_textbox(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str = "",
    font_name: str = "Segoe UI",
    font_size: int = 11,
    color: RGBColor = BODY_INK,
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


def _add_brand_ribbon(slide: Any, vertical: bool = False) -> None:
    """Dibuja el trazo multicolor institucional de Bancolombia (amarillo, esmeralda, coral e índigo)."""
    segments = [
        (0.68, YELLOW),
        (0.16, TEAL),
        (0.10, CORAL),
        (0.06, INDIGO),
    ]
    cursor = 0.0
    total = 7.5 if vertical else 13.333
    for idx, (share, col) in enumerate(segments):
        span = (total - cursor) if idx == len(segments) - 1 else round(total * share, 4)
        if vertical:
            _add_rect(slide, 0.0, cursor, 0.14, span, col)
        else:
            _add_rect(slide, cursor, 0.0, span, 0.08, col)
        cursor += span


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
    q_frames = [
        img.quantize(colors=256, method=Image.Quantize.FASTOCTREE, dither=Image.Dither.NONE)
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
    """Gráfico 0 (Portada): Anillos concéntricos y geometría oscura integrados."""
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
        ax.set_facecolor(HEX_OBSIDIAN)

        # Círculos geométricos concéntricos dentro de la figura para evitar halos en GIF
        ax.add_patch(mpatches.Circle((0, 0), 1.18, facecolor="#322F2E", edgecolor="#4E4B49", linewidth=0.9))
        ax.add_patch(mpatches.Circle((0, 0), 1.03, facecolor="#363332", edgecolor="none"))
        ax.add_patch(mpatches.Circle((0, 0), 0.58, facecolor="none", edgecolor="#454240", linewidth=0.8))

        ax.add_patch(mpatches.Wedge((0, 0), 0.92, 0, 360, width=0.10, facecolor=HEX_DARK_TRACK, edgecolor="none"))
        ax.add_patch(mpatches.Wedge((0, 0), 0.75, 0, 360, width=0.13, facecolor=HEX_DARK_TRACK, edgecolor="none"))

        e = _ease_out_cubic(progress)
        if e > 0.005:
            theta_teal = 360.0 * (alta_rec / 100.0) * e
            ax.add_patch(mpatches.Wedge((0, 0), 0.92, 90.0 - theta_teal, 90.0, width=0.10, facecolor=HEX_TEAL, edgecolor="none"))

            ang_crit = 360.0 * (pct_crit / 100.0) * e
            ang_alta = 360.0 * (pct_alta / 100.0) * e
            ax.add_patch(mpatches.Wedge((0, 0), 0.75, 90.0 - ang_crit, 90.0, width=0.13, facecolor=HEX_CORAL, edgecolor="none"))
            ax.add_patch(mpatches.Wedge((0, 0), 0.75, 90.0 - ang_crit - ang_alta, 90.0 - ang_crit, width=0.13, facecolor=HEX_YELLOW, edgecolor="none"))

        ax.text(0, 0.14, f"{pct_focus * e:.1f}%", ha="center", va="center", fontsize=34, fontweight="bold", color=HEX_YELLOW, fontname="Bahnschrift")
        ax.text(0, -0.09, f"{int(round(n_focus * e)):,} órdenes", ha="center", va="center", fontsize=12.5, fontweight="bold", color="white", fontname="Segoe UI")
        ax.text(0, -0.25, "concentran el foco\nCRÍTICA + ALTA", ha="center", va="center", fontsize=9.5, color="#D5D2CD", fontname="Segoe UI")

        leg_alpha = max(0.0, min(1.0, (progress - 0.60) / 0.35))
        legend_items = [
            (HEX_TEAL, f"{alta_rec:.0f}% Sev. Alta @10%"),
            (HEX_YELLOW, f"{pct_alta:.1f}% Alta ({n_alta:,})"),
            (HEX_CORAL, f"{pct_crit:.1f}% Crítica ({n_crit})"),
        ]
        xs = [-1.12, 0.02, 1.12]
        for (col, lbl), xpos in zip(legend_items, xs):
            ha_align = "left" if xpos < -0.5 else ("center" if xpos < 0.5 else "right")
            ax.text(xpos, -1.245, f"● {lbl}", ha=ha_align, va="center", fontsize=8.6, fontweight="bold", color=col, fontname="Segoe UI", alpha=leg_alpha)

        ax.set_xlim(-1.26, 1.26)
        ax.set_ylim(-1.32, 1.20)
        ax.set_aspect("equal")
        ax.axis("off")

    _export_chart_assets(_draw, (4.6, 4.6), HEX_OBSIDIAN, png_path, gif_path=gif_path, n_frames=42, frame_ms=40)


def _generate_fig1_oot_comparison(
    eval_rep: dict[str, Any],
    png_path: Path,
    gif_path: Path | None = None,
) -> None:
    """Gráfico 1: Comparación OOT minimalista (ROC-AUC y Captura Sev. Alta @10%)."""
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
    colors = [HEX_CORAL, HEX_GRAY_BAR, HEX_MID_BAR, HEX_INDIGO, HEX_TEAL]
    y_pos = np.arange(len(labels))

    def _draw(fig: matplotlib.figure.Figure, progress: float) -> None:
        ax1 = fig.add_subplot(1, 2, 1)
        ax2 = fig.add_subplot(1, 2, 2, sharey=ax1)
        fig.subplots_adjust(left=0.22, right=0.97, top=0.88, bottom=0.11, wspace=0.18)

        scales = [_staggered_progress(progress, i, len(labels), span=0.62) for i in range(len(labels))]
        aucs_cur = [val * sc for val, sc in zip(aucs, scales)]
        alta_cur = [val * sc for val, sc in zip(alta_r, scales)]

        bars1 = ax1.barh(y_pos, aucs_cur, color=colors, height=0.54)
        ax1.axvline(0.50, color=HEX_CORAL, linestyle="--", linewidth=1.2)
        ax1.text(0.505, -0.60, "Azar 0.50", fontsize=8.5, fontweight="bold", color=HEX_CORAL, fontname="Segoe UI")
        ax1.set_xlim(0.0, 0.84)
        ax1.set_ylim(4.55, -0.82)
        ax1.set_title("ROC-AUC OOT (Ago–Sep)", fontsize=11.0, fontweight="bold", color=HEX_OBSIDIAN, fontname="Segoe UI", pad=8)
        ax1.set_yticks(y_pos)
        ax1.set_yticklabels(labels, fontsize=9, color=HEX_OBSIDIAN, fontname="Segoe UI")
        ax1.grid(axis="x", alpha=0.20, linestyle=":")
        for i, (b, val, sc) in enumerate(zip(bars1, aucs_cur, scales)):
            if sc > 0.04:
                fw = "bold" if i in (0, 4) else "normal"
                col = HEX_TEAL if i == 4 else (HEX_CORAL if i == 0 else HEX_OBSIDIAN)
                ax1.text(val + 0.015, b.get_y() + b.get_height() / 2, f"{val:.3f}", va="center", fontsize=9.2, fontweight=fw, color=col, fontname="Bahnschrift")

        bars2 = ax2.barh(y_pos, alta_cur, color=colors, height=0.54)
        ax2.set_xlim(0.0, 124.0)
        ax2.set_title("Captura Sev. Alta @Top 10%", fontsize=11.0, fontweight="bold", color=HEX_OBSIDIAN, fontname="Segoe UI", pad=8)
        ax2.grid(axis="x", alpha=0.20, linestyle=":")
        for i, (b, val, sc) in enumerate(zip(bars2, alta_cur, scales)):
            if sc > 0.04:
                fw = "bold" if i in (0, 4) else "normal"
                col = HEX_TEAL if i == 4 else (HEX_CORAL if i == 0 else HEX_OBSIDIAN)
                ax2.text(val + 2.2, b.get_y() + b.get_height() / 2, f"{val:.1f}%", va="center", fontsize=9.2, fontweight=fw, color=col, fontname="Bahnschrift")

        for ax in (ax1, ax2):
            ax.set_facecolor("white")
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)
            ax.spines["left"].set_color("#D8D6D0")
            ax.spines["bottom"].set_color("#D8D6D0")
            ax.tick_params(colors=HEX_SLATE, labelsize=8.5)
        ax1.tick_params(axis="y", colors=HEX_OBSIDIAN, labelsize=9)
        ax2.tick_params(axis="y", labelleft=False)

    _export_chart_assets(_draw, (6.5, 4.1), "white", png_path, gif_path=gif_path, n_frames=42, frame_ms=40)


def _generate_fig2_calibration_deciles(
    eval_rep: dict[str, Any],
    png_path: Path,
    gif_path: Path | None = None,
) -> None:
    """Gráfico 2: Calibración OOT estilo Economist sin traslape de ejes y trazado continuo."""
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
        fig.subplots_adjust(left=0.12, right=0.88, top=0.88, bottom=0.15)

        bar_p = _ease_out_cubic(max(0.0, min(1.0, (progress - 0.52) / 0.38)))
        ax2.bar(
            deciles,
            sf_vals * bar_p,
            color="#FEF0A3",
            edgecolor=HEX_AMBER,
            linewidth=1.0,
            alpha=0.85,
            width=0.58,
            label="Casos Sobrefacturación (der.)",
            zorder=1,
        )
        ax2.set_ylabel("Casos Sobrefacturación", fontsize=9.2, color="#B45309", fontweight="bold", fontname="Segoe UI")
        ax2.set_ylim(0, y2_max)
        ax2.tick_params(axis="y", left=False, labelleft=False, right=True, labelright=True, colors="#B45309", labelsize=8.5)
        ax2.spines["top"].set_visible(False)
        ax2.spines["left"].set_visible(False)
        ax2.spines["right"].set_color("#E5D5B5")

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

        ax1.plot(xs_line, p_line, linewidth=2.4, color=HEX_INDIGO, label="Prob. predicha media (%)")
        ax1.plot(xs_pts, p_pts, linestyle="None", marker="o", markersize=5.5, markeredgecolor="white", markeredgewidth=1.0, color=HEX_INDIGO)
        ax1.plot(xs_line, r_line, linewidth=2.2, linestyle="--", color=HEX_TEAL, label="Incidencia real OOT (%)")
        ax1.plot(xs_pts, r_pts, linestyle="None", marker="s", markersize=5.0, markeredgecolor="white", markeredgewidth=1.0, color=HEX_TEAL)

        ax1.set_ylabel("Tasa de incidencia (%)", fontsize=9.2, color=HEX_OBSIDIAN, fontweight="bold", fontname="Segoe UI")
        ax1.set_xlim(0.4, 10.6)
        ax1.set_ylim(0, 48)
        ax1.tick_params(axis="y", left=True, labelleft=True, right=False, labelright=False, colors=HEX_OBSIDIAN, labelsize=8.5)
        ax1.tick_params(axis="x", colors=HEX_OBSIDIAN, labelsize=8.8)
        ax1.spines["top"].set_visible(False)
        ax1.spines["right"].set_visible(False)
        ax1.spines["left"].set_color("#D8D6D0")
        ax1.spines["bottom"].set_color("#D8D6D0")
        ax1.set_xticks(deciles)
        ax1.set_xlabel("Decil de riesgo predicho (1 = menor, 10 = mayor)", fontsize=9.2, color=HEX_SLATE, fontname="Segoe UI")
        ax1.grid(axis="y", alpha=0.20, linestyle=":")
        ax1.set_title("Calibración OOT y concentración en Decil 10", fontsize=11.0, fontweight="bold", color=HEX_OBSIDIAN, fontname="Segoe UI", pad=8)

        ann_alpha = max(0.0, min(1.0, (progress - 0.80) / 0.18))
        if ann_alpha > 0.01:
            ax2.annotate(
                f"{d10_sf}/{total_sf} (100%)\nen Decil 10",
                xy=(10, d10_sf * bar_p),
                xytext=(6.9, d10_sf * 0.84),
                arrowprops={"arrowstyle": "->", "color": HEX_OBSIDIAN, "lw": 1.2, "alpha": ann_alpha},
                fontsize=8.8,
                fontweight="bold",
                color=HEX_OBSIDIAN,
                fontname="Segoe UI",
                alpha=ann_alpha,
                bbox={"boxstyle": "round,pad=0.35", "facecolor": "#FFFDF2", "edgecolor": HEX_AMBER, "lw": 1.1, "alpha": ann_alpha},
            )

        lines1, labels1 = ax1.get_legend_handles_labels()
        lines2, labels2 = ax2.get_legend_handles_labels()
        ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", fontsize=8.3, frameon=False)

    _export_chart_assets(_draw, (6.5, 4.1), "white", png_path, gif_path=gif_path, n_frames=50, frame_ms=40)


def _generate_fig3_cierre_priorizacion(
    res_df: pd.DataFrame,
    png_path: Path,
    gif_path: Path | None = None,
) -> None:
    """Gráfico 3: Distribución del cierre Oct–Nov y desglose de causas críticas."""
    tiers = ["CRITICA", "ALTA", "MEDIA", "BAJA"]
    tier_labels = ["CRÍTICA", "ALTA", "MEDIA", "BAJA"]
    tier_counts = [int((res_df["nivel_prioridad"] == t).sum()) for t in tiers]
    tier_colors = [HEX_CORAL, HEX_AMBER, HEX_INDIGO, HEX_GRAY_BAR]
    total = len(res_df)
    max_cnt = max(tier_counts)

    ca = res_df[res_df["nivel_prioridad"].isin(["CRITICA", "ALTA"])]
    reason_meta = {
        "RECEPCION_INCOMPLETA": ("Recepción incompleta", HEX_INDIGO),
        "SOBREFACTURACION": ("Sobrefacturación", HEX_CORAL),
        "SOBREFACTURACION_Y_RECEPCION_INCOMPLETA": ("Sobrefact. + Rec. incompleta", HEX_CORAL),
        "FACTURADO_SIN_RECEPCION": ("Facturado sin recepción", HEX_AMBER),
        "DESCUADRE_CONTABLE": ("Descuadre contable", HEX_AMBER),
        "ANOMALIA_CALIDAD_DATO": ("Anomalía calidad de dato", HEX_SLATE),
    }
    rc = ca["razon_principal"].value_counts()
    r_labels = [reason_meta.get(str(k), (str(k), HEX_INDIGO))[0] for k in rc.index]
    r_colors = [reason_meta.get(str(k), (str(k), HEX_INDIGO))[1] for k in rc.index]
    r_vals = [int(v) for v in rc.values]
    y_pos = np.arange(len(r_labels))

    def _draw(fig: matplotlib.figure.Figure, progress: float) -> None:
        ax1 = fig.add_subplot(1, 2, 1)
        ax2 = fig.add_subplot(1, 2, 2)
        fig.subplots_adjust(left=0.07, right=0.98, top=0.86, bottom=0.14, wspace=0.46)

        ax1.axvspan(-0.42, 1.42, color="#FFF8D8", alpha=0.85, zorder=0)
        tier_scales = [_staggered_progress(progress, i, len(tiers), span=0.65) for i in range(len(tiers))]
        counts_cur = [cnt * sc for cnt, sc in zip(tier_counts, tier_scales)]
        bars1 = ax1.bar(tier_labels, counts_cur, color=tier_colors, width=0.52, zorder=2)
        ax1.set_xlim(-0.55, 3.55)
        ax1.set_ylim(0, max_cnt * 1.24)
        box_alpha = max(0.0, min(1.0, (progress - 0.62) / 0.30))
        if box_alpha > 0.01:
            ax1.text(
                0.5,
                max_cnt * 0.65,
                f"Foco prioritario:\n{len(ca):,} ({len(ca)/total*100:.1f}%)",
                ha="center",
                va="center",
                fontsize=9.2,
                fontweight="bold",
                color=HEX_OBSIDIAN,
                fontname="Segoe UI",
                alpha=box_alpha,
                bbox={"boxstyle": "round,pad=0.35", "facecolor": "white", "edgecolor": HEX_AMBER, "lw": 1.0, "alpha": box_alpha},
            )
        ax1.set_title(f"Niveles de prioridad en cierre (n = {total:,})", fontsize=11.0, fontweight="bold", color=HEX_OBSIDIAN, fontname="Segoe UI", pad=8)
        ax1.set_ylabel("Órdenes", fontsize=9.2, color=HEX_SLATE, fontname="Segoe UI")
        ax1.yaxis.set_major_locator(mticker.MultipleLocator(5000))
        ax1.yaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"{int(x / 1000)}k" if x >= 1000 else "0"))
        ax1.grid(axis="y", alpha=0.20, linestyle=":", zorder=1)
        for b, cnt, cur, sc in zip(bars1, tier_counts, counts_cur, tier_scales):
            if sc > 0.05:
                pct_cur = (cnt / total * 100.0) * sc
                ax1.text(
                    b.get_x() + b.get_width() / 2,
                    cur + max_cnt * 0.02,
                    f"{int(round(cur)):,}\n({pct_cur:.1f}%)",
                    ha="center",
                    va="bottom",
                    fontsize=8.8,
                    fontweight="bold",
                    color=HEX_OBSIDIAN,
                    fontname="Bahnschrift",
                )

        r_scales = [_staggered_progress(progress, j, len(r_vals), span=0.62) for j in range(len(r_vals))]
        r_cur = [v * sc for v, sc in zip(r_vals, r_scales)]
        bars2 = ax2.barh(y_pos, r_cur, color=r_colors, height=0.58)
        ax2.set_yticks(y_pos)
        ax2.set_yticklabels(r_labels, fontsize=9.2, color=HEX_OBSIDIAN, fontname="Segoe UI")
        ax2.invert_yaxis()
        ax2.set_xlim(0, max(r_vals) * 1.28)
        ax2.set_title(f"Causas dentro del foco CRÍTICA + ALTA (n = {len(ca):,})", fontsize=11.0, fontweight="bold", color=HEX_OBSIDIAN, fontname="Segoe UI", pad=8)
        ax2.grid(axis="x", alpha=0.20, linestyle=":")
        for b, v, cur, sc in zip(bars2, r_vals, r_cur, r_scales):
            if sc > 0.05:
                pct_r = (v / len(ca) * 100.0) * sc
                ax2.text(
                    cur + max(r_vals) * 0.018,
                    b.get_y() + b.get_height() / 2,
                    f"{int(round(cur)):,} ({pct_r:.1f}%)",
                    va="center",
                    fontsize=8.8,
                    fontweight="bold",
                    color=HEX_OBSIDIAN,
                    fontname="Bahnschrift",
                )

        for ax in (ax1, ax2):
            ax.set_facecolor("white")
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)
            ax.spines["left"].set_color("#D8D6D0")
            ax.spines["bottom"].set_color("#D8D6D0")
            ax.tick_params(colors=HEX_SLATE, labelsize=8.5)
        ax1.tick_params(axis="x", colors=HEX_OBSIDIAN, labelsize=9.2)
        ax2.tick_params(axis="y", colors=HEX_OBSIDIAN, labelsize=9.2)

    _export_chart_assets(_draw, (12.4, 3.15), "white", png_path, gif_path=gif_path, n_frames=45, frame_ms=40)


def _add_editorial_header(
    slide: Any,
    kicker: str,
    title_runs: list[tuple[str, str, float, RGBColor, bool]],
) -> None:
    """Agrega cinta multicolor Bancolombia, pastilla con tracking y titular bicolor."""
    _add_brand_ribbon(slide, vertical=False)
    pill = _add_rect(slide, 0.50, 0.22, 2.95, 0.28, OBSIDIAN, rounded=True, radius=0.50)
    tf_p = pill.text_frame
    tf_p.margin_left = Inches(0.08)
    tf_p.margin_right = Inches(0.08)
    tf_p.vertical_anchor = MSO_ANCHOR.MIDDLE
    p_k = tf_p.paragraphs[0]
    p_k.alignment = PP_ALIGN.CENTER
    rk = p_k.add_run()
    rk.text = kicker
    rk.font.name = "Bahnschrift"
    rk.font.size = Pt(9.0)
    rk.font.bold = True
    rk.font.color.rgb = YELLOW
    rk._r.get_or_add_rPr().set("spc", "110")

    _add_rich_textbox(slide, 0.50, 0.53, 12.33, 0.50, title_runs)
    _add_rect(slide, 0.50, 1.07, 12.33, 0.012, HAIRLINE_LIGHT)


def _add_footer(slide: Any, slide_num: int, dark: bool = False) -> None:
    """Agrega pie de página discreto y consistente."""
    txt_col = LIGHT_MUTED if dark else MUTED_SLATE
    _add_textbox(
        slide,
        0.50,
        7.14,
        9.50,
        0.24,
        text="Operación Centinela · Talento B Bancolombia 2027-1 · Santiago Jaramillo",
        font_size=8.8,
        color=txt_col,
    )
    _add_textbox(
        slide,
        11.20,
        7.14,
        1.63,
        0.24,
        text=f"{slide_num} / 5",
        font_name="Bahnschrift",
        font_size=9.5,
        color=YELLOW if dark else OBSIDIAN,
        bold=True,
        align=PP_ALIGN.RIGHT,
    )


def _extract_metric(text: str, pattern: str, default: str = "N/D") -> str:
    """Extrae un porcentaje o indicador de una cadena de explicación sin fallar."""
    m = re.search(pattern, text)
    return m.group(1) if m else default


def _format_compact_money(val: float, moneda: str) -> str:
    """Formatea valores monetarios grandes en millones compactos legibles."""
    if abs(val) >= 1_000_000:
        return f"${val / 1_000_000:,.1f} M {moneda}"
    return f"${val:,.0f} {moneda}"


def _build_slide_1(prs: Presentation, data: dict[str, Any], fig0_path: Path) -> None:
    """Diapositiva 1: Portada oscura estilo Keynote con trazo multicolor y anillo animado."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_slide_bg(slide, OBSIDIAN)
    seq = _SeqCounter()

    # Plano arquitectónico sutil a la izquierda (el anillo derecho conserva #2C2A29 exacto)
    _add_rect(slide, 0.14, 0.0, 7.62, 7.5, OBSIDIAN_LEFT)
    for row_idx in range(3):
        for col_idx in range(4):
            dot = slide.shapes.add_shape(
                MSO_SHAPE.OVAL,
                Inches(6.82 + col_idx * 0.15),
                Inches(0.50 + row_idx * 0.15),
                Inches(0.045),
                Inches(0.045),
            )
            dot.fill.solid()
            dot.fill.fore_color.rgb = DOT_DARK
            dot.line.fill.background()
            _disable_shadow(dot)

    _add_brand_ribbon(slide, vertical=True)

    pill = _add_card(
        slide,
        0.60,
        0.48,
        5.15,
        0.34,
        fill_color=DARK_CARD,
        border_color=HAIRLINE_DARK,
        border_pt=0.75,
        corner_in=0.17,
        shadow=False,
    )
    tf_p = pill.text_frame
    tf_p.vertical_anchor = MSO_ANCHOR.MIDDLE
    p0 = tf_p.paragraphs[0]
    p0.alignment = PP_ALIGN.CENTER
    r0 = p0.add_run()
    r0.text = "TALENTO B BANCOLOMBIA 2027-1  ·  CIENCIA DE DATOS"
    r0.font.name = "Bahnschrift"
    r0.font.size = Pt(9.5)
    r0.font.bold = True
    r0.font.color.rgb = YELLOW
    r0._r.get_or_add_rPr().set("spc", "110")

    _add_textbox(slide, 0.60, 1.02, 7.00, 0.90, text="Operación Centinela", font_size=48, color=WHITE, bold=True)
    accent_bar = _add_rect(slide, 0.60, 2.02, 2.15, 0.07, YELLOW, rounded=True, radius=0.50)
    _set_linear_gradient(accent_bar, YELLOW, TEAL, angle_deg=0.0)

    _add_rich_textbox(
        slide,
        0.60,
        2.28,
        6.95,
        1.05,
        runs=[
            ("¿Qué operaciones de compra deberían revisarse primero ", "Segoe UI", 18.5, IVORY, False),
            ("antes del cierre mensual", "Segoe UI", 18.5, SOFT_GOLD_TEXT, True),
            (" y por qué?", "Segoe UI", 18.5, IVORY, False),
        ],
    )

    author_pill = _add_card(
        slide,
        0.60,
        3.54,
        6.00,
        0.38,
        fill_color=DARK_CARD,
        border_color=HAIRLINE_DARK,
        border_pt=0.75,
        corner_in=0.19,
        shadow=False,
    )
    tf_a = author_pill.text_frame
    tf_a.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf_a.margin_left = Inches(0.14)
    pa = tf_a.paragraphs[0]
    pa.text = "Santiago Jaramillo  ·  DuckDB · SQL · Modelo Multinomial Híbrido"
    pa.font.name = "Segoe UI"
    pa.font.size = Pt(10.5)
    pa.font.color.rgb = LIGHT_MUTED

    pic = slide.shapes.add_picture(str(fig0_path), Inches(8.12), Inches(0.18), width=Inches(4.72))
    _tag_shape(pic, seq.tag("auto", 1, "fade", 50))

    res = data["res"]
    orp = data["orp"]
    ev = data["eval"]
    bench = data["bench"]
    ca_cnt = int(res["nivel_prioridad"].isin(["CRITICA", "ALTA"]).sum())
    alta_r = ev["oot_validation"]["models_comparison"]["hibrido_final"]["alta_severity_recall_at_10pct"] * 100.0
    orp_mm = orp["valor_factura"].sum() / 1e9

    kpis = [
        ("1,320,698", "Registros integrados", f"150,000 órdenes · 8 controles diff=0.0 ({bench['metadata']['total_elapsed_seconds']:.1f}s)", YELLOW),
        (f"{alta_r:.0f}%", "Captura Sev. Alta @10%", "100% sobrefacturación en decil 10 vs. 9.6% maestro", TEAL),
        (f"{ca_cnt:,}", "Foco CRÍTICA + ALTA", f"Solo {ca_cnt/len(res)*100:.1f}% del cierre (337 Críticas + 1,881 Altas)", CORAL),
        (f"{len(orp):,}", "Facturas sin orden", f"Control contable auxiliar por ${orp_mm:.2f} mil M COP (56 desc.)", WHITE),
    ]
    for idx, (val, lbl, det, accent) in enumerate(kpis):
        left = 0.60 + idx * 3.11
        delay = 200 + idx * 120
        step = idx + 2
        _add_card(
            slide,
            left,
            5.12,
            2.92,
            1.74,
            fill_color=DARK_CARD,
            border_color=HAIRLINE_DARK,
            border_pt=0.75,
            corner_in=0.14,
            shadow=False,
            name=seq.tag("auto", step, "ascend", delay),
        )
        _add_rect(slide, left + 0.18, 5.26, 0.52, 0.055, accent, rounded=True, radius=0.50, name=seq.tag("auto", step, "ascend", delay))
        _add_textbox(slide, left + 0.18, 5.36, 2.56, 0.52, text=val, font_name="Bahnschrift", font_size=30, color=accent, bold=True, name=seq.tag("auto", step, "ascend", delay))
        _add_textbox(slide, left + 0.18, 5.90, 2.56, 0.26, text=lbl, font_size=11.5, color=WHITE, bold=True, name=seq.tag("auto", step, "ascend", delay))
        _add_textbox(slide, left + 0.18, 6.19, 2.56, 0.54, text=det, font_size=9.2, color=LIGHT_MUTED, name=seq.tag("auto", step, "ascend", delay))

    _add_footer(slide, 1, dark=True)
    _set_notes(
        slide,
        "[0:00–0:45 · INICIO AUTOMÁTICO] Buenos días. En Operación Centinela integramos más de 1.32 millones de registros del proceso de compras para responder qué operaciones revisar primero antes del cierre mensual. En lugar de auditar al azar o depender de un maestro estático, nuestra solución concentra el 100% de las incidencias de severidad alta en apenas el 8.2% de las órdenes de cierre (2,218 casos Crítica y Alta), manteniendo diferencia contable exacta de 0.0 en 25 segundos de ejecución.",
    )


def _build_slide_2(prs: Presentation, data: dict[str, Any]) -> None:
    """Diapositiva 2: Grilla Bento 2x2+1 de hallazgos y bóveda oscura de reconciliación 0.0."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_slide_bg(slide, CANVAS_WARM)
    seq = _SeqCounter()
    _add_editorial_header(
        slide,
        "01 · CALIDAD E INTEGRACIÓN",
        [
            ("Integridad blindada: ", "Segoe UI", 21.5, OBSIDIAN, True),
            ("1.32M registros", "Segoe UI", 21.5, INDIGO, True),
            (" integrados con ", "Segoe UI", 21.5, OBSIDIAN, True),
            ("0.0", "Segoe UI", 21.5, TEAL, True),
            (" diferencia contable", "Segoe UI", 21.5, OBSIDIAN, True),
        ],
    )

    # Cinta superior del proceso con conector continuo
    _add_rect(slide, 1.50, 1.58, 10.30, 0.025, BORDER_GRAY, name=seq.tag("auto", 1, "fade", 20))
    flow = [
        ("01", "Fuentes Crudas", "10 CSV · 1.32M filas en texto", False),
        ("02", "Limpieza y PKs", "Llaves limpias · 1,051 PKs", False),
        ("03", "Pre-agregación", "CTEs sin deduplicar detalle", False),
        ("04", "ABT + Auxiliar", "150k órdenes + 1,200 sin OC", False),
        ("05", "8 Controles OK", "DECIMAL(38,4) diff = 0.0", True),
    ]
    for idx, (num, title, desc, is_final) in enumerate(flow):
        left = 0.50 + idx * 2.5125
        delay = 40 + idx * 90
        step = idx + 1
        bg = SOFT_MINT_CARD if is_final else WHITE
        brd = SOFT_MINT_BORDER if is_final else None
        _add_card(
            slide,
            left,
            1.20,
            2.28,
            0.80,
            fill_color=bg,
            border_color=brd,
            border_pt=0.9 if is_final else 0.6,
            corner_in=0.12,
            shadow=True,
            name=seq.tag("auto", step, "fade", delay),
        )
        badge_bg = TEAL if is_final else INDIGO
        circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(left + 0.12), Inches(1.32), Inches(0.28), Inches(0.28))
        circle.fill.solid()
        circle.fill.fore_color.rgb = badge_bg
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
        pb.font.size = Pt(9.0)
        pb.font.bold = True
        pb.font.color.rgb = WHITE

        _add_textbox(slide, left + 0.46, 1.32, 1.72, 0.26, text=title, font_size=10.5, color=OBSIDIAN, bold=True, name=seq.tag("auto", step, "fade", delay))
        _add_textbox(slide, left + 0.12, 1.65, 2.04, 0.28, text=desc, font_size=8.8, color=MUTED_SLATE, name=seq.tag("auto", step, "fade", delay))

    # Zona izquierda: grilla Bento 2x2 + franja de blindaje (Click 1)
    bento_findings = [
        ("18,243", "filas repetidas válidas", CORAL, "Detalle de facturas NO se deduplica", "Son líneas fraccionadas válidas: suman exactamente las 75,000 facturas (diff = 0.0). Sí se limpian 1,051 PKs en 4 tablas."),
        ("3,022", "facturas con descuadre", AMBER, "Descuadres contables reales", "1,647 facturas anuladas conservan saldo neto activo y 1,375 vigentes quedaron en cero tras reverso."),
        ("4", "anomalías preservadas", INDIGO, "Calidad de dato como señal", "Espacio en ' OC00000445' (+3 cruces), fecha inválida '2026-13-05', recepción -2.0 y P9999999 (51.6% inc.)."),
        ("3", "monedas · 0 TRM inventada", BLUE, "Materialidad comparable por moneda", "Cero discrepancias orden–factura; ratios adimensionales y percentil de valor dentro de COP, USD y EUR."),
    ]
    for idx, (stat, unit, col, f_title, f_desc) in enumerate(bento_findings):
        r_idx, c_idx = divmod(idx, 2)
        left = 0.50 + c_idx * 3.91
        top = 2.18 + r_idx * 1.90
        delay = idx * 80
        step = idx + 1
        _add_card(slide, left, top, 3.71, 1.76, fill_color=WHITE, corner_in=0.14, shadow=True, name=seq.tag("c1", step, "ascend", delay))
        _add_rect(slide, left + 0.20, top + 0.16, 0.46, 0.055, col, rounded=True, radius=0.50, name=seq.tag("c1", step, "ascend", delay))
        _add_rich_textbox(
            slide,
            left + 0.20,
            top + 0.24,
            3.32,
            0.40,
            runs=[
                (stat, "Bahnschrift", 22, col, True),
                (f"  {unit}", "Segoe UI", 9.5, MUTED_SLATE, True),
            ],
            name=seq.tag("c1", step, "ascend", delay),
        )
        _add_textbox(slide, left + 0.20, top + 0.68, 3.32, 0.26, text=f_title, font_size=10.5, color=OBSIDIAN, bold=True, name=seq.tag("c1", step, "ascend", delay))
        _add_textbox(slide, left + 0.20, top + 0.96, 3.32, 0.68, text=f_desc, font_size=9.0, color=MUTED_SLATE, name=seq.tag("c1", step, "ascend", delay))

    # Franja inferior de bloqueo anti-leakage (Click 1 paso 5)
    _add_card(
        slide,
        0.50,
        5.98,
        7.62,
        0.88,
        fill_color=SOFT_MINT_CARD,
        border_color=SOFT_MINT_BORDER,
        border_pt=0.9,
        corner_in=0.14,
        shadow=True,
        name=seq.tag("c1", 5, "ascend", 320),
    )
    seal = _add_rect(slide, 0.68, 6.23, 1.62, 0.38, TEAL, rounded=True, radius=0.50, name=seq.tag("c1", 5, "ascend", 320))
    tf_seal = seal.text_frame
    tf_seal.vertical_anchor = MSO_ANCHOR.MIDDLE
    ps_seal = tf_seal.paragraphs[0]
    ps_seal.text = "0% FUGA TEMPORAL"
    ps_seal.alignment = PP_ALIGN.CENTER
    ps_seal.font.name = "Bahnschrift"
    ps_seal.font.size = Pt(9.5)
    ps_seal.font.bold = True
    ps_seal.font.color.rgb = WHITE

    _add_textbox(slide, 2.46, 6.11, 5.48, 0.24, text="Bloqueo estricto desde SQL y pruebas negativas", font_size=10.5, color=OBSIDIAN, bold=True, name=seq.tag("c1", 5, "ascend", 320))
    _add_textbox(slide, 2.46, 6.37, 5.48, 0.36, text="Excluidos estado_gestion, fecha_cierre, fecha_extraccion (+10 a +30d) y fecha_carga_sistema.", font_size=9.0, color=MUTED_SLATE, name=seq.tag("c1", 5, "ascend", 320))

    # Bóveda oscura de reconciliación derecha (Click 2)
    _add_card(
        slide,
        8.32,
        2.18,
        4.51,
        4.68,
        fill_color=OBSIDIAN,
        gradient_end=OBSIDIAN_DEEP,
        gradient_angle=155.0,
        corner_in=0.16,
        shadow=True,
        name=seq.tag("c2", 1, "ascend", 0),
    )
    _add_rect(slide, 8.54, 2.34, 0.56, 0.055, TEAL, rounded=True, radius=0.50, name=seq.tag("c2", 1, "ascend", 0))
    _add_textbox(slide, 8.54, 2.40, 1.05, 0.62, text="0.0", font_name="Bahnschrift", font_size=36, color=TEAL, bold=True, name=seq.tag("c2", 1, "ascend", 0))
    _add_textbox(slide, 9.64, 2.46, 3.00, 0.26, text="Diferencia contable exacta", font_size=12.0, color=WHITE, bold=True, name=seq.tag("c2", 1, "ascend", 0))
    _add_textbox(slide, 9.64, 2.73, 3.00, 0.24, text="DECIMAL(38,4) · 8/8 controles aprobados", font_size=9.2, color=LIGHT_MUTED, name=seq.tag("c2", 1, "ascend", 0))
    _add_rect(slide, 8.54, 3.08, 4.07, 0.012, HAIRLINE_DARK, name=seq.tag("c2", 1, "ascend", 0))

    recon_items = [
        ("Unicidad por orden", "150,000 filas"),
        ("Valor pedido total", "$79.38 bill. (exacto)"),
        ("Cantidad pedida", "9,784,193 uds"),
        ("Cantidad recibida", "7,639,879 uds"),
        ("Facturación (73.8k + 1.2k)", "$14.30 bill. (75k fac.)"),
        ("Movimientos netos", "$13.67 bill. (83.8k)"),
    ]
    for idx, (r_lbl, r_val) in enumerate(recon_items):
        ry = 3.16 + idx * 0.44
        _add_textbox(slide, 8.54, ry + 0.06, 2.02, 0.26, text=r_lbl, font_size=9.5, color=IVORY, name=seq.tag("c2", 1, "ascend", 0))
        _add_textbox(slide, 10.52, ry + 0.06, 1.72, 0.26, text=r_val, font_name="Bahnschrift", font_size=10.0, color=WHITE, bold=True, align=PP_ALIGN.RIGHT, name=seq.tag("c2", 1, "ascend", 0))
        _add_textbox(slide, 12.28, ry + 0.05, 0.32, 0.26, text="✓", font_name="Bahnschrift", font_size=11.0, color=TEAL, bold=True, align=PP_ALIGN.RIGHT, name=seq.tag("c2", 1, "ascend", 0))
        if idx < len(recon_items) - 1:
            _add_rect(slide, 8.54, ry + 0.40, 4.07, 0.01, HAIRLINE_DARK, name=seq.tag("c2", 1, "ascend", 0))

    _add_card(
        slide,
        8.52,
        5.94,
        4.11,
        0.74,
        fill_color=DARK_GOLD_BG,
        border_color=AMBER,
        border_pt=0.8,
        corner_in=0.10,
        shadow=False,
        name=seq.tag("c2", 1, "ascend", 0),
    )
    _add_rich_textbox(
        slide,
        8.66,
        6.04,
        3.84,
        0.54,
        runs=[
            ("1,200 facturas sin orden ", "Segoe UI", 9.2, YELLOW, True),
            ("($24.85 mil M COP · 56 descuadres) aisladas en facturas_sin_orden.csv.", "Segoe UI", 9.0, IVORY, False),
        ],
        name=seq.tag("c2", 1, "ascend", 0),
    )

    _add_footer(slide, 2)
    _set_notes(
        slide,
        "[0:45–1:55] La prioridad número uno fue garantizar que los cruces no alteren cifras.\n"
        "[INICIO]: Diseñamos un pipeline SQL en DuckDB que lee en texto crudo y pre-agrega cada tabla hija antes de cruzar por id_orden.\n"
        "[CLICK 1]: Descubrimos cinco trampas clave: 18,243 filas repetidas en detalle_facturas NO deben deduplicarse porque suman exactamente las 75,000 facturas; identificamos 3,022 descuadres contables reales; preservamos anomalías como fechas inválidas o proveedores huérfanos como banderas; tratamos COP/USD/EUR sin TRM inventadas y bloqueamos toda fuga temporal.\n"
        "[CLICK 2]: Usando aritmética DECIMAL(38,4), los 8 controles concilian con 0.0 de diferencia, incluyendo las 1,200 facturas sin orden en un reporte auxiliar.",
    )


def _build_slide_3(prs: Presentation, data: dict[str, Any], fig1_path: Path, fig2_path: Path) -> None:
    """Diapositiva 3: Tarjetas flotantes de validación OOT y dock visual de ecuación híbrida."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_slide_bg(slide, CANVAS_WARM)
    seq = _SeqCounter()
    _add_editorial_header(
        slide,
        "02 · MODELADO Y VALIDACIÓN OOT",
        [
            ("El modelo híbrido captura ", "Segoe UI", 21.5, OBSIDIAN, True),
            ("100% de severidad alta", "Segoe UI", 21.5, TEAL, True),
            (" en el Top 10% (vs. 9.6% del maestro)", "Segoe UI", 21.5, OBSIDIAN, True),
        ],
    )

    _add_card(slide, 0.50, 1.22, 6.08, 4.06, fill_color=WHITE, corner_in=0.14, shadow=True, name=seq.tag("auto", 1, "fade", 50))
    _tag_shape(slide.shapes.add_picture(str(fig1_path), Inches(0.60), Inches(1.38), width=Inches(5.88)), seq.tag("auto", 1, "fade", 50))

    _add_card(slide, 6.75, 1.22, 6.08, 4.06, fill_color=WHITE, corner_in=0.14, shadow=True, name=seq.tag("auto", 2, "fade", 350))
    _tag_shape(slide.shapes.add_picture(str(fig2_path), Inches(6.85), Inches(1.38), width=Inches(5.88)), seq.tag("auto", 2, "fade", 350))

    ev = data["eval"]
    per_cls = ev["oot_validation"]["multinomial_per_class_oot"]

    # Dock oscuro unificado inferior (Click 1)
    _add_card(
        slide,
        0.50,
        5.44,
        12.33,
        1.48,
        fill_color=OBSIDIAN,
        gradient_end=OBSIDIAN_DEEP,
        gradient_angle=155.0,
        corner_in=0.16,
        shadow=True,
        name=seq.tag("c1", 1, "ascend", 0),
    )

    _add_textbox(
        slide,
        0.70,
        5.55,
        6.90,
        0.24,
        text="FÓRMULA HÍBRIDA EXPLICABLE [0 – 100]",
        font_name="Bahnschrift",
        font_size=9.0,
        color=YELLOW,
        bold=True,
        letter_spacing_pt=1.0,
        name=seq.tag("c1", 1, "ascend", 0),
    )

    tokens = [
        ("70·P(inc)", "Riesgo base", INDIGO),
        ("20·P(Sobre)", "Sev. alta", CORAL),
        ("8·P(Rec)", "Entregas", TEAL),
        ("Controles ≤15", "Contable/dato", AMBER),
        ("Valor ≤5", "Percentil", BLUE),
    ]
    for idx, (term, sub, accent) in enumerate(tokens):
        tx = 0.70 + idx * 1.41
        _add_card(
            slide,
            tx,
            5.86,
            1.21,
            0.88,
            fill_color=DARK_CARD,
            border_color=HAIRLINE_DARK,
            border_pt=0.65,
            corner_in=0.10,
            shadow=False,
            name=seq.tag("c1", 1, "ascend", 0),
        )
        _add_rect(slide, tx + 0.14, 5.96, 0.38, 0.045, accent, rounded=True, radius=0.50, name=seq.tag("c1", 1, "ascend", 0))
        _add_textbox(slide, tx + 0.06, 6.08, 1.09, 0.28, text=term, font_name="Bahnschrift", font_size=10.5, color=WHITE, bold=True, align=PP_ALIGN.CENTER, name=seq.tag("c1", 1, "ascend", 0))
        _add_textbox(slide, tx + 0.06, 6.41, 1.09, 0.24, text=sub, font_size=8.3, color=LIGHT_MUTED, align=PP_ALIGN.CENTER, name=seq.tag("c1", 1, "ascend", 0))
        if idx < len(tokens) - 1:
            _add_textbox(slide, tx + 1.21, 6.10, 0.20, 0.34, text="+", font_name="Bahnschrift", font_size=13, color=YELLOW, bold=True, align=PP_ALIGN.CENTER, name=seq.tag("c1", 1, "ascend", 0))

    _add_rect(slide, 7.75, 5.62, 0.012, 1.12, HAIRLINE_DARK, name=seq.tag("c1", 1, "ascend", 0))

    _add_textbox(
        slide,
        7.92,
        5.55,
        2.44,
        0.24,
        text="AUC OOT POR CLASE",
        font_name="Bahnschrift",
        font_size=9.0,
        color=YELLOW,
        bold=True,
        letter_spacing_pt=1.0,
        name=seq.tag("c1", 1, "ascend", 0),
    )

    cls_bars = [
        ("Sobrefacturación", float(per_cls["SOBREFACTURACION"]["roc_auc"]), CORAL),
        ("Rec. Incompleta", float(per_cls["RECEPCION_INCOMPLETA"]["roc_auc"]), TEAL),
        ("Registro Tardío", float(per_cls["REGISTRO_TARDIO"]["roc_auc"]), AMBER),
    ]
    for idx, (c_name, auc_val, c_col) in enumerate(cls_bars):
        ry = 5.84 + idx * 0.33
        _add_textbox(slide, 7.92, ry, 1.75, 0.20, text=c_name, font_size=8.8, color=IVORY, name=seq.tag("c1", 1, "ascend", 0))
        _add_textbox(slide, 9.72, ry, 0.64, 0.20, text=f"{auc_val:.3f}", font_name="Bahnschrift", font_size=9.2, color=WHITE, bold=True, align=PP_ALIGN.RIGHT, name=seq.tag("c1", 1, "ascend", 0))
        _add_rect(slide, 7.92, ry + 0.21, 2.44, 0.075, DARK_CARD, rounded=True, radius=0.50, name=seq.tag("c1", 1, "ascend", 0))
        _add_rect(slide, 7.92, ry + 0.21, max(0.20, 2.44 * auc_val), 0.075, c_col, rounded=True, radius=0.50, name=seq.tag("c1", 1, "ascend", 0))

    # Tarjeta derecha dorada oscura elegante (Click 1 paso 2)
    _add_card(
        slide,
        10.54,
        5.57,
        2.10,
        1.22,
        fill_color=DARK_GOLD_BG,
        border_color=AMBER,
        border_pt=0.75,
        corner_in=0.12,
        shadow=False,
        name=seq.tag("c1", 2, "zoom", 180),
    )
    _add_rect(slide, 10.70, 5.68, 0.48, 0.05, YELLOW, rounded=True, radius=0.50, name=seq.tag("c1", 2, "zoom", 180))
    _add_rich_textbox(
        slide,
        10.70,
        5.74,
        1.80,
        0.50,
        runs=[
            ("6.2× ", "Bahnschrift", 25, YELLOW, True),
            ("más rápido", "Segoe UI", 11.5, WHITE, True),
        ],
        name=seq.tag("c1", 2, "zoom", 180),
    )
    _add_textbox(
        slide,
        10.70,
        6.26,
        1.80,
        0.46,
        text=f"31.7s → {ev['metadata']['elapsed_seconds']:.1f}s (449 MB)\n29/84 cols + logsumexp",
        font_size=8.6,
        color=IVORY,
        name=seq.tag("c1", 2, "zoom", 180),
    )

    _add_footer(slide, 3)
    _set_notes(
        slide,
        "[1:55–3:00] Validamos estrictamente fuera de tiempo entrenando en Ene–Jul y evaluando a ciegas en Ago–Sep.\n"
        "[INICIO]: En el panel izquierdo, el riesgo del maestro funciona casi al azar (AUC 0.498 y 9.6% de severidad alta en Top 10%), mientras nuestro enfoque híbrido alcanza 100% de captura con 2.25x de lift. En secuencia, la curva de calibración de la derecha sigue casi exactamente la tasa real y concentra el 100% (398 de 398) de la sobrefacturación en el decil 10.\n"
        "[CLICK 1]: Elegimos Regresión Logística Multinomial L2 de 4 clases porque evita cancelar signos opuestos entre recepción incompleta y registro tardío, logra AUC 0.994 en sobrefacturación y 0.915 en recepción incompleta, y corre 6.2 veces más rápido tras optimizar la proyección columnar.",
    )


def _build_slide_4(prs: Presentation, data: dict[str, Any], fig3_path: Path) -> None:
    """Diapositiva 4: Priorización del cierre y 3 fichas dossier de auditoría."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_slide_bg(slide, CANVAS_WARM)
    seq = _SeqCounter()
    _add_editorial_header(
        slide,
        "03 · PRIORIZACIÓN DE CIERRE",
        [
            ("Revisando solo el ", "Segoe UI", 21.5, OBSIDIAN, True),
            ("8.2% del cierre", "Segoe UI", 21.5, CORAL, True),
            (" se atienden ", "Segoe UI", 21.5, OBSIDIAN, True),
            ("$1.02 billones COP", "Segoe UI", 21.5, INDIGO, True),
            (" y 337 críticos", "Segoe UI", 21.5, OBSIDIAN, True),
        ],
    )

    _add_card(slide, 0.50, 1.20, 12.33, 3.18, fill_color=WHITE, corner_in=0.14, shadow=True, name=seq.tag("auto", 1, "fade", 50))
    _tag_shape(slide.shapes.add_picture(str(fig3_path), Inches(0.62), Inches(1.25), width=Inches(12.09)), seq.tag("auto", 1, "fade", 50))

    res = data["res"]
    top_crit = res.iloc[0]
    top_desc = res[res["razon_principal"] == "DESCUADRE_CONTABLE"].iloc[0]
    anom = res[res["id_orden"] == "OC00000334"].iloc[0]

    reason_human = {
        "SOBREFACTURACION_Y_RECEPCION_INCOMPLETA": "Sobrefacturación y rec. incompleta",
        "DESCUADRE_CONTABLE": "Descuadre contable activo",
        "ANOMALIA_CALIDAD_DATO": "Anomalía de calidad en fecha",
    }

    cases = [
        (top_crit, CORAL, SOFT_CORAL_BG),
        (top_desc, AMBER, SOFT_YELLOW_BG),
        (anom, INDIGO, SOFT_BLUE_BG),
    ]

    for idx, (row, accent, action_bg) in enumerate(cases):
        left = 0.50 + idx * 4.21
        delay = idx * 160
        step = idx + 1

        _add_card(slide, left, 4.52, 3.91, 2.42, fill_color=WHITE, corner_in=0.14, shadow=True, name=seq.tag("c1", step, "ascend", delay))
        _add_rect(slide, left + 0.18, 4.62, 0.52, 0.05, accent, rounded=True, radius=0.50, name=seq.tag("c1", step, "ascend", delay))

        badge = _add_rect(slide, left + 0.18, 4.74, 1.50, 0.27, accent, rounded=True, radius=0.50, name=seq.tag("c1", step, "ascend", delay))
        tf_b = badge.text_frame
        tf_b.vertical_anchor = MSO_ANCHOR.MIDDLE
        pb = tf_b.paragraphs[0]
        pb.text = f"{row['puntaje_prioridad']:.1f} · {row['nivel_prioridad']}"
        pb.alignment = PP_ALIGN.CENTER
        pb.font.name = "Bahnschrift"
        pb.font.size = Pt(9.2)
        pb.font.bold = True
        pb.font.color.rgb = WHITE

        _add_textbox(
            slide,
            left + 1.80,
            4.76,
            1.93,
            0.24,
            text=f"Estado: {row['estado_orden']}",
            font_size=9.2,
            color=MUTED_SLATE,
            bold=True,
            align=PP_ALIGN.RIGHT,
            name=seq.tag("c1", step, "ascend", delay),
        )
        _add_textbox(
            slide,
            left + 0.18,
            5.07,
            1.72,
            0.32,
            text=str(row["id_orden"]),
            font_name="Bahnschrift",
            font_size=15.5,
            color=OBSIDIAN,
            bold=True,
            name=seq.tag("c1", step, "ascend", delay),
        )
        _add_textbox(
            slide,
            left + 1.84,
            5.10,
            1.89,
            0.28,
            text=_format_compact_money(float(row["valor_pedido_total"]), str(row["moneda"])),
            font_name="Bahnschrift",
            font_size=11.0,
            color=INDIGO,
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

        _add_textbox(slide, left + 0.18, 5.40, 3.55, 0.24, text=r_lbl, font_size=10.2, color=accent, bold=True, name=seq.tag("c1", step, "ascend", delay))

        third_chip = ("Facturado", fact_pct) if fact_pct != "0.0%" else ("Materialidad", f"P{pct_moneda}")
        mini_kpis = [
            ("Riesgo IA", f"{float(row['prob_incidencia']) * 100.0:.1f}%"),
            ("Recepción", recep_pct),
            third_chip,
        ]
        for k_idx, (m_lbl, m_val) in enumerate(mini_kpis):
            mx = left + 0.18 + k_idx * 1.21
            _add_card(
                slide,
                mx,
                5.70,
                1.13,
                0.56,
                fill_color=CANVAS_WARM,
                border_color=HAIRLINE_LIGHT,
                border_pt=0.6,
                corner_in=0.09,
                shadow=False,
                name=seq.tag("c1", step, "ascend", delay),
            )
            _add_textbox(slide, mx + 0.04, 5.74, 1.05, 0.18, text=m_lbl, font_size=8.0, color=MUTED_SLATE, align=PP_ALIGN.CENTER, name=seq.tag("c1", step, "ascend", delay))
            _add_textbox(slide, mx + 0.04, 5.95, 1.05, 0.26, text=m_val, font_name="Bahnschrift", font_size=10.8, color=OBSIDIAN, bold=True, align=PP_ALIGN.CENTER, name=seq.tag("c1", step, "ascend", delay))

        _add_card(slide, left + 0.18, 6.34, 3.55, 0.48, fill_color=action_bg, corner_in=0.09, shadow=False, name=seq.tag("c1", step, "ascend", delay))
        tb_act = _add_textbox(
            slide,
            left + 0.28,
            6.36,
            3.35,
            0.44,
            text=f"→ {act}.",
            font_size=8.8,
            color=OBSIDIAN,
            bold=True,
            name=seq.tag("c1", step, "ascend", delay),
        )
        tb_act.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE

    _add_footer(slide, 4)
    _set_notes(
        slide,
        "[3:00–4:05] Así se traduce el modelo en trabajo accionable para el equipo de cierre sobre las 27,184 órdenes vigentes.\n"
        "[INICIO]: En lugar de revisar todo el universo, enfocamos solo 2,218 órdenes Crítica y Alta (8.2% del volumen, equivalente a $1.02 billones COP más exposición en USD y EUR), dominadas por recepción incompleta y sobrefacturación.\n"
        "[CLICK 1]: Cada fila entrega explicación y acción inmediata en español: por ejemplo OC00021826 (puntaje 100) alerta sobrefacturación al 143% con recepción al 47.8%; OC00047048 expone descuadre contable activo; y OC00000334 captura la fecha inválida antes de cerrar.",
    )


def _build_slide_5(prs: Presentation) -> None:
    """Diapositiva 5: Gobierno, grilla IA menta/blanca y hoja de ruta estilo terminal."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_slide_bg(slide, CANVAS_WARM)
    seq = _SeqCounter()
    _add_editorial_header(
        slide,
        "04 · GOBIERNO, IA Y EVOLUCIÓN",
        [
            ("Solución lista para cierre mensual en ", "Segoe UI", 21.5, OBSIDIAN, True),
            ("9 segundos", "Segoe UI", 21.5, TEAL, True),
            (", auditable y con gobierno de IA", "Segoe UI", 21.5, OBSIDIAN, True),
        ],
    )

    # Panel izquierdo blanco elevado (Auto)
    _add_card(slide, 0.50, 1.22, 5.98, 3.58, fill_color=WHITE, corner_in=0.14, shadow=True, name=seq.tag("auto", 1, "fade", 100))
    _add_rect(slide, 0.72, 1.36, 0.50, 0.05, INDIGO, rounded=True, radius=0.50, name=seq.tag("auto", 1, "fade", 100))
    _add_textbox(slide, 0.72, 1.46, 5.50, 0.30, text="4 decisiones con el dueño funcional", font_size=13.5, color=OBSIDIAN, bold=True, name=seq.tag("auto", 1, "fade", 100))

    questions = [
        ("1", "TRM oficial de cierre", "Definir tasa oficial para consolidar COP (hoy ratios sin TRM inventada)."),
        ("2", "Cuentas que no admiten recepción", "Las 4 cuentas en 0 muestran ~78% con recepciones: validar regla contable."),
        ("3", "1,200 facturas sin orden ($24.85 mil M)", "Aisladas con 56 descuadres: confirmar gastos sin OC vs. error de captura."),
        ("4", "Umbral operativo del equipo", "Top 8.2% (2,218 OC) captura el 100% severo; calibrar según capacidad."),
    ]
    for idx, (num, q_title, q_desc) in enumerate(questions):
        qy = 1.90 + idx * 0.68
        circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.72), Inches(qy + 0.05), Inches(0.28), Inches(0.28))
        circle.fill.solid()
        circle.fill.fore_color.rgb = YELLOW
        circle.line.fill.background()
        _disable_shadow(circle)
        _tag_shape(circle, seq.tag("auto", 1, "fade", 100))
        tf_q = circle.text_frame
        tf_q.vertical_anchor = MSO_ANCHOR.MIDDLE
        pq = tf_q.paragraphs[0]
        pq.text = num
        pq.alignment = PP_ALIGN.CENTER
        pq.font.name = "Bahnschrift"
        pq.font.size = Pt(9.5)
        pq.font.bold = True
        pq.font.color.rgb = OBSIDIAN

        _add_textbox(slide, 1.12, qy, 5.15, 0.22, text=q_title, font_size=10.2, color=OBSIDIAN, bold=True, name=seq.tag("auto", 1, "fade", 100))
        _add_textbox(slide, 1.12, qy + 0.22, 5.15, 0.32, text=q_desc, font_size=8.9, color=MUTED_SLATE, name=seq.tag("auto", 1, "fade", 100))
        if idx < len(questions) - 1:
            _add_rect(slide, 0.72, qy + 0.60, 5.54, 0.01, HAIRLINE_LIGHT, name=seq.tag("auto", 1, "fade", 100))

    # Panel derecho menta suave con grilla blanca 2x2 (Click 1)
    _add_card(
        slide,
        6.75,
        1.22,
        6.08,
        3.58,
        fill_color=SOFT_MINT_CARD,
        border_color=SOFT_MINT_BORDER,
        border_pt=0.9,
        corner_in=0.14,
        shadow=True,
        name=seq.tag("c1", 1, "fade", 0),
    )
    _add_rect(slide, 6.99, 1.36, 0.50, 0.05, TEAL, rounded=True, radius=0.50, name=seq.tag("c1", 1, "fade", 0))
    _add_textbox(slide, 6.99, 1.46, 5.60, 0.30, text="Gobierno de IA y validación independiente", font_size=13.5, color=OBSIDIAN, bold=True, name=seq.tag("c1", 1, "fade", 0))

    ai_cards = [
        ("Par de código auditado", "IA aceleró módulos en DuckDB, SQL y SciPy; cada bloque fue auditado línea a línea.", INDIGO),
        ("0 deduplicación errónea", "Nuestra auditoría probó que detalle_facturas NO debe deduplicarse (diff = 0.0).", CORAL),
        ("Precisión DECIMAL(38,4)", "Detectada deriva float64 en 10^14 y corregida en SQL hasta diferencia exacta 0.0.", TEAL),
        ("15 pruebas pytest", "Unitarias, negativas anti-leakage, integración 1.32M, E2E y GIFs animados.", AMBER),
    ]
    for idx, (a_title, a_desc, a_col) in enumerate(ai_cards):
        r_idx, c_idx = divmod(idx, 2)
        mx = 6.99 + c_idx * 2.90
        my = 1.88 + r_idx * 1.42
        _add_card(
            slide,
            mx,
            my,
            2.70,
            1.28,
            fill_color=WHITE,
            border_color=SOFT_MINT_BORDER,
            border_pt=0.75,
            corner_in=0.11,
            shadow=False,
            name=seq.tag("c1", 1, "fade", 0),
        )
        _add_rect(slide, mx + 0.16, my + 0.14, 0.40, 0.045, a_col, rounded=True, radius=0.50, name=seq.tag("c1", 1, "fade", 0))
        _add_textbox(slide, mx + 0.16, my + 0.24, 2.38, 0.24, text=a_title, font_size=10.2, color=OBSIDIAN, bold=True, name=seq.tag("c1", 1, "fade", 0))
        _add_textbox(slide, mx + 0.16, my + 0.50, 2.38, 0.66, text=a_desc, font_size=8.8, color=MUTED_SLATE, name=seq.tag("c1", 1, "fade", 0))

    # Hoja de ruta oscura inferior con cápsula terminal (Click 2)
    _add_card(
        slide,
        0.50,
        4.98,
        12.33,
        1.96,
        fill_color=OBSIDIAN,
        gradient_end=OBSIDIAN_DEEP,
        gradient_angle=155.0,
        corner_in=0.16,
        shadow=True,
        name=seq.tag("c2", 1, "wipe", 0),
    )
    _add_textbox(
        slide,
        0.74,
        5.14,
        7.00,
        0.26,
        text="EVOLUCIÓN A OPERACIÓN MENSUAL RECURRENTE",
        font_name="Bahnschrift",
        font_size=10.0,
        color=YELLOW,
        bold=True,
        letter_spacing_pt=1.0,
        name=seq.tag("c2", 1, "wipe", 0),
    )

    term = _add_card(
        slide,
        8.08,
        5.10,
        4.52,
        0.34,
        fill_color=DARK_TERMINAL,
        border_color=HAIRLINE_DARK,
        border_pt=0.75,
        corner_in=0.17,
        shadow=False,
        name=seq.tag("c2", 1, "wipe", 0),
    )
    tf_t = term.text_frame
    tf_t.vertical_anchor = MSO_ANCHOR.MIDDLE
    pt = tf_t.paragraphs[0]
    pt.text = "$ python -m src.pipeline --skip-audit  ·  ~9.0s"
    pt.alignment = PP_ALIGN.CENTER
    pt.font.name = "Bahnschrift"
    pt.font.size = Pt(9.2)
    pt.font.bold = True
    pt.font.color.rgb = TEAL

    line_track = _add_rect(slide, 1.95, 5.79, 9.40, 0.04, YELLOW, rounded=True, radius=0.50, name=seq.tag("c2", 1, "wipe", 80))
    _set_linear_gradient(line_track, YELLOW, TEAL, angle_deg=0.0)

    roadmap = [
        ("D-5", "Alerta temprana", "Corrida preventiva (~9s) para anticipar sobrefacturación y entregas faltantes.", YELLOW, OBSIDIAN),
        ("D-2", "Corte de cierre", "Contratos de esquema, TRM oficial y reporte de facturas sin orden.", AMBER, WHITE),
        ("Cierre", "Feedback humano", "Registro de hallazgos reales en Crítica/Alta como nuevas etiquetas.", TEAL, WHITE),
        ("Mensual", "Monitoreo PSI", "Vigilancia de drift en ratios y reentrenamiento continuo del modelo.", WHITE, INDIGO),
    ]
    for idx, (tag, r_title, r_desc, p_bg, p_fg) in enumerate(roadmap):
        cx = 0.74 + idx * 3.04
        delay = 140 + idx * 100
        step = idx + 2
        pill = _add_rect(slide, cx + 0.85, 5.62, 1.05, 0.34, p_bg, rounded=True, radius=0.50, name=seq.tag("c2", step, "ascend", delay))
        tf_r = pill.text_frame
        tf_r.vertical_anchor = MSO_ANCHOR.MIDDLE
        pr = tf_r.paragraphs[0]
        pr.text = tag
        pr.alignment = PP_ALIGN.CENTER
        pr.font.name = "Bahnschrift"
        pr.font.size = Pt(10.0)
        pr.font.bold = True
        pr.font.color.rgb = p_fg

        _add_textbox(slide, cx, 6.03, 2.75, 0.24, text=r_title, font_size=10.8, color=WHITE, bold=True, align=PP_ALIGN.CENTER, name=seq.tag("c2", step, "ascend", delay))
        _add_textbox(slide, cx, 6.29, 2.75, 0.56, text=r_desc, font_size=8.8, color=LIGHT_MUTED, align=PP_ALIGN.CENTER, name=seq.tag("c2", step, "ascend", delay))

    _add_footer(slide, 5)
    _set_notes(
        slide,
        "[4:05–5:00] Cerramos con gobierno, transparencia y evolución operativa.\n"
        "[INICIO]: Documentamos cuatro preguntas clave al dueño funcional, empezando por la TRM oficial y la regla real de recepciones en cuentas con indicador en cero.\n"
        "[CLICK 1]: Usamos IA como par de programación, pero validamos críticamente cada sugerencia: evitamos deduplicar detalle_facturas, corregimos la deriva float64 con DECIMAL(38,4) y blindamos todo con 15 pruebas pytest.\n"
        "[CLICK 2]: Para operar mensualmente basta ejecutar el pipeline en D-5 y D-2 en ~9 segundos, incorporando contratos de esquema, retroalimentación de analistas y monitoreo de drift PSI. Muchas gracias.",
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
