"""Pruebas automatizadas para la generación de figuras y presentación (`src.reporting`)."""

from __future__ import annotations

import zipfile
from pathlib import Path

from PIL import Image
from pptx import Presentation

from src.config import DOCS_DIR, OUTPUTS_DIR
from src.reporting import generate_figures_and_presentation


def _has_real_outputs() -> bool:
    return (
        (DOCS_DIR / "audit_summary.json").exists()
        and (DOCS_DIR / "reconciliation_report.json").exists()
        and (DOCS_DIR / "model_evaluation.json").exists()
        and (DOCS_DIR / "pipeline_benchmark.json").exists()
        and (OUTPUTS_DIR / "resultado_priorizacion.csv").exists()
        and (OUTPUTS_DIR / "facturas_sin_orden.csv").exists()
    )


def test_generate_figures_and_five_slide_presentation(tmp_path: Path) -> None:
    if not _has_real_outputs():
        return

    fig_dir = tmp_path / "figures"
    deck_path = tmp_path / "Operacion_Centinela_Final.pptx"
    artifacts = generate_figures_and_presentation(
        docs_dir=DOCS_DIR,
        outputs_dir=OUTPUTS_DIR,
        figures_dir=fig_dir,
        pptx_path=deck_path,
        animated_charts=False,
    )

    for key in ("fig0", "fig1", "fig2", "fig3", "fig4", "pptx"):
        assert Path(artifacts[key]).exists(), f"Falta artefacto {key}"

    prs = Presentation(str(deck_path))
    assert len(prs.slides) == 5

    # Una visualización protagonista por diapositiva (5 figuras únicas)
    pic_counts: list[int] = []
    for idx, slide in enumerate(prs.slides, start=1):
        texts = [s.text_frame.text.strip() for s in slide.shapes if s.has_text_frame and s.text_frame.text.strip()]
        assert len(texts) >= 2, f"La diapositiva {idx} tiene pocos bloques de texto."
        notes = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        assert notes == "", f"La diapositiva {idx} no debe llevar guion incrustado en notas."
        anim_shapes = [s for s in slide.shapes if getattr(s, "name", "").startswith("anim|")]
        assert len(anim_shapes) >= 2, f"Faltan formas etiquetadas anim| en diapositiva {idx}."
        pic_counts.append(sum(1 for s in slide.shapes if s.shape_type == 13))

    assert pic_counts == [1, 1, 1, 1, 1]


def test_animated_gif_charts_embedded_and_non_looping(tmp_path: Path) -> None:
    if not _has_real_outputs():
        return

    fig_dir = tmp_path / "figures_anim"
    deck_path = tmp_path / "Operacion_Centinela_Anim.pptx"
    artifacts = generate_figures_and_presentation(
        docs_dir=DOCS_DIR,
        outputs_dir=OUTPUTS_DIR,
        figures_dir=fig_dir,
        pptx_path=deck_path,
        animated_charts=True,
    )

    for key in ("fig0_gif", "fig2_gif", "fig3_gif"):
        gif_path = Path(artifacts[key])
        assert gif_path.exists(), f"Falta GIF {key}"
        raw = gif_path.read_bytes()
        assert b"NETSCAPE2.0" not in raw, f"El GIF {key} no debe repetirse en bucle infinito."
        with Image.open(gif_path) as img:
            assert getattr(img, "n_frames", 1) >= 30, f"El GIF {key} necesita al menos 30 fotogramas."

    with zipfile.ZipFile(deck_path) as zf:
        media_gifs = [n for n in zf.namelist() if n.startswith("ppt/media/") and n.endswith(".gif")]
    assert len(media_gifs) == 3
