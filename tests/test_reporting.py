"""Pruebas automatizadas para la generación de figuras y presentación (`src.reporting`)."""

from __future__ import annotations

from pathlib import Path

import pytest
from pptx import Presentation

from src.config import DOCS_DIR, OUTPUTS_DIR
from src.reporting import generate_figures_and_presentation


def test_generate_figures_and_five_slide_presentation(tmp_path: Path) -> None:
    """Verifica 4 gráficos PNG, 5 diapositivas, notas de orador y tags de animación."""
    required = [
        DOCS_DIR / "audit_summary.json",
        DOCS_DIR / "reconciliation_report.json",
        DOCS_DIR / "model_evaluation.json",
        DOCS_DIR / "pipeline_benchmark.json",
        OUTPUTS_DIR / "resultado_priorizacion.csv",
        OUTPUTS_DIR / "facturas_sin_orden.csv",
    ]
    if not all(p.exists() for p in required):
        pytest.skip("Reportes o salidas del pipeline no disponibles; ejecutar src.pipeline primero.")

    fig_dir = tmp_path / "figures"
    pptx_path = tmp_path / "deck.pptx"
    artifacts = generate_figures_and_presentation(
        docs_dir=DOCS_DIR,
        outputs_dir=OUTPUTS_DIR,
        figures_dir=fig_dir,
        pptx_path=pptx_path,
    )

    for key in ("fig0", "fig1", "fig2", "fig3", "pptx"):
        assert Path(artifacts[key]).exists()
        assert Path(artifacts[key]).stat().st_size > 0

    prs = Presentation(str(pptx_path))
    assert len(prs.slides) == 5

    for slide in prs.slides:
        texts = [
            shape.text_frame.text.strip()
            for shape in slide.shapes
            if shape.has_text_frame and shape.text_frame.text.strip()
        ]
        assert len(texts) >= 2
        assert slide.has_notes_slide
        assert len(slide.notes_slide.notes_text_frame.text.strip()) > 60
        anim_shapes = [sh for sh in slide.shapes if str(sh.name).startswith("anim|")]
        assert len(anim_shapes) >= 2

    # Las diapositivas 1, 3 y 4 deben incluir sus figuras incrustadas
    assert sum(1 for sh in prs.slides[0].shapes if sh.shape_type == 13) == 1
    assert sum(1 for sh in prs.slides[2].shapes if sh.shape_type == 13) == 2
    assert sum(1 for sh in prs.slides[3].shapes if sh.shape_type == 13) == 1
