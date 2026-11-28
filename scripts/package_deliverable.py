"""Empaquetador y validador oficial del entregable Operación Centinela (Paso 7)."""

from __future__ import annotations

import csv
import sys
import tempfile
import zipfile
from pathlib import Path

from pptx import Presentation

PROJECT_ROOT = Path(__file__).resolve().parent.parent
ZIP_NAME = "Jaramillo_Santiago_Operacion_Centinela.zip"

REQUIRED_PRIORIZACION_COLS = (
    "id_orden",
    "puntaje_prioridad",
    "nivel_prioridad",
    "razon_principal",
    "explicacion_para_negocio",
    "fecha_generacion",
)

FORBIDDEN_SUBSTRINGS = (
    "Paquete_Candidatos",
    "__pycache__",
    ".pyc",
    ".pyo",
    ".pytest_cache",
    ".ipynb_checkpoints",
    "abt_ordenes.parquet",
    "docs/renders/",
    "Presentacion_Operacion_Centinela",
    "Operacion_Centinela_Ejecutiva",
    "~$",
)


def _collect_deliverable_files(root: Path) -> list[Path]:
    """Recopila únicamente los entregables requeridos según el enunciado."""
    candidates: list[Path] = [
        root / "README.md",
        root / "requirements.txt",
        root / ".gitignore",
        root / "notebooks" / "01_exploracion_y_validacion.ipynb",
        root / "scripts" / "animate_presentation.ps1",
        root / "scripts" / "package_deliverable.py",
        root / "outputs" / "resultado_priorizacion.csv",
        root / "outputs" / "facturas_sin_orden.csv",
        root / "docs" / "Operacion_Centinela_Final.pptx",
        root / "docs" / "Operacion_Centinela_Final.pdf",
        root / "docs" / "audit_summary.json",
        root / "docs" / "reconciliation_report.json",
        root / "docs" / "model_evaluation.json",
        root / "docs" / "pipeline_benchmark.json",
    ]
    candidates.extend(sorted((root / "src").glob("*.py")))
    candidates.extend(sorted((root / "sql").glob("*.sql")))
    candidates.extend(sorted((root / "tests").glob("*.py")))
    candidates.extend(sorted((root / "docs" / "figures").glob("*.png")))
    candidates.extend(sorted((root / "docs" / "figures").glob("*.gif")))

    missing = [p for p in candidates if not p.is_file()]
    if missing:
        raise FileNotFoundError(f"Faltan archivos obligatorios para empaquetar: {missing}")

    seen: set[Path] = set()
    ordered: list[Path] = []
    for path in candidates:
        resolved = path.resolve()
        if resolved not in seen:
            seen.add(resolved)
            ordered.append(path)
    return ordered


def _validate_extracted_package(extract_root: Path) -> None:
    """Valida integridad del ZIP descomprimido sin residuos ni guion en notas."""
    all_rel = [
        p.relative_to(extract_root).as_posix()
        for p in extract_root.rglob("*")
        if p.is_file()
    ]
    for rel in all_rel:
        for bad in FORBIDDEN_SUBSTRINGS:
            if bad in rel:
                raise AssertionError(f"Archivo no permitido dentro del ZIP: {rel}")

    res_csv = extract_root / "outputs" / "resultado_priorizacion.csv"
    with res_csv.open(encoding="utf-8-sig", newline="") as fh:
        reader = csv.DictReader(fh)
        cols = reader.fieldnames or []
        for col in REQUIRED_PRIORIZACION_COLS:
            if col not in cols:
                raise AssertionError(f"Falta columna mínima {col} en resultado_priorizacion.csv")
        n_res = sum(1 for _ in reader)
    if n_res != 27184:
        raise AssertionError(f"Se esperaban 27.184 filas en resultado_priorizacion.csv, halladas {n_res}")

    fac_csv = extract_root / "outputs" / "facturas_sin_orden.csv"
    with fac_csv.open(encoding="utf-8-sig", newline="") as fh:
        n_fac = sum(1 for _ in csv.DictReader(fh))
    if n_fac != 1200:
        raise AssertionError(f"Se esperaban 1.200 filas en facturas_sin_orden.csv, halladas {n_fac}")

    pptx_path = extract_root / "docs" / "Operacion_Centinela_Final.pptx"
    prs = Presentation(str(pptx_path))
    if len(prs.slides) != 5:
        raise AssertionError(f"La presentación debe tener 5 diapositivas, tiene {len(prs.slides)}")
    for idx, slide in enumerate(prs.slides, start=1):
        notes = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        if notes:
            raise AssertionError(f"La diapositiva {idx} conserva texto en notas del orador.")


def build_and_verify_zip(root: Path = PROJECT_ROOT) -> Path:
    """Construye `Jaramillo_Santiago_Operacion_Centinela.zip` y verifica su contenido al extraerlo."""
    files = _collect_deliverable_files(root)
    zip_path = root / ZIP_NAME
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        for file_path in files:
            arcname = file_path.relative_to(root).as_posix()
            zf.write(file_path, arcname=arcname)

    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_path = Path(tmp_dir)
        with zipfile.ZipFile(zip_path, "r") as zf:
            zf.extractall(tmp_path)
            names = zf.namelist()
        _validate_extracted_package(tmp_path)

    size_mb = zip_path.stat().st_size / (1024 * 1024)
    print(f"ZIP generado y validado: {zip_path} ({len(names)} archivos, {size_mb:.2f} MB)")
    return zip_path


if __name__ == "__main__":
    build_and_verify_zip()
    sys.exit(0)
