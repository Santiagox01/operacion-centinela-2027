"""Configuración centralizada, rutas y metadatos de esquema para Operación Centinela."""

from pathlib import Path

# Rutas principales del proyecto
PROJECT_ROOT: Path = Path(__file__).resolve().parent.parent
DEFAULT_DATA_DIR: Path = PROJECT_ROOT / "Paquete_Candidatos" / "datos"
SQL_DIR: Path = PROJECT_ROOT / "sql"
DOCS_DIR: Path = PROJECT_ROOT / "docs"
OUTPUTS_DIR: Path = PROJECT_ROOT / "outputs"

# Las 10 tablas fuente esperadas en el paquete de candidatos (sin extensión .csv)
EXPECTED_TABLES: tuple[str, ...] = (
    "catalogo_cuentas",
    "detalle_facturas",
    "facturas",
    "incidencias_historicas",
    "movimientos_contables",
    "ordenes_compra",
    "posiciones_orden",
    "proveedores",
    "recepciones",
    "usuarios_areas",
)

# Llaves primarias declaradas en 02_Diccionario_Datos.xlsx
# detalle_facturas no posee llave primaria declarada (múltiples líneas por factura/posición).
TABLE_PRIMARY_KEYS: dict[str, tuple[str, ...]] = {
    "catalogo_cuentas": ("cuenta_contable",),
    "detalle_facturas": (),
    "facturas": ("id_factura",),
    "incidencias_historicas": ("id_orden",),
    "movimientos_contables": ("id_movimiento",),
    "ordenes_compra": ("id_orden",),
    "posiciones_orden": ("id_orden", "posicion"),
    "proveedores": ("id_proveedor",),
    "recepciones": ("id_recepcion",),
    "usuarios_areas": ("id_usuario",),
}

# Tablas que contienen id_orden para validar formato e integridad de cruce
TABLES_WITH_ID_ORDEN: tuple[str, ...] = (
    "ordenes_compra",
    "posiciones_orden",
    "recepciones",
    "detalle_facturas",
    "incidencias_historicas",
)

# Columnas tipo fecha que deben validarse como ISO YYYY-MM-DD
DATE_COLUMNS: tuple[tuple[str, str], ...] = (
    ("ordenes_compra", "fecha_orden"),
    ("posiciones_orden", "fecha_entrega_prevista"),
    ("recepciones", "fecha_recepcion"),
    ("facturas", "fecha_documento"),
    ("facturas", "fecha_registro"),
    ("facturas", "fecha_carga_sistema"),
    ("movimientos_contables", "fecha_contabilizacion"),
    ("movimientos_contables", "fecha_extraccion"),
    ("incidencias_historicas", "fecha_cierre_incidencia"),
    ("proveedores", "fecha_alta"),
)

# Columnas numéricas de cantidades e importes para detección de negativos y ceros
NUMERIC_COLUMNS: tuple[tuple[str, str], ...] = (
    ("posiciones_orden", "cantidad_pedida"),
    ("posiciones_orden", "valor_unitario"),
    ("posiciones_orden", "valor_posicion"),
    ("recepciones", "cantidad_recibida"),
    ("facturas", "valor_factura"),
    ("detalle_facturas", "valor_linea"),
    ("detalle_facturas", "cantidad_facturada"),
    ("movimientos_contables", "importe"),
)

# Columnas con riesgo documentado de fuga temporal (data leakage) si se usan como predictoras
LEAKAGE_COLUMNS: dict[str, tuple[str, ...]] = {
    "incidencias_historicas": (
        "tipo_incidencia",
        "severidad",
        "estado_gestion",
        "fecha_cierre_incidencia",
    ),
    "movimientos_contables": ("fecha_extraccion",),
    "facturas": ("fecha_carga_sistema",),
}

# Columnas estrictamente prohibidas en la tabla analítica (fuga temporal)
FORBIDDEN_ABT_COLUMNS: tuple[str, ...] = (
    "estado_gestion",
    "fecha_cierre_incidencia",
    "fecha_extraccion",
    "fecha_carga_sistema",
)

# Tolerancia numérica en moneda para validaciones de reconciliación (centavos)
RECONCILIATION_TOLERANCE: float = 0.05
