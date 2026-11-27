-- =============================================================================
-- Operación Centinela — Reporte auxiliar de Facturas sin Orden de Compra
-- Permite reconciliar el 100% de la facturación y movimientos contables
-- incluyendo facturas cuyas líneas carecen de id_orden asociado.
-- =============================================================================

CREATE OR REPLACE TABLE facturas_sin_orden AS
WITH facturas_con_orden AS (
    SELECT DISTINCT id_factura
    FROM raw_detalle_facturas
    WHERE id_orden IS NOT NULL AND TRIM(id_orden) != ''
),
lineas_huerfanas AS (
    SELECT
        id_factura,
        COUNT(*) AS n_lineas_sin_orden,
        SUM(CAST(valor_linea AS DECIMAL(24, 4))) AS suma_valor_lineas
    FROM raw_detalle_facturas
    WHERE id_orden IS NULL OR TRIM(id_orden) = ''
    GROUP BY 1
),
mov_agg AS (
    SELECT
        id_factura,
        SUM(CAST(importe AS DECIMAL(24, 4))) AS importe_contable_neto,
        COUNT(*) FILTER (WHERE UPPER(TRIM(tipo_movimiento)) = 'REVERSO') AS n_reversos,
        COUNT(*) FILTER (WHERE UPPER(TRIM(tipo_movimiento)) = 'RECONTABILIZACION') AS n_recontabilizaciones
    FROM raw_movimientos_contables
    GROUP BY 1
),
prov_dedup AS (
    SELECT DISTINCT UPPER(TRIM(id_proveedor)) AS id_proveedor
    FROM raw_proveedores
)
SELECT
    f.id_factura,
    UPPER(TRIM(f.id_proveedor)) AS id_proveedor,
    CASE WHEN p.id_proveedor IS NULL THEN 1 ELSE 0 END AS flag_proveedor_huerfano,
    UPPER(TRIM(f.moneda)) AS moneda,
    UPPER(TRIM(f.estado_factura)) AS estado_factura,
    TRY_CAST(f.fecha_documento AS DATE) AS fecha_documento,
    TRY_CAST(f.fecha_registro AS DATE) AS fecha_registro,
    CAST(f.valor_factura AS DOUBLE) AS valor_factura,
    COALESCE(l.n_lineas_sin_orden, 0) AS n_lineas_sin_orden,
    CAST(COALESCE(l.suma_valor_lineas, 0.0) AS DOUBLE) AS suma_valor_lineas,
    CAST(COALESCE(m.importe_contable_neto, 0.0) AS DOUBLE) AS importe_contable_neto,
    COALESCE(m.n_reversos, 0) AS n_reversos,
    COALESCE(m.n_recontabilizaciones, 0) AS n_recontabilizaciones,
    CASE
        WHEN (UPPER(TRIM(f.estado_factura)) = 'ANULADA' AND ABS(COALESCE(m.importe_contable_neto, 0.0)) > 0.05)
          OR (UPPER(TRIM(f.estado_factura)) != 'ANULADA' AND ABS(COALESCE(m.importe_contable_neto, 0.0)) <= 0.05)
        THEN 1 ELSE 0
    END AS flag_descuadre_contable
FROM raw_facturas f
LEFT JOIN facturas_con_orden fo
    ON f.id_factura = fo.id_factura
LEFT JOIN lineas_huerfanas l
    ON f.id_factura = l.id_factura
LEFT JOIN mov_agg m
    ON f.id_factura = m.id_factura
LEFT JOIN prov_dedup p
    ON UPPER(TRIM(f.id_proveedor)) = p.id_proveedor
WHERE fo.id_factura IS NULL
ORDER BY CAST(f.valor_factura AS DOUBLE) DESC, f.id_factura;
