-- =============================================================================
-- Operación Centinela — Construcción de Tabla Analítica Base (ABT) a nivel Orden
-- Granularidad: 1 fila por id_orden normalizado (150,000 órdenes de compra)
-- Reglas clave:
--   1. Deduplicación determinística por PK declarada en maestros, posiciones,
--      recepciones e incidencias históricas.
--   2. NO deduplicar detalle_facturas (sus líneas idénticas suman valor_factura).
--   3. Pre-agregación independiente a nivel id_orden antes de cruzar para
--      garantizar cero duplicación de importes o cantidades.
--   4. Cero columnas con fuga temporal (anti-leakage estricto).
-- =============================================================================

CREATE OR REPLACE TABLE abt_ordenes AS
WITH ordenes_clean AS (
    SELECT
        UPPER(TRIM(id_orden)) AS id_orden,
        TRY_CAST(fecha_orden AS DATE) AS fecha_orden,
        UPPER(TRIM(id_proveedor)) AS id_proveedor,
        UPPER(TRIM(id_usuario_solicitante)) AS id_usuario_solicitante,
        UPPER(TRIM(moneda)) AS moneda,
        UPPER(TRIM(estado_orden)) AS estado_orden,
        TRIM(sociedad) AS sociedad,
        CASE WHEN id_orden != TRIM(id_orden) THEN 1 ELSE 0 END AS flag_id_orden_espacios,
        CASE WHEN TRY_CAST(fecha_orden AS DATE) IS NULL THEN 1 ELSE 0 END AS flag_fecha_orden_invalida,
        CASE
            WHEN TRY_CAST(fecha_orden AS DATE) IS NOT NULL
             AND TRY_CAST(fecha_orden AS DATE) < DATE '2026-10-01'
            THEN 'HISTORICO_ENE_SEP'
            ELSE 'CIERRE_OCT_NOV'
        END AS cohorte,
        strftime(TRY_CAST(fecha_orden AS DATE), '%Y-%m') AS anio_mes_orden,
        DATE_PART('day', TRY_CAST(fecha_orden AS DATE)) AS dia_mes_orden
    FROM raw_ordenes_compra
),
proveedores_clean AS (
    SELECT
        UPPER(TRIM(id_proveedor)) AS id_proveedor,
        TRIM(nombre_proveedor) AS nombre_proveedor,
        COALESCE(NULLIF(UPPER(TRIM(pais)), ''), 'DESCONOCIDO') AS pais_proveedor,
        CASE WHEN pais IS NULL OR TRIM(pais) = '' THEN 1 ELSE 0 END AS flag_pais_proveedor_nulo,
        UPPER(TRIM(segmento)) AS segmento_proveedor,
        TRY_CAST(fecha_alta AS DATE) AS fecha_alta_proveedor,
        UPPER(TRIM(estado)) AS estado_proveedor,
        UPPER(TRIM(riesgo_maestro)) AS riesgo_maestro
    FROM raw_proveedores
    QUALIFY ROW_NUMBER() OVER (
        PARTITION BY UPPER(TRIM(id_proveedor))
        ORDER BY fecha_alta, nombre_proveedor
    ) = 1
),
usuarios_clean AS (
    SELECT
        UPPER(TRIM(id_usuario)) AS id_usuario,
        TRIM(area_id) AS area_id,
        TRIM(area_nombre) AS area_nombre,
        UPPER(TRIM(nivel_experiencia)) AS nivel_experiencia,
        CAST(activo AS INTEGER) AS usuario_activo
    FROM raw_usuarios_areas
),
posiciones_dedup AS (
    SELECT
        UPPER(TRIM(id_orden)) AS id_orden,
        CAST(TRY_CAST(posicion AS DOUBLE) AS INTEGER) AS posicion,
        TRIM(cuenta_contable) AS cuenta_contable,
        CAST(cantidad_pedida AS DOUBLE) AS cantidad_pedida,
        CAST(valor_unitario AS DOUBLE) AS valor_unitario,
        CAST(valor_posicion AS DECIMAL(24, 4)) AS valor_posicion,
        TRIM(centro_costo) AS centro_costo,
        TRY_CAST(fecha_entrega_prevista AS DATE) AS fecha_entrega_prevista
    FROM raw_posiciones_orden
    QUALIFY ROW_NUMBER() OVER (
        PARTITION BY UPPER(TRIM(id_orden)), CAST(TRY_CAST(posicion AS DOUBLE) AS INTEGER)
        ORDER BY CAST(valor_posicion AS DECIMAL(24, 4)) DESC, cuenta_contable
    ) = 1
),
recepciones_dedup AS (
    SELECT
        UPPER(TRIM(id_recepcion)) AS id_recepcion,
        UPPER(TRIM(id_orden)) AS id_orden,
        CAST(TRY_CAST(posicion AS DOUBLE) AS INTEGER) AS posicion,
        TRY_CAST(fecha_recepcion AS DATE) AS fecha_recepcion,
        CAST(cantidad_recibida AS DOUBLE) AS cantidad_recibida,
        UPPER(TRIM(usuario_recepcion)) AS usuario_recepcion,
        CASE WHEN CAST(cantidad_recibida AS DOUBLE) < 0 THEN 1 ELSE 0 END AS flag_cantidad_negativa
    FROM raw_recepciones
    QUALIFY ROW_NUMBER() OVER (
        PARTITION BY UPPER(TRIM(id_recepcion))
        ORDER BY fecha_recepcion, cantidad_recibida DESC
    ) = 1
),
rec_por_posicion AS (
    SELECT
        id_orden,
        posicion,
        COUNT(*) AS n_recepciones_pos,
        SUM(cantidad_recibida) AS qty_recibida_pos,
        MIN(fecha_recepcion) AS min_fecha_rec_pos,
        MAX(fecha_recepcion) AS max_fecha_rec_pos,
        MAX(flag_cantidad_negativa) AS has_rec_negativa_pos
    FROM recepciones_dedup
    GROUP BY 1, 2
),
posiciones_enriquecidas AS (
    SELECT
        p.id_orden,
        p.posicion,
        p.cuenta_contable,
        p.cantidad_pedida,
        p.valor_unitario,
        p.valor_posicion,
        p.centro_costo,
        p.fecha_entrega_prevista,
        CAST(c.admite_recepcion AS INTEGER) AS admite_recepcion,
        COALESCE(r.n_recepciones_pos, 0) AS n_recepciones_pos,
        COALESCE(r.qty_recibida_pos, 0.0) AS qty_recibida_pos,
        r.min_fecha_rec_pos,
        r.max_fecha_rec_pos,
        COALESCE(r.has_rec_negativa_pos, 0) AS has_rec_negativa_pos
    FROM posiciones_dedup p
    LEFT JOIN raw_catalogo_cuentas c
        ON p.cuenta_contable = TRIM(c.cuenta_contable)
    LEFT JOIN rec_por_posicion r
        ON p.id_orden = r.id_orden AND p.posicion = r.posicion
),
agg_pos_rec_orden AS (
    SELECT
        id_orden,
        COUNT(*) AS n_posiciones,
        COUNT(DISTINCT cuenta_contable) AS n_cuentas_distintas,
        COUNT(DISTINCT centro_costo) AS n_centros_costo,
        SUM(cantidad_pedida) AS cantidad_pedida_total,
        SUM(valor_posicion) AS valor_pedido_total,
        SUM(n_recepciones_pos) AS n_recepciones_total,
        SUM(qty_recibida_pos) AS cantidad_recibida_total,
        SUM(CASE WHEN n_recepciones_pos = 0 THEN 1 ELSE 0 END) AS n_posiciones_sin_recepcion,
        SUM(CASE WHEN qty_recibida_pos < cantidad_pedida - 0.01 THEN 1 ELSE 0 END) AS n_posiciones_rec_incompleta,
        SUM(CASE WHEN qty_recibida_pos > cantidad_pedida + 0.01 THEN 1 ELSE 0 END) AS n_posiciones_sobre_recibida,
        SUM(CASE WHEN admite_recepcion = 0 AND n_recepciones_pos > 0 THEN 1 ELSE 0 END) AS n_posiciones_rec_no_admitida,
        MAX(has_rec_negativa_pos) AS flag_recepcion_negativa,
        MIN(fecha_entrega_prevista) AS min_fecha_entrega_prevista,
        MAX(fecha_entrega_prevista) AS max_fecha_entrega_prevista,
        MIN(min_fecha_rec_pos) AS min_fecha_recepcion,
        MAX(max_fecha_rec_pos) AS max_fecha_recepcion,
        MAX(DATE_DIFF('day', fecha_entrega_prevista, max_fecha_rec_pos)) AS max_dias_atraso_recepcion,
        AVG(DATE_DIFF('day', fecha_entrega_prevista, max_fecha_rec_pos)) AS avg_dias_atraso_recepcion
    FROM posiciones_enriquecidas
    GROUP BY 1
),
facturas_por_orden AS (
    SELECT
        UPPER(TRIM(d.id_orden)) AS id_orden,
        COUNT(DISTINCT d.id_factura) AS n_facturas,
        COUNT(*) AS n_lineas_facturadas,
        COUNT(DISTINCT CAST(TRY_CAST(d.posicion AS DOUBLE) AS INTEGER)) AS n_posiciones_facturadas,
        SUM(CAST(d.valor_linea AS DECIMAL(24, 4))) AS valor_facturado_total,
        SUM(CAST(d.cantidad_facturada AS DOUBLE)) AS cantidad_facturada_total,
        SUM(
            CASE
                WHEN UPPER(TRIM(f.estado_factura)) != 'ANULADA' THEN CAST(d.valor_linea AS DECIMAL(24, 4))
                ELSE CAST(0.0 AS DECIMAL(24, 4))
            END
        ) AS valor_facturado_vigente,
        COUNT(DISTINCT CASE WHEN UPPER(TRIM(f.estado_factura)) = 'PAGADA' THEN d.id_factura END) AS n_facturas_pagadas,
        COUNT(DISTINCT CASE WHEN UPPER(TRIM(f.estado_factura)) = 'REGISTRADA' THEN d.id_factura END) AS n_facturas_registradas,
        COUNT(DISTINCT CASE WHEN UPPER(TRIM(f.estado_factura)) = 'ANULADA' THEN d.id_factura END) AS n_facturas_anuladas,
        MIN(TRY_CAST(f.fecha_documento AS DATE)) AS min_fecha_doc_factura,
        MAX(TRY_CAST(f.fecha_documento AS DATE)) AS max_fecha_doc_factura,
        MAX(TRY_CAST(f.fecha_registro AS DATE)) AS max_fecha_reg_factura,
        MAX(
            DATE_DIFF('day', TRY_CAST(f.fecha_documento AS DATE), TRY_CAST(f.fecha_registro AS DATE))
        ) AS max_dias_doc_a_registro,
        COUNT(
            DISTINCT CASE
                WHEN strftime(TRY_CAST(f.fecha_documento AS DATE), '%Y-%m')
                  != strftime(TRY_CAST(f.fecha_registro AS DATE), '%Y-%m')
                THEN d.id_factura
            END
        ) AS n_facturas_cruce_mes_doc_reg
    FROM raw_detalle_facturas d
    INNER JOIN raw_facturas f
        ON d.id_factura = f.id_factura
    WHERE d.id_orden IS NOT NULL AND TRIM(d.id_orden) != ''
    GROUP BY 1
),
mov_por_factura AS (
    SELECT
        id_factura,
        SUM(CAST(importe AS DECIMAL(24, 4))) AS importe_neto_factura,
        COUNT(*) AS n_movimientos_fac,
        COUNT(*) FILTER (WHERE UPPER(TRIM(tipo_movimiento)) = 'REVERSO') AS n_reversos_fac,
        COUNT(*) FILTER (WHERE UPPER(TRIM(tipo_movimiento)) = 'RECONTABILIZACION') AS n_recontab_fac,
        MAX(TRY_CAST(fecha_contabilizacion AS DATE)) AS max_fecha_contab_fac
    FROM raw_movimientos_contables
    GROUP BY 1
),
movimientos_por_orden AS (
    SELECT
        d.id_orden,
        SUM(m.importe_neto_factura) AS importe_contable_neto_total,
        SUM(m.n_movimientos_fac) AS n_movimientos_contables,
        SUM(m.n_reversos_fac) AS n_reversos_contables,
        SUM(m.n_recontab_fac) AS n_recontabilizaciones,
        COUNT(*) FILTER (
            WHERE UPPER(TRIM(f.estado_factura)) = 'ANULADA'
              AND ABS(m.importe_neto_factura) > 0.05
        ) AS n_facturas_anulada_con_saldo,
        COUNT(*) FILTER (
            WHERE UPPER(TRIM(f.estado_factura)) != 'ANULADA'
              AND ABS(m.importe_neto_factura) <= 0.05
        ) AS n_facturas_vigente_saldo_cero,
        MAX(DATE_DIFF('day', TRY_CAST(f.fecha_registro AS DATE), m.max_fecha_contab_fac)) AS max_dias_reg_a_contab
    FROM (
        SELECT DISTINCT id_factura, UPPER(TRIM(id_orden)) AS id_orden
        FROM raw_detalle_facturas
        WHERE id_orden IS NOT NULL AND TRIM(id_orden) != ''
    ) d
    INNER JOIN raw_facturas f
        ON d.id_factura = f.id_factura
    INNER JOIN mov_por_factura m
        ON d.id_factura = m.id_factura
    GROUP BY 1
),
incidencias_clean AS (
    SELECT
        UPPER(TRIM(id_orden)) AS id_orden,
        COALESCE(TRY_CAST(TRY_CAST(tuvo_incidencia AS DOUBLE) AS INTEGER), 0) AS target_tuvo_incidencia,
        UPPER(TRIM(tipo_incidencia)) AS target_tipo_incidencia,
        UPPER(TRIM(severidad)) AS target_severidad,
        CASE
            WHEN tuvo_incidencia IS NULL OR TRIM(tuvo_incidencia) = '' THEN 1
            ELSE 0
        END AS flag_target_imputado
    FROM raw_incidencias_historicas
    QUALIFY ROW_NUMBER() OVER (
        PARTITION BY UPPER(TRIM(id_orden))
        ORDER BY tuvo_incidencia DESC NULLS LAST, tipo_incidencia
    ) = 1
)
SELECT
    o.id_orden,
    o.cohorte,
    o.fecha_orden,
    o.anio_mes_orden,
    o.dia_mes_orden,
    o.moneda,
    o.estado_orden,
    o.sociedad,
    o.id_proveedor,
    o.id_usuario_solicitante,
    -- Calidad y maestros de proveedor y usuario
    CASE WHEN p.id_proveedor IS NULL THEN 1 ELSE 0 END AS flag_proveedor_huerfano,
    COALESCE(p.pais_proveedor, 'DESCONOCIDO') AS pais_proveedor,
    COALESCE(p.flag_pais_proveedor_nulo, 0) AS flag_pais_proveedor_nulo,
    COALESCE(p.segmento_proveedor, 'DESCONOCIDO') AS segmento_proveedor,
    COALESCE(p.estado_proveedor, 'DESCONOCIDO') AS estado_proveedor,
    COALESCE(p.riesgo_maestro, 'DESCONOCIDO') AS riesgo_maestro,
    CASE WHEN p.estado_proveedor = 'BLOQUEADO' THEN 1 ELSE 0 END AS flag_proveedor_bloqueado,
    DATE_DIFF('day', p.fecha_alta_proveedor, o.fecha_orden) AS antiguedad_proveedor_dias,
    u.area_id,
    u.area_nombre,
    u.nivel_experiencia,
    u.usuario_activo,
    -- Banderas de calidad de orden y recepciones
    o.flag_id_orden_espacios,
    o.flag_fecha_orden_invalida,
    COALESCE(pr.flag_recepcion_negativa, 0) AS flag_recepcion_negativa,
    -- Métricas de posiciones y recepciones
    COALESCE(pr.n_posiciones, 0) AS n_posiciones,
    COALESCE(pr.n_cuentas_distintas, 0) AS n_cuentas_distintas,
    COALESCE(pr.n_centros_costo, 0) AS n_centros_costo,
    COALESCE(pr.cantidad_pedida_total, 0.0) AS cantidad_pedida_total,
    CAST(COALESCE(pr.valor_pedido_total, 0.0) AS DOUBLE) AS valor_pedido_total,
    PERCENT_RANK() OVER (
        PARTITION BY o.moneda
        ORDER BY COALESCE(pr.valor_pedido_total, 0.0)
    ) AS percentil_valor_moneda,
    COALESCE(pr.n_recepciones_total, 0) AS n_recepciones_total,
    COALESCE(pr.cantidad_recibida_total, 0.0) AS cantidad_recibida_total,
    COALESCE(pr.n_posiciones_sin_recepcion, 0) AS n_posiciones_sin_recepcion,
    COALESCE(pr.n_posiciones_rec_incompleta, 0) AS n_posiciones_rec_incompleta,
    COALESCE(pr.n_posiciones_sobre_recibida, 0) AS n_posiciones_sobre_recibida,
    COALESCE(pr.n_posiciones_rec_no_admitida, 0) AS n_posiciones_rec_no_admitida,
    pr.min_fecha_entrega_prevista,
    pr.max_fecha_entrega_prevista,
    pr.min_fecha_recepcion,
    pr.max_fecha_recepcion,
    pr.max_dias_atraso_recepcion,
    pr.avg_dias_atraso_recepcion,
    DATE_DIFF('day', o.fecha_orden, pr.max_fecha_recepcion) AS dias_orden_a_ultima_recepcion,
    -- Métricas de facturación
    COALESCE(fo.n_facturas, 0) AS n_facturas,
    COALESCE(fo.n_lineas_facturadas, 0) AS n_lineas_facturadas,
    COALESCE(fo.n_posiciones_facturadas, 0) AS n_posiciones_facturadas,
    CAST(COALESCE(fo.valor_facturado_total, 0.0) AS DOUBLE) AS valor_facturado_total,
    CAST(COALESCE(fo.valor_facturado_vigente, 0.0) AS DOUBLE) AS valor_facturado_vigente,
    COALESCE(fo.cantidad_facturada_total, 0.0) AS cantidad_facturada_total,
    COALESCE(fo.n_facturas_pagadas, 0) AS n_facturas_pagadas,
    COALESCE(fo.n_facturas_registradas, 0) AS n_facturas_registradas,
    COALESCE(fo.n_facturas_anuladas, 0) AS n_facturas_anuladas,
    fo.min_fecha_doc_factura,
    fo.max_fecha_doc_factura,
    fo.max_fecha_reg_factura,
    fo.max_dias_doc_a_registro,
    COALESCE(fo.n_facturas_cruce_mes_doc_reg, 0) AS n_facturas_cruce_mes_doc_reg,
    DATE_DIFF('day', o.fecha_orden, fo.max_fecha_reg_factura) AS dias_orden_a_ultima_factura_reg,
    -- Métricas de movimientos contables
    CAST(COALESCE(mo.importe_contable_neto_total, 0.0) AS DOUBLE) AS importe_contable_neto_total,
    COALESCE(mo.n_movimientos_contables, 0) AS n_movimientos_contables,
    COALESCE(mo.n_reversos_contables, 0) AS n_reversos_contables,
    COALESCE(mo.n_recontabilizaciones, 0) AS n_recontabilizaciones,
    COALESCE(mo.n_facturas_anulada_con_saldo, 0) AS n_facturas_anulada_con_saldo,
    COALESCE(mo.n_facturas_vigente_saldo_cero, 0) AS n_facturas_vigente_saldo_cero,
    mo.max_dias_reg_a_contab,
    -- Ratios adimensionales (comparables entre COP, USD y EUR)
    COALESCE(pr.cantidad_recibida_total, 0.0) / NULLIF(pr.cantidad_pedida_total, 0.0) AS ratio_recepcion_cantidad,
    COALESCE(fo.valor_facturado_total, 0.0) / NULLIF(pr.valor_pedido_total, 0.0) AS ratio_facturado_valor,
    COALESCE(fo.valor_facturado_vigente, 0.0) / NULLIF(pr.valor_pedido_total, 0.0) AS ratio_facturado_vigente_valor,
    COALESCE(fo.cantidad_facturada_total, 0.0) / NULLIF(pr.cantidad_pedida_total, 0.0) AS ratio_facturado_cantidad,
    CASE
        WHEN COALESCE(pr.cantidad_recibida_total, 0.0) > 0
        THEN COALESCE(fo.cantidad_facturada_total, 0.0) / pr.cantidad_recibida_total
        ELSE NULL
    END AS ratio_facturado_vs_recibido_qty,
    CAST(COALESCE(pr.n_posiciones_rec_incompleta, 0) AS DOUBLE)
        / NULLIF(CAST(pr.n_posiciones AS DOUBLE), 0.0) AS pct_posiciones_incompletas,
    -- Banderas operativas de riesgo y control
    CASE WHEN COALESCE(pr.n_recepciones_total, 0) = 0 THEN 1 ELSE 0 END AS flag_sin_recepcion,
    CASE
        WHEN COALESCE(pr.n_posiciones_rec_incompleta, 0) > 0
          OR COALESCE(pr.cantidad_recibida_total, 0.0) < COALESCE(pr.cantidad_pedida_total, 0.0) - 0.01
        THEN 1 ELSE 0
    END AS flag_recepcion_incompleta,
    CASE WHEN COALESCE(fo.n_facturas, 0) > 0 THEN 1 ELSE 0 END AS flag_con_factura,
    CASE
        WHEN COALESCE(fo.valor_facturado_vigente, 0.0) > 0.05
         AND COALESCE(pr.cantidad_recibida_total, 0.0) <= 0.01
        THEN 1 ELSE 0
    END AS flag_facturado_sin_recepcion,
    CASE
        WHEN COALESCE(pr.valor_pedido_total, 0.0) > 0
         AND COALESCE(fo.valor_facturado_total, 0.0) > pr.valor_pedido_total * 1.001
        THEN 1 ELSE 0
    END AS flag_sobrefacturacion_valor,
    CASE
        WHEN COALESCE(fo.cantidad_facturada_total, 0.0) > COALESCE(pr.cantidad_pedida_total, 0.0) + 0.01
        THEN 1 ELSE 0
    END AS flag_sobrefacturacion_cantidad,
    CASE
        WHEN COALESCE(mo.n_facturas_anulada_con_saldo, 0) > 0
          OR COALESCE(mo.n_facturas_vigente_saldo_cero, 0) > 0
        THEN 1 ELSE 0
    END AS flag_descuadre_contable,
    CASE
        WHEN o.fecha_orden IS NOT NULL
         AND pr.max_fecha_recepcion IS NOT NULL
         AND strftime(o.fecha_orden, '%Y-%m') != strftime(pr.max_fecha_recepcion, '%Y-%m')
        THEN 1 ELSE 0
    END AS flag_recepcion_mes_distinto,
    -- Etiquetas históricas (NULL para cohorte CIERRE_OCT_NOV)
    i.target_tuvo_incidencia,
    i.target_tipo_incidencia,
    i.target_severidad,
    COALESCE(i.flag_target_imputado, 0) AS flag_target_imputado
FROM ordenes_clean o
LEFT JOIN proveedores_clean p
    ON o.id_proveedor = p.id_proveedor
LEFT JOIN usuarios_clean u
    ON o.id_usuario_solicitante = u.id_usuario
LEFT JOIN agg_pos_rec_orden pr
    ON o.id_orden = pr.id_orden
LEFT JOIN facturas_por_orden fo
    ON o.id_orden = fo.id_orden
LEFT JOIN movimientos_por_orden mo
    ON o.id_orden = mo.id_orden
LEFT JOIN incidencias_clean i
    ON o.id_orden = i.id_orden;
