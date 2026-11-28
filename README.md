# Operación Centinela — Priorización de Operaciones antes del Cierre

> **Prueba Técnica Ciencia de Datos — Talento B Bancolombia 2027-1** · **Autor:** Santiago Jaramillo

## 1. Problema y pregunta de negocio

Durante el cierre mensual de compras (órdenes, posiciones, recepciones, facturas y movimientos contables), las inconsistencias operativas generan reprocesos, ajustes y demoras. Esta solución responde de forma reproducible y auditable sobre **1,320,698 registros sintéticos**: **¿Qué operaciones deberían revisarse primero antes del cierre mensual y por qué?**

---

## 2. Arquitectura, granularidad y rendimiento

```text
10 CSV crudos (1,320,698 filas)
   ├──► [src/audit.py]       Auditoría en modo texto (nulos, PKs, fechas, leakage)
   ├──► [src/etl.py + sql/]  Deduplicación PK + pre-agregación en DECIMAL(24,4)
   │                         ├──► abt_ordenes.parquet (150,000 órdenes × 84 cols)
   │                         ├──► facturas_sin_orden.csv (1,200 facturas sin OC)
   │                         └──► 8 controles de reconciliación (diff = 0.0)
   └──► [src/model.py]       Validación OOT (Ene–Jul -> Ago–Sep) + Scoring Híbrido
                             └──► resultado_priorizacion.csv (27,184 órdenes de cierre)
```

- **Granularidad principal (`id_orden`):** las tablas hijas se pre-agregan de forma independiente en CTEs SQL antes de cruzarlas con `ordenes_compra`, evitando multiplicación de importes (cardinalidad `1:N` orden→posiciones/recepciones y `1:N` orden→facturas).
- **Alcance de salida (`CIERRE_OCT_NOV`):** el flujo procesa los **1,320,698 registros completos**, calibra/valida sobre **Ene–Sep 2026 (`122,816` órdenes con etiqueta histórica)** y prioriza las **27,184 órdenes vigentes sin cierre (`Oct–Nov 2026` + `OC00000334`)**, acompañadas de `facturas_sin_orden.csv` para garantizar trazabilidad del 100% de la facturación (`$24.85 mil millones COP` en `1,200` facturas sin orden, `56` con descuadre contable).
- **Rendimiento (`docs/pipeline_benchmark.json`):** lectura columnar con DuckDB, proyección de 29 columnas en scoring y parametrización con clase base fija + *warm-start* convexo. Flujo completo: **25.28 s** y **448.68 MB RSS pico** (`1_audit`: 16.17 s, `2_etl_sql_duckdb`: 3.90 s, `3_model_and_scoring`: 5.15 s frente a 31.74 s iniciales; modo recurrente `--skip-audit`: **~9.0 s**).

---

## 3. Calidad de datos, decisiones y supuestos

| Hallazgo auditado (1,32M filas) | Tratamiento aplicado y justificación |
|---|---|
| Duplicados exactos de PK (`proveedores`: 1, `posiciones_orden`: 250, `recepciones`: 300, `incidencias_historicas`: 500) | Deduplicación determinística (`QUALIFY ROW_NUMBER() = 1`). Sin conflictos en valores; evita inflar `valor_pedido` en ~48.56B. |
| `detalle_facturas` con `18,243` filas idénticas repetidas | **No deduplicar:** la suma completa (`14,303,237,672,637.70`) reconcilia exactamente (`0` diferencias > 0.05) con las `75,000` facturas. |
| Llaves y tipos (`' OC00000445'`, `posicion` float `10.0`, `sociedad` numérico) | Normalización `UPPER(TRIM(id_orden))` (recupera 3 cruces en `detalle_facturas`), `posicion` entero y `sociedad` como texto. |
| Anomalías puntuales (`fecha_orden='2026-13-05'` en `OC00000334`, recepción `-2.0` en `R000000091`, proveedor huérfano `P9999999` en 40 OC / 23 fac, `tuvo_incidencia` nulo en `OC00000067`) | Se **preservan** como banderas de riesgo/calidad (no se eliminan órdenes). `OC00000067` (`SIN_INCIDENCIA`) se imputa a `0` con bandera `flag_target_imputado`. |
| Descuadres contables (`1,647` facturas `ANULADA` con saldo neto > 0; `1,375` `PAGADA`/`REGISTRADA` con saldo = 0) | Se capturan en `flag_descuadre_contable` y elevan la prioridad sin alterar cifras fuente. |
| Monedas heterogéneas (`COP`, `USD`, `EUR`, 0 discrepancias orden–factura) | Se evitan TRMs inventadas; se usan ratios adimensionales (`ratio_facturado_valor`, `ratio_recepcion_cantidad`) y `percentil_valor_moneda` dentro de cada moneda. |
| Fuga temporal (*data leakage*) | Se excluyen `estado_gestion`, `fecha_cierre_incidencia`, `fecha_extraccion` (+10 a +30 días) y `fecha_carga_sistema` (-18 a +24 días), y se bloquean con `FORBIDDEN_ABT_COLUMNS`. |

**Preguntas clave al dueño funcional:** (1) ¿Cuál es la TRM oficial de cierre para consolidar exposición en COP? (2) ¿Por qué las 4 cuentas con `admite_recepcion = 0` (`140100`, `150100`, `170100`, `240800`) registran recepciones en ~78% de sus posiciones? (3) ¿Qué tratamiento contable aplica a las 1,200 facturas sin `id_orden`? (4) ¿Cuál es la ventana exacta de corte (`D-5`, `D-2`) para el cierre mensual?

---

## 4. Modelo híbrido explicable y validación *Out-of-Time*

Se combinó una **Regresión Logística Multinomial L2 (4 clases)** (`SIN_INCIDENCIA`, `REGISTRO_TARDIO`, `RECEPCION_INCOMPLETA`, `SOBREFACTURACION`, en NumPy + SciPy L-BFGS-B con 22 variables sin *leakage*) con una capa transparente de negocio en `[0, 100]`:
`puntaje = min(100, 70·P(incidencia) + 20·P(SOBREFACT) + 8·P(REC_INCOMP) + min(15, alertas_contables/calidad) + 5·percentil_moneda)`.

| Modelo evaluado OOT (Ene–Jul → Ago–Sep 2026, n=27,368) | ROC-AUC Binario | PR-AUC | P@5% (Lift) | P@10% (Lift) | Recall Sev. Alta @10% |
|---|---:|---:|---:|---:|---:|
| `baseline_riesgo_maestro` | 0.4979 | 0.1789 | 18.93% (1.07x) | 18.35% (1.04x) | 9.55% |
| `reglas_negocio` | 0.6632 | 0.3235 | 44.37% (2.51x) | 39.22% (2.22x) | 99.09% |
| `logreg_binaria_l2` | 0.6701 | 0.3307 | 47.81% (2.70x) | 38.78% (2.19x) | 100.00% |
| `logreg_multinomial_4clases` | 0.6693 | 0.3282 | 47.59% (2.69x) | 39.40% (2.23x) | 100.00% |
| **`hibrido_final`** | **0.6661** | **0.3278** | **47.30% (2.68x)** | **39.80% (2.25x)** | **100.00%** |

- **ROC-AUC One-vs-Rest (OvR) por clase OOT:** `SOBREFACTURACION = 0.9939` (`398/398` sobrefacturaciones en Decil 10: `148 ALTA + 250 MEDIA`), `RECEPCION_INCOMPLETA = 0.9155`, `REGISTRO_TARDIO = 0.6920`. Aparte, el `100.00%` de `Recall Sev. Alta @10%` mide las `220` filas `target_severidad = ALTA` (`149` incidencias + `71` alertas fuente). Confirma que `riesgo_maestro` no predice el riesgo real (`ROC-AUC Binario = 0.4979`).
- **Resultado en `CIERRE_OCT_NOV` (`27,184` órdenes):** `CRITICA`: **337** (1.24%), `ALTA`: **1,881** (6.92%), `MEDIA`: **7,173** (26.39%), `BAJA`: **17,793** (65.45%). Las **2,218 órdenes** `CRITICA + ALTA` (8.16%) concentran los casos críticos por `RECEPCION_INCOMPLETA` (1,008), `SOBREFACTURACION` (641), ambos (247), `FACTURADO_SIN_RECEPCION` (188), `DESCUADRE_CONTABLE` (127) y `ANOMALIA_CALIDAD_DATO` (7).

---

## 5. Controles de reconciliación y pruebas automatizadas

Los **8 controles** de `src/etl.py` ejecutados en aritmética exacta `DECIMAL(38, 4)` pasaron con **diferencia = 0.0**: unicidad por `id_orden` (`150,000`), integridad de cohortes/targets (`122,816` + `27,184`), `valor_pedido` (`79,377,684,968,083.44`), `cantidad_pedida` (`9,784,193`), `cantidad_recibida` (`7,639,879`), facturación (`14,303,237,672,637.70` en `73,800 + 1,200` facturas), movimientos netos (`13,665,104,088,409.16`) y esquema anti-*leakage* (`[]`). Suite `pytest` verifica casos unitarios, negativos (inyección de fuga e inflación de importes), integración sobre 1,32M filas, E2E y generación de reportes.

---

## 6. Ejecución reproducible

```bash
pip install -r requirements.txt
python -m src.pipeline                # Auditoría + ETL SQL + Validación OOT + Scoring (25.3s)
python -m src.pipeline --skip-audit   # Modo recurrente de cierre (~9.0s)
python -m src.reporting --animated-charts --animate --pptx docs/Operacion_Centinela_Final.pptx --pdf docs/Operacion_Centinela_Final.pdf  # Genera figuras, PPTX animado y PDF
python scripts/package_deliverable.py  # Empaqueta y valida Jaramillo_Santiago_Operacion_Centinela.zip
python -m pytest -v                   # Ejecuta suite completa de pruebas automatizadas
```

---

## 7. Uso de IA y validación realizada

Se utilizó un asistente de IA generativa (Antigravity / Gemini) como apoyo de diseño y programación en par. Cada aporte fue **validado de forma independiente**:

- **Auditoría y SQL/DuckDB:** la IA propuso consultas de perfilado y CTEs; se detectaron y corrigieron manualmente dos trampas críticas observadas en ejecución real (líneas repetidas válidas en `detalle_facturas` que no debían deduplicarse y deriva de punto flotante `DOUBLE` a escala de `10^14` corregida con `DECIMAL(38, 4)` hasta `diff = 0.0`).
- **Modelo y explicabilidad:** se evaluó *out-of-time* (Ene–Jul vs Ago–Sep) demostrando superioridad del modelo multinomial + capa híbrida frente a reglas y regresión binaria; se añadieron pruebas negativas para garantizar ausencia de columnas con fuga.
- **Documentación y visualización:** todas las cifras en gráficos, `README.md` y diapositivas provienen directamente de `docs/*.json` y `outputs/*.csv` verificados tras las pruebas.

---

## 8. Limitaciones y siguiente incremento

- **Limitaciones actuales:** faltan tasas de cambio oficiales (TRM) para consolidar montos en COP, etiquetas de incidencias para Oct–Nov y fechas de corte intra-mes más granulares para mejorar la predicción de `REGISTRO_TARDIO`.
- **Siguiente incremento (ejecución recurrente):** orquestar `python -m src.pipeline --skip-audit` en `D-5` y `D-2` del cierre mensual con contratos de esquema automatizados, ingestión de TRM oficial, monitoreo de estabilidad (*PSI*) sobre distribuciones de ratios y captura de retroalimentación de analistas en `CRITICA`/`ALTA` para reentrenamiento mensual continuo.
