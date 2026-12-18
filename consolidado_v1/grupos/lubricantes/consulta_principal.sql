-- =============================================================================
-- CONSULTA PRINCIPAL · LUBRICANTES
--
-- Consulta NORMAL: se puede copiar y ejecutar tal cual en pgAdmin (solo lectura).
-- Una fila por ítem con los datos tal como vienen de las tablas (SIN cálculos: los cálculos están en
-- formulas.sql, en esta misma carpeta). Cada grupo de producto tiene su propia consulta: aquí se
-- agregan o quitan columnas de origen. Lubricantes no tiene RIN, SERIE ni ANCHO (son de llantas) y tiene sus
-- datos propios (APLICACION ... ESTRATEGIA PRODUCCION). Cada nombre de columna (AS "...") va UNA sola vez:
-- si se repite, las fórmulas dan error ("column reference ... is ambiguous").
--
-- QUÉ ÍTEMS ENTRAN: el WHERE del final. Cada condición (unidas con AND) sale como una tarjeta de
-- "Filtros fijos" en la ventana y como un paso del embudo de la pestaña Filtros, en el mismo orden.
-- Para otro grupo de producto solo se cambia el WHERE (por ejemplo b.dit_grupo IN ('LUBRICANTES')).
--
-- Las columnas que empiezan con "_" son auxiliares: se usan en las fórmulas pero no se muestran.
-- Tablas (todas se leen tal como están en el DWH; las actualiza el botón "Actualizar todo" o el DDMRP.bat):
--   b  = core.dim_item                 datos del ítem, costos y precio
--   p  = core.ddmrp_proveedor_item     proveedor 1 y 2
--   t  = core.ddmrp_medidas_top        TOP
--   f  = core.ddmrp_abc                CLASIF. PARETO (si el ítem está en 2 líneas, la mejor: A < B < C < D)
--   v  = core.vw_ddmrp_ventas          ventas (vista: se calcula al momento con los últimos 365 / 90 días)
--   i  = core.ddmrp_inventario         días con inventario
--   s  = core.ddmrp_bodegas            stock en bodegas
--   e  = core.vw_ddmrp_trans_ped       tránsitos, pedidos y backorders
--   vp = core.ddmrp_ventas_picos       CV, ADU sin picos y ADU con picos
--   dl = DLT del proveedor del ítem    (core.vw_ddmrp_item_proveedor + dlt_proveedor)
--   ik = DLT de IKONIX por marca       (marca -> proveedor; la misma lista que MARCA_PROVEEDOR_IKONIX
--                                       de tablas_resumen\ddmrp_proveedor_item.py: si cambia allá, cambiarla aquí)
-- =============================================================================
WITH dlt_proveedor AS (            -- DLT de cada proveedor (solo proveedores con DLT > 0)
    SELECT ddmrp_empresa                          AS empresa,
           ddmrp_codigo_proveedor                 AS cod_proveedor,
           ROUND(AVG(ddmrp_dlt_max)::numeric, 2)  AS dlt_max,     -- todos los tiempos (incluye backorder)
           ROUND(AVG(ddmrp_dlt_min)::numeric, 2)  AS dlt_min      -- sin el tiempo de backorder
    FROM core.ddmrp_proveedores_dlt
    WHERE ddmrp_dlt_max > 0
    GROUP BY ddmrp_empresa, ddmrp_codigo_proveedor
)
SELECT
    -- datos del ítem
    b.dit_empresa                                         AS "EMPRESA",
    b.dit_codigo                                          AS "CODIGO_ITEM",
    b.dit_codigoproveedor                                 AS "CODIGO PROVEEDOR",
    p.cod_prov1                                           AS "COD. PROV1",
    p.nom_prov1                                           AS "PROV1",
    p.cod_prov2                                           AS "COD. PROV2",
    p.nom_prov2                                           AS "PROV2",
    b.dit_nombre                                          AS "DESCRIPCION",
    b.dit_grupo                                           AS "GRUPO",
    b.dit_propiedad                                       AS "PROPIEDAD",
    b.dit_nombrefabricante                                AS "MARCA",
    b.dit_codigobarras                                    AS "BARRAS",
    b.dit_disenio                                         AS "DISEÑO",
    -- datos propios de lubricantes
    b.dit_aplicacion                                      AS "APLICACION",
    b.dit_uom                                             AS "UoM",
    b.dit_volumen_oum                                     AS "VOLUMEN UoM",
    b.dit_galones                                         AS "GALONES",
    b.dit_clase                                           AS "CLASE",
    b.dit_sae                                             AS "SAE",
    b.dit_isovg                                           AS "ISOVG",
    b.dit_api                                             AS "API",
    b.dit_acea                                            AS "ACEA",
    b.dit_jaso                                            AS "JASO",
    b.dit_iso_din                                         AS "ISO_DIN",
    b.dit_empaque                                         AS "EMPAQUE",
    b.dit_unidades_por_pallet                             AS "UNIDADES PALLET",
    b.dit_unidades_por_caja                               AS "UNIDADES CAJA",
    b.dit_clasificacion                                   AS "CLASIFICACION",
    b.dit_estrategia_produccion                           AS "ESTRATEGIA PRODUCCION",
    b.dit_antiguedad                                      AS "ANT.",
    COALESCE(t.top, 'NO')                                 AS "TOP",
    COALESCE(NULLIF(TRIM(f.segmento_final), ''), 'D')        AS "CLASIF. PARETO",     -- sin clasificación = D
    b.dit_activo                                          AS "ACTIVO",
    b.dit_compra                                          AS "ARTICULO_COMPRA",
    -- ventas
    COALESCE(v."365D", 0)::numeric                        AS "UN (#) - AÑO",
    COALESCE(v.max_cantidad_anio, 0)::numeric             AS "PICO ULT. AÑO X FACTURA",
    COALESCE(v.supera_umbral, 'NO')                       AS "DIF. MAX AÑO vs TOT. AÑO",
    COALESCE(v."90D", 0)::numeric                         AS "UN (#) - 90D",
    COALESCE(v."MES", 0)::numeric                         AS "UNIDADES MES ACTUAL",
    v.ultima_venta                                        AS "ULTIMA VENTA",
    -- días con inventario (antes de la homologación y del mínimo de 1 día: ver fórmulas)
    COALESCE(i.ddmrp_stock_inv_1anio, 0)::numeric         AS "DIAS INV 1 AÑO",
    COALESCE(i."ddmrp_stock_inv_90D", 0)::numeric         AS "DIAS INV 90D",
    -- stock, tránsitos, pedidos y backorders
    s.sum::numeric                                        AS "EN STOCK",
    (COALESCE(e."Transito15D", 0) + COALESCE(e."Transito30D", 0)
     + COALESCE(e."Transito45D", 0) + COALESCE(e."Transito>45D", 0))::numeric AS "TRANSITOS TOTAL",
    e."Transito15D"::numeric                              AS "TRANSITO 15D",
    e."Transito30D"::numeric                              AS "TRANSITO 30D",
    e."Transito45D"::numeric                              AS "TRANSITO 45D",
    e."Transito>45D"::numeric                             AS "TRANSITO >45D",
    e.pedido::numeric                                     AS "PEDIDOS",
    e."Pedidos15D"::numeric                               AS "Pedidos15D",
    e."Pedidos30D"::numeric                               AS "Pedidos30D",
    e."Pedidos45D"::numeric                               AS "Pedidos45D",
    e."Pedidos>45D"::numeric                              AS "Pedidos>45D",
    e."Backorder"::numeric                                AS "BACKORDERS",
    e."Backorder15D"::numeric                             AS "Backorders_15D",
    e."Backorder30D"::numeric                             AS "Backorders_30D",
    e."Backorder>30D"::numeric                            AS "Backorders>30D",
    -- costos y precio (antes de la homologación: ver fórmulas)
    ROUND(COALESCE(b.dit_ultimofob, 0), 2)                AS "ULTIMO FOB",
    ROUND(COALESCE(b.dit_costopromedio, 0), 2)            AS "COSTO PROM",
    ROUND(COALESCE(b.dit_ultimocosto, 0), 2)              AS "ULT. COSTO",
    ROUND(COALESCE(b.dit_listaprecios_a, 0), 2)           AS "P. LISTA",
    b.dit_ultingreso                                      AS "ULTIMA COMPRA",
    -- auxiliares (no se muestran)
    COALESCE(ik.dlt_max, dl.dlt_max)                      AS "_DLT MAX PROVEEDOR",
    COALESCE(ik.dlt_min, dl.dlt_min)                      AS "_DLT MIN PROVEEDOR",
    vp.desviacion_estandar                                AS "_CV",
    (vp.hev_codigoitem IS NOT NULL)                       AS "_EN VENTAS PICOS",
    vp."ADU_SIN_PICOS"                                    AS "_ADU SIN PICOS",
    vp."ADU_CON_PICOS"                                    AS "_ADU CON PICOS"
FROM core.dim_item b
LEFT JOIN core.ddmrp_proveedor_item p ON p.empresa = b.dit_empresa AND p.codigo_item = b.dit_codigo
LEFT JOIN core.ddmrp_medidas_top    t ON t.dit_empresa = b.dit_empresa AND t.dit_codigo = b.dit_codigo
LEFT JOIN (SELECT empresa, codigo_item, MIN(segmento_final) AS segmento_final
           FROM core.ddmrp_abc GROUP BY empresa, codigo_item
          )                         f ON f.empresa = b.dit_empresa AND f.codigo_item = b.dit_codigo
LEFT JOIN core.vw_ddmrp_ventas      v ON v.hev_empresa = b.dit_empresa AND v.hev_codigoitem = b.dit_codigo
LEFT JOIN core.ddmrp_inventario     i ON i.ddmpr_empresa = b.dit_empresa AND i.ddmrp_item = b.dit_identificador
LEFT JOIN core.ddmrp_bodegas        s ON s.empresa = b.dit_empresa AND s.codigo = b.dit_codigo
LEFT JOIN core.vw_ddmrp_trans_ped   e ON e.dit_empresa = b.dit_empresa AND e.dit_codigo = b.dit_codigo
LEFT JOIN (SELECT DISTINCT hev_empresa, hev_codigoitem, desviacion_estandar, "ADU_SIN_PICOS", "ADU_CON_PICOS"
           FROM core.ddmrp_ventas_picos
          )                         vp ON vp.hev_empresa = b.dit_empresa AND vp.hev_codigoitem = b.dit_codigo
LEFT JOIN (SELECT ip.empresa, ip.codigoitem,
                  ROUND(AVG(pr.dlt_max), 2) AS dlt_max, ROUND(AVG(pr.dlt_min), 2) AS dlt_min
           FROM core.vw_ddmrp_item_proveedor ip
           JOIN dlt_proveedor pr ON pr.empresa = ip.empresa AND pr.cod_proveedor = ip.heim_codigoproveedor
           GROUP BY ip.empresa, ip.codigoitem
          )                         dl ON dl.empresa = b.dit_empresa AND dl.codigoitem = b.dit_codigo
LEFT JOIN (SELECT m.marca, pr.dlt_max, pr.dlt_min
           FROM (VALUES ('UYUSTOOLS', 'P2222222222002'),
                        ('DONGCHENG', 'P9999999999994'),
                        ('SATA',      'P9999999999993')) AS m(marca, cod_proveedor)
           JOIN dlt_proveedor pr ON pr.empresa = 'IKONIX' AND pr.cod_proveedor = m.cod_proveedor
          )                         ik ON b.dit_empresa = 'IKONIX' AND UPPER(TRIM(b.dit_nombrefabricante)) = ik.marca
WHERE b.dit_activo = 'SI'
  AND b.dit_compra = 'Y'
  AND b.dit_grupo IN ('LUBRICANTES');
