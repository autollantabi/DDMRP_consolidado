# Documentación técnica – DDMRP Consolidado v1 (Grupo Vii)

> Actualizada al **11/12/2026**, a partir del código actual de `consolidado_v1\`.
> La misma información está en **`DOCUMENTACION_DDMRP.html`** y **`DOCUMENTACION_DDMRP.pdf`** (se generan desde este archivo).
> El proceso anterior (`master_llantas.py`, mensualizado, consolidado y `DDMRP.bat`) se quitó el 11/12/2026;
> su documentación vieja quedó en `Documents\Scripts\DDMRP\documentacion\`.

---

## Índice

1. [En un minuto](#1-en-un-minuto)
2. [Las dos carpetas](#2-las-dos-carpetas)
3. [Instalar y ejecutar](#3-instalar-y-ejecutar)
4. [Archivos](#4-archivos)
5. [Flujo de los datos](#5-flujo-de-los-datos)
6. [Grupos de producto (pestañas)](#6-grupos-de-producto-pestañas)
7. [Lógica de empresas (quién importa y quién comercializa)](#7-lógica-de-empresas-quién-importa-y-quién-comercializa)
8. [Fórmulas paso a paso](#8-fórmulas-paso-a-paso)
9. [La ventana (escritorio y web)](#9-la-ventana-escritorio-y-web)
10. [Excel: exportar y validación](#10-excel-exportar-y-validación)
11. [Tiempos DLT](#11-tiempos-dlt)
12. [Tablas resumen ("Actualizar todo")](#12-tablas-resumen-actualizar-todo)
13. [Parámetros](#13-parámetros)
14. [¿Dónde cambio…?](#14-dónde-cambio)
15. [Pendientes y observaciones](#15-pendientes-y-observaciones)

---

## 1. En un minuto

Programa con ventana (escritorio y web) que hace **todos los cálculos del DDMRP** del Excel *Reporte de Pedidos
Consolidado (final, revisado 12-11-2026)*, en **una sola consulta SQL por grupo de producto**, y los muestra en una
pestaña por grupo: **LLANTAS**, **LUBRICANTES** y **HERRAMIENTAS**.

- Los cálculos son de **solo lectura**: no crean ni cambian tablas propias en el DWH.
- Solo dos botones escriben en el DWH: **⟳ Actualizar todo** (corre las 7 tablas resumen) y **⏱ Tiempos DLT**
  (solo al presionar *Guardar en el DWH*).
- Las fórmulas están en `grupos\<grupo>\formulas.sql` (63 fórmulas en 13 pasos, iguales en los 3 grupos).

| Dato | Valor (lectura del 11/12/2026) |
|---|---|
| Ítems LLANTAS | 5,786 (LLANTAS y LLANTAS MOTO) |
| Ítems LUBRICANTES | 368 |
| Ítems HERRAMIENTAS | 2,476 |
| Empresas | AUTOLLANTA · MAXXIMUNDO · STOX · IKONIX · AUTOMAX |
| Ventana de análisis | 365 días, y 90 días para la demanda reciente |

---

## 2. Las dos carpetas

| Carpeta | Para qué |
|---|---|
| `Documents\Scripts\DDMRP\DDMRP_consolidado` | **Local (trabajo).** Aquí se hacen todos los cambios. |
| `Documents\GitHub\DDMRP_consolidado` | **Repositorio** (GitHub `autollantabi/DDMRP_consolidado`). Se copia desde la local cuando los cambios están listos; el commit se hace en GitHub Desktop. |
| `Documents\Scripts\DDMRP` (raíz) | `REPORTES DDMRP\` (los Excel exportados) y carpetas del proceso anterior sin uso. El proceso anterior (`master_llantas.py`, `llantas_mes.py`, `ddmrp_consolidado.py`, los `export_excel_*.py` y `DDMRP.bat`) y sus tablas `core.ddmrp_llantas`, `core.ddmrp_llantas_mes` y `core.ddmrp_llantas_consolidado` se quitaron el 11/12/2026 (siguen en el historial de git y en la copia de la base de ese día). |

**No se suben a GitHub** (están en `.gitignore`):

- `consolidado_v1\conection\config.py`: usuarios y contraseñas. En GitHub va solo `config_example.py`.
- `REPORTES DDMRP\`: los Excel que se van generando. Es **solo local**: el programa los guarda en
  `C:\Users\plituma\Documents\Scripts\DDMRP\REPORTES DDMRP\DD-MM-AAAA\`.
- `logs\`, `__pycache__\`, `.venv\` / `venv\`.

---

## 3. Instalar y ejecutar

1. Python 3.13 y las librerías de `requirements.txt`:

```
python -m pip install -r requirements.txt
```

| Librería | Para qué |
|---|---|
| pandas · numpy | tablas y cálculos en memoria |
| psycopg2 | conexión al DWH (PostgreSQL) |
| hdbcli | conexión a SAP HANA (tabla resumen `ddmrp_bodega`) |
| openpyxl | Exportar a Excel y Excel de validación |
| PySide6-Essentials | ventana de escritorio |

2. Conexión: copiar `consolidado_v1\conection\config_example.py` como `config.py` y poner los datos reales
   (`POSTGRES` y `HANA`).

3. Ejecutar:

```
C:\Users\plituma\Documents\Scripts\.venv\Scripts\python.exe consolidado_v1\ddmrp_consolidado_v1.py     (escritorio)
C:\Users\plituma\Documents\Scripts\.venv\Scripts\python.exe consolidado_v1\ddmrp_v1_web.py             (web: http://localhost:8050)
C:\Users\plituma\Documents\Scripts\.venv\Scripts\python.exe consolidado_v1\ddmrp_v1_tablas_resumen.py  (solo las tablas resumen)
```

La versión web solo se abre en este computador (`HOST = 127.0.0.1`). Si se cambia una fórmula o una columna,
cambia en las dos versiones (usan los mismos archivos).

---

## 4. Archivos

| Archivo | Qué tiene |
|---|---|
| `ddmrp_consolidado_v1.py` | **Se ejecuta este.** Lista de grupos (`GRUPOS_PRODUCTO`), lectura de datos y programa. |
| `grupos\<grupo>\grupo.py` | Nombre, columnas del reporte en orden, nombres de encabezado, grupos de columnas, ocultas, colores de fila, indicadores, filtros de la ventana, fórmulas del Excel de validación (`FORMULAS_EXCEL_VALIDACION`) y la hoja LÓGICA EMPRESAS (`LOGICA_EMPRESAS`). |
| `grupos\<grupo>\consulta_principal.sql` | Datos de origen del grupo, **sin cálculos**. Consulta normal: se puede ejecutar tal cual en pgAdmin. **Su WHERE dice qué ítems entran.** |
| `grupos\<grupo>\formulas.sql` | **Todas las fórmulas** del grupo, una por columna, en pasos. **Aquí se cambia un cálculo.** |
| `ddmrp_v1_motor.py` | Arma la consulta (`WITH paso_0 AS MATERIALIZED (…) …`) y cambia `PAR(x)` por REDONDEA.PAR. No se toca. |
| `ddmrp_v1_ventana.py` | Ventana de escritorio (Qt / PySide6). |
| `ddmrp_v1_web.py` | La misma ventana en el navegador. |
| `ddmrp_v1_legible.py` | Pestaña Cálculos: muestra cada fórmula del .sql como fórmula de Excel. |
| `ddmrp_v1_excel.py` | *Exportar a Excel* y *Excel de validación* (formatos, colores, columnas que no se exportan). |
| `ddmrp_v1_dlt.py` | Botón *Tiempos DLT* (tabla `core.ddmrp_proveedores_dlt`). |
| `ddmrp_v1_tablas_resumen.py` | Botón *Actualizar todo*: corre las 7 tablas resumen en orden. |
| `tablas_resumen\*.py` | Scripts de las tablas resumen. |
| `conection\config.py` | Conexión (no se sube; ejemplo en `config_example.py`). |

---

## 5. Flujo de los datos

```
Origen                          Tablas resumen (Actualizar todo)      Consulta del grupo                 Resultado
SAP HANA (stock por bodega) ─┐  1 ddmrp_bodegas       stock          consulta_principal.sql (datos)     ventana / web
hec_inventario               │  2 ddmrp_inventario    días con stock   + vw_ddmrp_ventas                Exportar a Excel
hec_ventas                   ├→ 3 ddmrp_ventas_picos  ADU, CV          + vw_ddmrp_trans_ped             Excel de validación
dim_item · importaciones     │  4 ddmrp_proveedores_dlt DLT max/min    + vw_ddmrp_item_proveedor
tiempos DLT (a mano)         │  5 ddmrp_proveedor_item proveedor 1/2  formulas.sql (13 pasos, 63 fórmulas)
ddmrp_medidastop ────────────┘  6 ddmrp_medidas_top   TOP
                                7 ddmrp_abc           pareto
```

- La consulta se arma así: `consulta_principal.sql` es el paso 0 y cada `-- @PASO n` de `formulas.sql` es un
  paso más (`WITH`). Cada paso puede usar **solo columnas de pasos anteriores**; si un paso calcula una columna
  que ya existe, la reemplaza.
- Se ejecuta en una conexión de **solo lectura** (`readonly`), con `SET jit = off` (si no, PostgreSQL tarda ~15 s
  en compilar la consulta).
- Se calcula con **todos los decimales**; el selector *Decimales* solo cambia cómo se ve.

---

## 6. Grupos de producto (pestañas)

| Pestaña | Filtro (WHERE de `consulta_principal.sql`) | Columnas en la ventana | Columnas en *Exportar a Excel* |
|---|---|---|---|
| LLANTAS | `dit_activo = 'SI'` · `dit_compra = 'Y'` · `dit_grupo IN ('LLANTAS', 'LLANTAS MOTO')` | 96 (RIN, SERIE, ANCHO, MARCA, DISEÑO al final) | 58 |
| LUBRICANTES | igual, con `dit_grupo IN ('LUBRICANTES')` | 109 (16 datos propios en el grupo DATOS DEL LUBRICANTE) | 71 |
| HERRAMIENTAS | igual, con `dit_grupo IN ('HERRAMIENTAS')` | 105 (13 datos propios en el grupo DATOS DE LA HERRAMIENTA) | 67 |

- Cada condición del WHERE sale como tarjeta en *Filtros fijos* y como un paso del embudo en la pestaña Filtros.
- **Las fórmulas de LUBRICANTES y HERRAMIENTAS son las mismas de LLANTAS** (`formulas.sql` igual, solo cambia el título).
- La columna GRUPO (`dit_grupo`) se muestra como **LÍNEA NEGOCIO** (`NOMBRES_ENCABEZADO`); por dentro sigue siendo GRUPO.
- Filtros de la ventana: LLANTAS 8 (Empresa, Código ítem, Línea negocio, Propiedad, Marca, Diseño, Antigüedad,
  Clasificación); LUBRICANTES 10 (más Aplicación y Clasificación ítem); HERRAMIENTAS 11 (más Categoría, Subgrupo,
  Subgrupo1 y Tipo).
- Indicadores (los 3 grupos): ítems con pedido a piso, PEDIDO AJUSTADO DDMRP, PEDIDO AJUSTADO DDMRP JP y
  PEDIDO SUGERIDO AJUSTADO A PISO.

---

## 7. Lógica de empresas (quién importa y quién comercializa)

Es la hoja **LÓGICA EMPRESAS** del Excel de validación (`LOGICA_EMPRESAS` en `grupo.py`). El cruce es por el
**mismo nombre del ítem** (`UPPER(TRIM(DESCRIPCION))`), en el PASO 2 de `formulas.sql`.

| Ítems | Importa | Comercializa | Qué se toma de la otra empresa |
|---|---|---|---|
| PROPIEDAD = ROADWING PESADO | AUTOLLANTA | STOX | AUTOLLANTA toma de STOX: DIAS INV 1 AÑO, DIAS INV 90D, COSTO PROM, ULT. COSTO y P. LISTA |
| MARCA = CST (LLANTAS MOTO) | STOX | MAXXIMUNDO | STOX toma de MAXXIMUNDO: DIAS INV 1 AÑO, DIAS INV 90D, COSTO PROM, ULT. COSTO y P. LISTA |
| MARCAS UYUSTOOLS, DONGCHENG y SATA | MAXXIMUNDO | IKONIX | IKONIX toma de MAXXIMUNDO: ULTIMO FOB |

- Costos, precio y FOB: si en la otra empresa están en 0 o vacíos, queda el valor propio.
- Las ventas, el ADU y el stock de estas homologaciones se pasan antes, en la vista de ventas,
  `ddmrp_ventas_picos.py` y `ddmrp_bodega.py`. Si cambia algún caso, cambiarlo en todos esos lugares.
- AUTOMAX se planifica por separado con sus propias ventas y stock.

---

## 8. Fórmulas paso a paso

`grupos\<grupo>\formulas.sql` (igual en los 3 grupos). Las columnas que empiezan con `_` son auxiliares
(no se muestran). `PAR(x)` = REDONDEA.PAR. Vacío (NULL) = lo que en Excel sale como "E".

**PASO 1 · Auxiliares**

| Columna | Cálculo |
|---|---|
| _NOMBRE | UPPER(TRIM(DESCRIPCION)): para cruzar el mismo ítem entre empresas |
| _DLT PROVEEDOR | DLT MAX del proveedor si tiene BACKORDERS, si no DLT MIN; sin proveedor = 0 |

**PASO 2 · Homologación** (ver [sección 7](#7-lógica-de-empresas-quién-importa-y-quién-comercializa))

| Columna | Cálculo |
|---|---|
| DIAS INV 1 AÑO · DIAS INV 90D | AUTOLLANTA ← STOX (ROADWING PESADO); STOX ← MAXXIMUNDO (CST, LLANTAS MOTO) |
| COSTO PROM · ULT. COSTO · P. LISTA | del comercializador (si allá es 0 o vacío, el propio) |
| ULTIMO FOB | IKONIX ← MAXXIMUNDO (UYUSTOOLS, DONGCHENG, SATA) |
| DLT | el del proveedor; si quedó en 0, el promedio del DLT de la misma MARCA |

**PASO 3 · Días mínimos**

| Columna | Cálculo |
|---|---|
| DIAS INV 1 AÑO · DIAS INV 90D | si EN STOCK > 4 y está en 0, pasa a 1 |

**PASO 4 · Stock, demanda, ADU y factores**

| Columna | Cálculo |
|---|---|
| STOCK TOTAL | EN STOCK + TRANSITOS TOTAL + PEDIDOS + BACKORDERS |
| DEMANDA MES - AÑO | UN (#) - AÑO × 30 ÷ DIAS INV 1 AÑO |
| DEMANDA MES 90D | UN (#) - 90D × 30 ÷ DIAS INV 90D |
| ADU BASE | UN (#) - AÑO ÷ DIAS INV 1 AÑO |
| ADU 90 DÍAS | UN (#) - 90D ÷ DIAS INV 90D |
| % VARIACIÓN DEMANDA | (demanda diaria 90D ÷ demanda diaria del año − 1) × 100 |
| ADU SIN PICOS | de `core.ddmrp_ventas_picos` (solo informativo) |
| VF | según el CV: ≤ 0.5 → parámetro 7 · ≤ 1 → parámetro 8 · más → parámetro 9 · sin ventas o CV 0 → 0.20 |
| LTF | según el DLT: ≤ 60 → parámetro 6 · ≤ 100 → parámetro 5 · más → parámetro 4 · sin DLT → 0.20 |
| MESES EN PISO X CATEGORIA | 3 si CLASIF. PARETO es A o B, si no 2 |
| P. LISTA VS ULT.COSTO | (P. LISTA − ULT. COSTO) × 100 ÷ P. LISTA |

**PASO 5 · MAX ADU, NFP y zonas base**

| Columna | Cálculo |
|---|---|
| MAX ADU | MAX(ADU BASE ; ADU 90 DÍAS) |
| FLUJO NETO (NFP) | STOCK TOTAL |
| # MES INV TOTAL SEGUN DEMANDA 90D | STOCK TOTAL ÷ DEMANDA MES 90D · 9999 si no vendió en el año ni en 90 días y tiene stock |
| MESES EN PISO + DLT X CATEGORIA CON MAX ADU | DLT ÷ 30 + MESES EN PISO X CATEGORIA |
| ZONA ROJA BASE | DLT × ADU BASE × LTF |
| ZONA AMARILLA | DLT × ADU BASE |
| ZONA VERDE | ADU 90 DÍAS × 30 |

**PASO 6 · Meses que cubre cada cantidad y VALIDADOR**

| Columna | Cálculo |
|---|---|
| # MESES EN STOCK CON MAX ADU · EN TRANSITO · EN PEDIDOS · EN BACK ORDERS | cantidad ÷ MAX ADU ÷ 30 |
| MESES STOCK EN SEGÚN ADU · # MESES EN STOCK TOTALSEGUN ADU | cantidad ÷ ADU BASE ÷ 30 |
| # MESES EN STOCK TOTAL CON MAX ADU | STOCK TOTAL ÷ MAX ADU ÷ 30 |
| STOCK PROYECTADO DLT CON MAX ADU | STOCK TOTAL − DLT × MAX ADU |
| VALIDADOR | stock 0 y ADU 0 → REVISAR PARA INACTIVAR · stock 0 y ADU > 0 → PEDIR MESES X CATEGORIA · stock > 0 y ADU 0 → INFINITO REVISAR FALTA DE VENTAS · stock > 0 y ADU > 0 → PEDIR BAJO CALCULO |
| ZONA ROJA SEGURIDAD | ZONA ROJA BASE × VF |
| TAMAÑO 3 MESES SEGÚN MAX ADU | MAX ADU × 90 |
| FLUJO NETO (NFP) AJUSTADO | MAX(NFP − DLT × MAX ADU ; 0) |
| FLUJO NETO (NFP) AJUSTADO JP | MAX(NFP − MAX ADU × DLT ÷ 3 ; 0) |

**PASO 7 · Meses de stock y zonas**

| Columna | Cálculo |
|---|---|
| _MES DE STOCK | según VALIDADOR: REVISAR PARA INACTIVAR → 0 · PEDIR MESES X CATEGORIA → MESES EN PISO X CATEGORIA · PEDIR BAJO CALCULO → STOCK PROYECTADO DLT CON MAX ADU ÷ MAX ADU ÷ 30 · INFINITO → vacío |
| ZONA ROJA (TOR) | ZONA ROJA BASE + ZONA ROJA SEGURIDAD |

**PASO 8 · Meses de stock proyectado, zona amarilla y observaciones**

| Columna | Cálculo |
|---|---|
| # MES DE STOCK PROYECT MAX ADU DLT | _MES DE STOCK, o INFINITO si el VALIDADOR es INFINITO REVISAR FALTA DE VENTAS |
| LIMITE ZONA AMARILLA (TOY) | ZONA AMARILLA + ZONA ROJA (TOR) |
| OBSERVACIONES | INACTIVAR si el tamaño de pedido (lógica anterior) es 0 y no hay stock · LIQUIDAR si es 0 y queda stock proyectado · '-' |

**PASO 9 · MESES X PEDIR TOTAL y tamaño del buffer** (BD = # MES DE STOCK PROYECT MAX ADU DLT, BG = MESES EN PISO + DLT X CATEGORIA CON MAX ADU)

| Columna | Cálculo |
|---|---|
| MESES X PEDIR TOTAL | INFINITO → 0 · BD ≥ 0 y BD < BG → BG − BD · BD ≥ 0 y BD > BG → 0 · BD < 0 → BG · BD = BG → vacío |
| TAMAÑO BUFFER (TOG) | ZONA VERDE + LIMITE ZONA AMARILLA (TOY) |

**PASO 10 · MESES POR PEDIR AJUSTADO A PISO y pedidos DDMRP**

| Columna | Cálculo |
|---|---|
| MESES POR PEDIR TOTAL AJUSTADO A PISO | 0 si # MES DE STOCK PROYECT MAX ADU DLT > MESES EN PISO X CATEGORIA, si no MESES X PEDIR TOTAL (Excel: `=SI(BD>BF;0;BH)`) |
| PEDIDO ESTANDAR DDMRP | TOG = 0 y NFP = 0 → 0 · NFP > TOG → 0 · NFP < TOG → PAR(TOG − NFP) · si no vacío |
| PEDIDO AJUSTADO DDMRP | igual, con FLUJO NETO (NFP) AJUSTADO |
| PEDIDO AJUSTADO DDMRP JP | igual, con FLUJO NETO (NFP) AJUSTADO JP |

**PASO 11 · MESES X PEDIR y pedidos ajustados a 3 meses**

| Columna | Cálculo |
|---|---|
| MESES X PEDIR | MESES POR PEDIR TOTAL AJUSTADO A PISO si es menor a MESES EN PISO X CATEGORIA, si no MESES EN PISO X CATEGORIA (antes se llamaba MESES X PEDIR PARA PISO) |
| PEDIDO ESTANDAR DDMRP AJUS TAMAÑO MAX 3 MESES | el pedido, a lo más TAMAÑO 3 MESES SEGÚN MAX ADU (si el pedido es vacío, el de 3 meses) |
| PEDIDO AJUSTADO DDMRP AJUS TAMAÑO MAX 3 MESES | igual, con PEDIDO AJUSTADO DDMRP |

**PASO 12 · Pedido a piso**

| Columna | Cálculo |
|---|---|
| PEDIDO SUGERIDO AJUSTADO A PISO | PAR(MESES X PEDIR × MAX ADU × 30) |

**PASO 13 · Meses del pedido**

| Columna | Cálculo |
|---|---|
| # DE MESES DEL PEDIDO SEGÚN MAX ADU | PEDIDO SUGERIDO AJUSTADO A PISO ÷ MAX ADU ÷ 30 (0 si no hay ADU) |

**Vacíos que se muestran como en Excel** (`VACIO_COMO` en `grupo.py`): MESES X PEDIR y los 3 pedidos DDMRP → "E";
PEDIDO SUGERIDO AJUSTADO A PISO → "#¡VALOR!". MESES X PEDIR TOTAL y MESES POR PEDIR TOTAL AJUSTADO A PISO quedan
**vacíos** cuando # MES DE STOCK es igual a MESES EN PISO + DLT (en Excel salen "e"; se decidió dejarlos vacíos).

---

## 9. La ventana (escritorio y web)

- **Una pestaña por grupo** (LLANTAS, LUBRICANTES, HERRAMIENTAS); cada grupo se lee al abrir su pestaña.
- Arriba a la derecha, **⏱ Tiempos DLT** ([sección 11](#11-tiempos-dlt)).
- Barra de cada grupo: *DATOS AL*, **⟳ Actualizar todo** (7 tablas resumen, 1 a 2 minutos, y recalcula),
  **Solo recalcular** (relee datos y fórmulas; si una fórmula tiene error, lo dice con el número de línea y deja
  los datos de antes) y filtros fijos.
- *Datos del ítem*: indicadores, buscador, filtros de selección múltiple (activos en amarillo), columnas ancladas
  hasta `ANT.`, grupos `[+]` / `[-]`, colores de fila, ordenar con clic en el encabezado, botones
  *Exportar a Excel* y *Excel de validación*.
- *Filtros*: embudo de los filtros fijos, filtros puestos (✕ para quitar) y la consulta SQL completa para pgAdmin.
- *Cálculos*: cada columna con explicación, fórmula estilo Excel, ejemplo con los valores de un ítem, qué usa y
  dónde se usa.

Colores de fila (el último gana): **naranja** DIAS INV 90D < 68 · **rojo** además DIAS INV 1 AÑO < 275 ·
**verde** DIF. MAX AÑO vs TOT. AÑO = SI (una factura pesa más del 40 % de las ventas del año).

---

## 10. Excel: exportar y validación

**Exportar a Excel** (`Reporte de Pedidos Consolidado v1 (<grupo>)(<línea>) (<empresas>) (<fecha>).xlsx`, en
`Scripts\DDMRP\REPORTES DDMRP\DD-MM-AAAA\`; en la web se descarga en la carpeta de descargas):

- Solo lo filtrado, en el orden de la ventana; los filtros quedan anotados en la hoja EXPLICACIÓN COLORES.
- Formato del Excel final: SUBTOTAL en la fila 1, encabezados en la fila 2, colores, formatos, grupos, anclado hasta `ANT.`.
- Valores como números con todos los decimales (no fórmulas).
- **No lleva las 38 columnas de `COLUMNAS_FUERA_EXPORTAR`** (`ddmrp_v1_excel.py`): COD. PROV1, COD. PROV2,
  PROV2, GRUPO, ADU BASE, ADU 90 DÍAS, MAX ADU, ADU SIN PICOS, MESES STOCK EN SEGÚN ADU, las columnas
  "# MESES EN TRANSITO / EN PEDIDOS / EN BACK ORDERS / EN STOCK TOTALSEGUN ADU", "# MES INV TOTAL SEGUN DEMANDA
  90D", "# MES DE STOCK PROYECT MAX ADU DLT", VALIDADOR, MESES EN PISO X CATEGORIA, MESES EN PISO + DLT X
  CATEGORIA CON MAX ADU, MESES X PEDIR TOTAL, MESES POR PEDIR TOTAL AJUSTADO A PISO, LTF, VF, las 6 zonas, TOG,
  NFP, TAMAÑO 3 MESES, los NFP ajustados y los pedidos DDMRP (estándar, ajustado, JP y los de 3 meses).
  **Sí lleva** CODIGO_ITEM y MESES X PEDIR. Solo se quitan del archivo: los cálculos no cambian.

**Excel de validación** (`Validacion formulas Excel vs programa - DDMRP Consolidado v1 (…).xlsx`):

- Lleva **todas** las columnas. **42 columnas van como fórmulas de Excel** (`FORMULAS_EXCEL_VALIDACION` en
  `grupo.py`, en el orden del reporte): las 24 del Excel original más las demás fórmulas de `formulas.sql`
  traducidas a Excel. Excel las calcula al abrir.
- Quedan como valores (vienen de datos o de cruces entre empresas): DIAS INV 1 AÑO, DIAS INV 90D, COSTO PROM,
  ULT. COSTO, P. LISTA, ULTIMO FOB, DLT, ADU SIN PICOS, VF, LTF y OBSERVACIONES.
- Hojas: **Sheet1**, **EXPLICACIÓN COLORES** y **LÓGICA EMPRESAS**. (Las hojas VALIDACIÓN y VALORES PROGRAMA
  se quitaron el 11/12/2026.)
- Diferencias conocidas con el programa: PEDIDO SUGERIDO AJUSTADO A PISO y # DE MESES DEL PEDIDO en pocos ítems,
  por el redondeo interno de `REDONDEA.PAR` en Excel; y MESES X PEDIR TOTAL / MESES POR PEDIR TOTAL AJUSTADO A
  PISO cuando BD = BG (Excel "e", programa vacío).

---

## 11. Tiempos DLT

Botón **⏱ Tiempos DLT** (`ddmrp_v1_dlt.py`): la tabla `core.ddmrp_proveedores_dlt` (se llena a mano).

- Agregar filas, quitar filas y cambiar los tiempos (confirmación de pedido, producción, backorder, coordinación
  del booking, tránsito y aduana). Muestra el nombre del proveedor y el DLT MAX / MIN en vivo.
- Marca filas nuevas, celdas cambiadas, producción / tránsito / aduana en 0 y empresa + proveedor repetidos
  (no deja guardar repetidos ni filas sin empresa o código).
- **Guardar en el DWH**: pide confirmación con la lista de cambios y guarda todo en **una sola transacción**
  (si algo falla, no se guarda nada). Después recalcula DLT MAX / MIN de toda la tabla con la fórmula de
  `tablas_resumen\ddmrp_proveedores_dlt.py` y recalcula las pestañas.
  - DLT MAX = confirmación + producción + backorder + booking + tránsito + aduana (vacío = 0).
  - DLT MIN = DLT MAX sin el backorder.
- **Prueba del 11/12/2026** (sin guardar: transacción deshecha al final): con la ventana real se cambió un tiempo,
  se agregó una fila y se quitó otra; el borrado, el cambio, el alta y el recálculo de DLT (29 proveedores)
  funcionaron. La tabla quedó igual que antes. Hay permisos de INSERT, UPDATE y DELETE y la tabla no tiene triggers.
- `ddmrp_id` se llena solo con la secuencia `core.ddmrp_parametros_ddmrp_id_seq` (la misma de `core.ddmrp_parametros`).

---

## 12. Tablas resumen ("Actualizar todo")

`ddmrp_v1_tablas_resumen.py` corre estas tablas en orden; si una falla, sigue con las demás y al final avisa.
Cada una es una sola transacción (`CREATE TABLE IF NOT EXISTS` → `ALTER … ADD COLUMN IF NOT EXISTS` → `TRUNCATE`
→ `INSERT`), salvo `ddmrp_proveedores_dlt`, que solo recalcula el DLT.

| Script → tabla | Origen | Qué calcula |
|---|---|---|
| `ddmrp_bodega.py` → `core.ddmrp_bodegas` | SAP HANA | Stock actual en las bodegas de venta (+ homologación del stock) |
| `ddmrp_inventario.py` → `core.ddmrp_inventario` | `hec_inventario` | Días del año y de 90 días con 4 o más unidades en alguna bodega de venta (`inv_stock > 3`) |
| `ddmrp_ventas_picos.py` → `core.ddmrp_ventas_picos` | `hec_ventas` | Venta por día, picos (Z modificado > 4), ADU con y sin picos, CV (2 decimales) |
| `ddmrp_proveedores_dlt.py` → `core.ddmrp_proveedores_dlt` | tabla cargada a mano | DLT MAX y DLT MIN |
| `ddmrp_proveedor_item.py` → `core.ddmrp_proveedor_item` | `dim_item`, importaciones | Proveedor 1 y 2 con nombre (IKONIX por marca) |
| `ddmrp_medidas_top.py` → `core.ddmrp_medidas_top` | `core.ddmrp_medidastop` | TOP = 'SI' si la descripción tiene una medida TOP |
| `ddmrp_abc.py` → `core.ddmrp_abc` | `hec_ventas` | Score 20 % unidades + 30 % venta + 50 % utilidad: A hasta 80 %, B hasta 95 %, C el resto; nuevo → C; venta ≤ 0 → D |

Vistas que lee la consulta principal (se calculan al momento): `core.vw_ddmrp_ventas` (ventas 365 / 90 días, mes
actual, pico, última venta), `core.vw_ddmrp_trans_ped` (tránsitos, pedidos y backorders por tramos) y
`core.vw_ddmrp_item_proveedor` (proveedor del ítem para el DLT).

---

## 13. Parámetros

En `core.ddmrp_parametros` (se cambian ahí, sin tocar código).

| id | Parámetro | Valor | Para qué |
|---|---|---|---|
| 1 | Ventas 1 año | 365 | ventana anual |
| 2 | Venta 90 días | 90 | ventana corta |
| 3 | Ciclo de pedido | 30 | zona verde de OBSERVACIONES (lógica anterior) |
| 4 · 5 · 6 | LTF | 0.2 · 0.4 · 0.6 | DLT > 100 · ≤ 100 · ≤ 60 |
| 7 · 8 · 9 | VF | 0.2 · 0.4 · 0.6 | CV ≤ 0.5 · ≤ 1 · > 1 |
| 13 | Umbral de pico | 4 | \|Z\| > 4 = pico |
| 14 | Constante Z | 0.6745 | Z modificado |

Valores escritos en las fórmulas: 3 / 2 meses en piso (PARETO A-B / resto), 30 días por mes, 90 días (TAMAÑO 3
MESES), `EN STOCK > 4` (días mínimos), 9999 (sin ventas con stock), 60 / 100 días (tramos del LTF).

---

## 14. ¿Dónde cambio…?

| Quiero… | Dónde |
|---|---|
| Cambiar una fórmula | `grupos\<grupo>\formulas.sql` (en los 3 grupos si debe ser igual) y botón *Solo recalcular* |
| Agregar una columna calculada | su fórmula en `formulas.sql` (en un paso posterior a las columnas que usa) y su nombre en `COLUMNAS_REPORTE` de `grupo.py` |
| Cambiar el nombre de una columna | `formulas.sql` (`AS "…"` y donde se usa), `grupo.py` (`COLUMNAS_REPORTE`, `VACIO_COMO`, `FORMULAS_EXCEL_VALIDACION`) y `ddmrp_v1_excel.py` (colores, formatos, `COLUMNAS_FUERA_EXPORTAR`) |
| Cambiar qué ítems entran | WHERE de `grupos\<grupo>\consulta_principal.sql` |
| Agregar un dato de origen | SELECT de `consulta_principal.sql` (cada nombre `AS "…"` una sola vez) |
| Cambiar columnas visibles, grupos, colores o filtros | `grupos\<grupo>\grupo.py` |
| Que una columna no salga en *Exportar a Excel* | `COLUMNAS_FUERA_EXPORTAR` en `ddmrp_v1_excel.py` |
| Cambiar la fórmula de Excel de una columna (Excel de validación) | `FORMULAS_EXCEL_VALIDACION` en `grupo.py` (columnas entre corchetes: `[MAX ADU]`) |
| Cambiar la hoja LÓGICA EMPRESAS | `LOGICA_EMPRESAS` en `grupo.py` |
| Agregar un grupo de producto | copiar una carpeta de `grupos\`, ajustar sus 3 archivos y agregarla en `GRUPOS_PRODUCTO` de `ddmrp_consolidado_v1.py` |
| Agregar, quitar o cambiar un proveedor con DLT | botón *⏱ Tiempos DLT* |
| Cambiar días, factores o umbrales | `core.ddmrp_parametros` |

**Errores comunes:** *column "…" does not exist* (la fórmula usa una columna de un paso posterior o del mismo
paso: moverla a un paso después); *column reference … is ambiguous* (un nombre `AS "…"` repetido en
`consulta_principal.sql`); *function … does not exist* (una función de Excel o un error de tipeo).

---

## 15. Pendientes y observaciones

**Pendientes:**

1. **Umbral de días con inventario para LLANTAS MOTO y camión**: propuesto, no aprobado (6 dudas abiertas).

**Observaciones** (para tener en cuenta, sin cambio pedido):

- El FLUJO NETO (NFP) es el STOCK TOTAL; los NFP AJUSTADO restan DLT × MAX ADU (completo o un tercio).
- Las zonas roja y amarilla usan ADU BASE y la verde ADU 90 DÍAS (como en el Excel).
- Los tiempos DLT dependen de que el proveedor esté cargado: sin tiempos, el DLT queda en el promedio de la marca o en 0.
