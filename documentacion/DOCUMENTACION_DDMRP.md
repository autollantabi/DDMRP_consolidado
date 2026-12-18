# Documentación técnica – DDMRP Consolidado v1 (Grupo Vii)

> Actualizada al **18/12/2026**, a partir del código actual de `consolidado_v1\`.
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
16. [Anexo: fórmulas SQL completas](#16-anexo-fórmulas-sql-completas)

---

## 1. En un minuto

Programa con ventana (escritorio y web) que hace **todos los cálculos del DDMRP** del Excel *Reporte de Pedidos
Consolidado (final, revisado 12-11-2026)*, en **una sola consulta SQL por grupo de producto**, y los muestra en una
pestaña por grupo: **LLANTAS**, **LUBRICANTES** y **HERRAMIENTAS**.

- Los cálculos son de **solo lectura**: no crean ni cambian tablas propias en el DWH.
- Solo dos botones escriben en el DWH: **⟳ Actualizar todo** (corre las 7 tablas resumen) y **⏱ Tiempos DLT**
  (solo al presionar *Guardar en el DWH*).
- Las fórmulas están en `grupos\<grupo>\formulas.sql` (61 fórmulas en 13 pasos, iguales en los 3 grupos).
- La versión web también se publica en un servidor con Docker ([sección 3](#3-instalar-y-ejecutar)).

| Dato | Valor (lectura del 18/12/2026) |
|---|---|
| Ítems LLANTAS | 5,774 (LLANTAS y LLANTAS MOTO) |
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
- `.env`: usuarios y contraseñas del servidor Docker. En GitHub va solo `.env.example`.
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

En este computador la versión web solo se abre aquí mismo (`127.0.0.1`, puerto 8050). Si se cambia una fórmula o
una columna, cambia en las dos versiones (usan los mismos archivos).

**Versión web en el servidor (Docker)**

| Archivo | Para qué |
|---|---|
| `Dockerfile` | Imagen con Python 3.13, `requirements-web.txt` (sin Qt; `psycopg2-binary`) y `consolidado_v1\`. Escucha en `0.0.0.0:9003`, sin abrir navegador, con un usuario sin permisos de administrador. |
| `docker\config_entorno.py` | Dentro de la imagen reemplaza a `config.py`: lee las conexiones de variables de entorno (`config.py` y `.env` nunca entran a la imagen: `.dockerignore`). |
| `docker-compose.yml` | Levanta el contenedor `ddmrp` (imagen `grupovii/ddmrp:latest`, puerto 9003, variables de `.env`, se reinicia solo). |
| `.env.example` | Variables a completar en el `.env` del servidor: `PG_HOST`, `PG_PORT`, `PG_DATABASE`, `PG_USER`, `PG_PASSWORD`, `HANA_*` (solo para *Actualizar todo*), `DDMRP_ALLOWED_HOSTS` y `DDMRP_FRAME_ANCESTORS`. |
| `.github\workflows\deploy.yml` | Despliegue automático: con cada push a la rama **`main-deploy`** (o a mano desde *Actions*), un runner instalado en el servidor arma la imagen, la sube a Docker Hub si hay credenciales y la levanta con `docker compose up -d`. |

Variables de la versión web (`ddmrp_v1_web.py`; sin ellas funciona como antes, solo en este computador):

| Variable | Para qué |
|---|---|
| `DDMRP_HOST` · `DDMRP_PORT` | Dirección y puerto donde escucha (por defecto `127.0.0.1` y `8050`; en Docker `0.0.0.0` y `9003`). |
| `DDMRP_ALLOWED_HOSTS` | Nombres con los que se puede entrar (cabecera Host), separados por coma; `*` = cualquiera (solo si un proxy o portal ya controla el acceso). |
| `DDMRP_FRAME_ANCESTORS` | Sitios que pueden mostrar la página dentro de un iframe (por defecto solo el mismo sitio). |
| `DDMRP_NO_BROWSER` | No abre el navegador al iniciar (lo mismo que `--sin-navegador`). |
| `DDMRP_COMMIT` · `DDMRP_BUILD_DATE` | Versión que muestra **`/api/version`** (las pone el despliegue), para verificar qué está corriendo. |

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
| `ddmrp_v1_web.py` | La misma ventana en el navegador (también es la que corre en Docker). |
| `ddmrp_v1_comun.py` | Lo que comparten escritorio y web sin depender de Qt: título, nombres de los Excel, la ayuda de la pestaña Cálculos y el filtro Empresa · Marca (`columna_empresa_marca`, `combinaciones_vistas`). |
| `ddmrp_v1_legible.py` | Pestaña Cálculos: muestra cada fórmula del .sql como fórmula de Excel. |
| `ddmrp_v1_excel.py` | *Exportar a Excel* y *Excel de validación* (formatos, colores, columnas que no se exportan). |
| `ddmrp_v1_dlt.py` | Ventana *Tiempos DLT* de escritorio (Qt). |
| `ddmrp_v1_dlt_datos.py` | Datos de *Tiempos DLT* sin Qt (leer y guardar `core.ddmrp_proveedores_dlt`); lo usan el escritorio y la web. |
| `ddmrp_v1_tablas_resumen.py` | Botón *Actualizar todo*: corre las 7 tablas resumen en orden. |
| `tablas_resumen\*.py` | Scripts de las tablas resumen. |
| `conection\config.py` | Conexión (no se sube; ejemplo en `config_example.py`). |
| `requirements.txt` · `requirements-web.txt` | Librerías del escritorio / de la imagen Docker (sin Qt). |
| `Dockerfile` · `docker-compose.yml` · `docker\` · `.env.example` · `.github\workflows\deploy.yml` | Publicación de la versión web en el servidor ([sección 3](#3-instalar-y-ejecutar)). |

---

## 5. Flujo de los datos

```
Origen                          Tablas resumen (Actualizar todo)      Consulta del grupo                 Resultado
SAP HANA (stock por bodega) ─┐  1 ddmrp_bodegas       stock          consulta_principal.sql (datos)     ventana / web
hec_inventario               │  2 ddmrp_inventario    días con stock   + vw_ddmrp_ventas                Exportar a Excel
hec_ventas                   ├→ 3 ddmrp_ventas_picos  ADU, CV          + vw_ddmrp_trans_ped             Excel de validación
dim_item · importaciones     │  4 ddmrp_proveedores_dlt DLT max/min    + vw_ddmrp_item_proveedor
tiempos DLT (a mano)         │  5 ddmrp_proveedor_item proveedor 1/2  formulas.sql (13 pasos, 61 fórmulas)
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
| LLANTAS | `dit_activo = 'SI'` · `dit_compra = 'Y'` · `dit_grupo IN ('LLANTAS', 'LLANTAS MOTO')` | 94 (RIN, SERIE, ANCHO, MARCA, DISEÑO al final) | 58 |
| LUBRICANTES | igual, con `dit_grupo IN ('LUBRICANTES')` | 107 (16 datos propios en el grupo DATOS DEL LUBRICANTE) | 71 |
| HERRAMIENTAS | igual, con `dit_grupo IN ('HERRAMIENTAS')` | 103 (13 datos propios en el grupo DATOS DE LA HERRAMIENTA) | 67 |

- Cada condición del WHERE sale como tarjeta en *Filtros fijos* y como un paso del embudo en la pestaña Filtros.
- **Las fórmulas de LUBRICANTES y HERRAMIENTAS son las mismas de LLANTAS** (`formulas.sql` igual, solo cambia el título).
- La columna GRUPO (`dit_grupo`) se muestra como **LÍNEA NEGOCIO** (`NOMBRES_ENCABEZADO`); por dentro sigue siendo GRUPO.
- Filtros de la ventana: LLANTAS 9 (Empresa · Marca, Empresa, Código ítem, Línea negocio, Propiedad, Marca, Proveedor,
  Antigüedad, Clasificación); LUBRICANTES 11 (más Aplicación y Clasificación ítem); HERRAMIENTAS 13 (más Categoría,
  Subgrupo, Subgrupo1 y Tipo). **Proveedor** filtra por el proveedor 1 (columna PROV1). Diseño ya no es filtro
  (18/12/2026); la columna DISEÑO sigue en el reporte.
- **Filtro Empresa · Marca** (desde el 18/12/2026): lista en **árbol**, como el filtro de fechas de Power BI: cada
  empresa con su casilla y, al desplegarla (›), sus marcas. Marcar la empresa marca todas sus marcas; la casilla a
  medias indica que solo tiene algunas. Al abrir la pestaña vienen **marcadas las reglas** de `VISTAS` en `grupo.py`
  (qué marcas van con cada empresa). El usuario puede marcar otra marca (por ejemplo AUTOLLANTA › PRINX) o una empresa
  entera, o quitarlas, mientras usa el programa: **no se guarda nada**;
  al volver a abrir, o con el botón **"General …"** que está dentro de la lista del filtro, vuelven las reglas.
  "Limpiar filtros" lo deja en (Todas). No es una columna del reporte, no sale en el Excel (solo se anota como filtro
  aplicado) y no cambia ningún cálculo. AUTOMAX no está en las reglas.

  | Regla (botón) | Empresa → marcas | Ítems al abrir (18/12/2026) |
  |---|---|---|
  | General LLANTAS | AUTOLLANTA → MAXTREK, FORTUNE, ROADWING · MAXXIMUNDO → MAXXIS, ROADCRUZA, APLUS, HAOHUA, KEYSTONE · STOX → ROADWING, CST, FARROAD BRAND, ANTARES, WONDERLAND, ANSU, BAYI, BYCROSS | 2,647 de 5,775 |
  | General LUBRICANTES | MAXXIMUNDO → SHELL, PENNZOIL | 183 de 368 |
  | General HERRAMIENTAS | IKONIX → UYUSTOOLS, SATA, DONG CHENG | 2,089 de 2,484 |

  Para cambiar las reglas para todos se edita `VISTAS` en `grupo.py` (los nombres iguales a la columna MARCA).
- Indicadores (los 3 grupos): ítems con pedido a piso, PEDIDO AJUSTADO DDMRP, PEDIDO AJUSTADO DDMRP JP y
  PEDIDO SUGERIDO AJUSTADO A PISO.

---

## 7. Lógica de empresas (quién importa y quién comercializa)

Es la hoja **LÓGICA EMPRESAS** del Excel de validación (`LOGICA_EMPRESAS` en `grupo.py`). El mismo ítem se
reconoce en las dos empresas por el **mismo código de barras** (columna BARRAS = `dit_codigobarras`, que en SAP es
`OITM.CodeBars`), en el PASO 2 de `formulas.sql`. Los códigos de ítem son distintos en cada empresa (MA_…, ST_…);
qué empresa pasa a cuál lo dicen las condiciones de empresa, marca, propiedad y grupo de cada regla.

| Ítems | Importa | Comercializa | Qué se toma de la otra empresa |
|---|---|---|---|
| PROPIEDAD = ROADWING PESADO | AUTOLLANTA | STOX | AUTOLLANTA toma de STOX: DIAS INV 1 AÑO, DIAS INV 90D, COSTO PROM, ULT. COSTO y P. LISTA |
| MARCA = CST (LLANTAS MOTO) | STOX | MAXXIMUNDO | STOX toma de MAXXIMUNDO: DIAS INV 1 AÑO, DIAS INV 90D, COSTO PROM, ULT. COSTO y P. LISTA |
| MARCAS UYUSTOOLS, DONGCHENG y SATA | MAXXIMUNDO | IKONIX | IKONIX toma de MAXXIMUNDO: ULTIMO FOB |

- Costos, precio y FOB: si en la otra empresa están en 0 o vacíos, queda el valor propio.
- **No cruza** el ítem sin código de barras, con `'UF'` (SAP sin código de barras) o con un código de barras
  repetido dentro de su empresa: se queda con sus propios datos. Si un ítem no se pasa, revisar su código de barras
  en SAP.
- Las ventas, el ADU y el stock de estas homologaciones se pasan antes, también por código de barras único en la
  empresa destino: en la vista `core.vw_ddmrp_ventas`, en `ddmrp_ventas_picos.py` y en `ddmrp_bodega.py`
  (cambiado del nombre al código de barras el 14-16/12/2026). Si cambia algún caso, cambiarlo en todos esos lugares.
- En el stock (`ddmrp_bodega.py`) la empresa de origen conserva su propio stock; al destino se le suma.
- AUTOMAX se planifica por separado con sus propias ventas y stock.

---

## 8. Fórmulas paso a paso

`grupos\<grupo>\formulas.sql` (igual en los 3 grupos). Las columnas que empiezan con `_` son auxiliares
(no se muestran). `PAR(x)` = REDONDEA.PAR. Vacío (NULL) = lo que en Excel sale como "E".

**PASO 1 · Auxiliares**

| Columna | Cálculo |
|---|---|
| _BARRAS | código de barras (BARRAS) para cruzar el mismo ítem entre empresas; sin código de barras, `'UF'` o repetido en su empresa → `'SIN CRUCE ' & EMPRESA & ' ' & CODIGO_ITEM` (no cruza con ningún otro) |
| _DLT PROVEEDOR | DLT MAX del proveedor si tiene BACKORDERS, si no DLT MIN; sin proveedor = 0 |

**PASO 2 · Homologación** (por el mismo _BARRAS; ver [sección 7](#7-lógica-de-empresas-quién-importa-y-quién-comercializa))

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
| _OBS ROJA BASE | ROUND(ADU CON PICOS × DLT × LTF; 2) · para OBSERVACIONES (lógica anterior, con el ADU con picos de `core.ddmrp_ventas_picos`) |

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
| _OBS TOG | _OBS ROJA BASE + ROUND(_OBS ROJA BASE × VF; 2) + ROUND(ADU CON PICOS × DLT; 2) + MAX(ROUND(ADU CON PICOS × parámetro 3; 2) ; _OBS ROJA BASE) · para OBSERVACIONES |
| _OBS NFP | STOCK TOTAL − ADU CON PICOS × DLT · para OBSERVACIONES |
| _OBS STOCK PROY | ROUND(STOCK TOTAL − DLT × ADU CON PICOS; 2) · para OBSERVACIONES |

**PASO 7 · Meses de stock y zonas**

| Columna | Cálculo |
|---|---|
| _MES DE STOCK | según VALIDADOR: REVISAR PARA INACTIVAR → 0 · PEDIR MESES X CATEGORIA → MESES EN PISO X CATEGORIA · PEDIR BAJO CALCULO → STOCK PROYECTADO DLT CON MAX ADU ÷ MAX ADU ÷ 30 · INFINITO → vacío |
| ZONA ROJA (TOR) | ZONA ROJA BASE + ZONA ROJA SEGURIDAD |
| _OBS TAMAÑO PEDIDO | MAX(_OBS TOG − _OBS NFP ; 0) si _OBS NFP ≤ _OBS TOG, si no 0 · para OBSERVACIONES |

**PASO 8 · Meses de stock proyectado, zona amarilla y observaciones**

| Columna | Cálculo |
|---|---|
| # MES DE STOCK PROYECT MAX ADU DLT | _MES DE STOCK, o INFINITO si el VALIDADOR es INFINITO REVISAR FALTA DE VENTAS |
| LIMITE ZONA AMARILLA (TOY) | ZONA AMARILLA + ZONA ROJA (TOR) |
| OBSERVACIONES | INACTIVAR si _OBS TAMAÑO PEDIDO = 0 y STOCK TOTAL = 0 · LIQUIDAR si _OBS TAMAÑO PEDIDO = 0 y _OBS STOCK PROY ≠ 0 · si no '-' |

**PASO 9 · MESES X PEDIR TOTAL y tamaño del buffer** (BD = # MES DE STOCK PROYECT MAX ADU DLT, BF = MESES EN PISO X CATEGORIA)

| Columna | Cálculo |
|---|---|
| MESES X PEDIR TOTAL | INFINITO → 0 · BD ≥ 0 y BD ≤ BF → BF − BD · BD ≥ 0 y BD > BF → 0 · BD < 0 → BF · cualquier otro caso → 0 (Excel: `=SI.ERROR(SI(Y(BD>=0;BD<=BF);BF-BD;SI(Y(BD>=0;BD>BF);0;SI(BD<0;BF;"e")));0)`) |
| TAMAÑO BUFFER (TOG) | ZONA VERDE + LIMITE ZONA AMARILLA (TOY) |

**PASO 10 · Pedidos DDMRP**

| Columna | Cálculo |
|---|---|
| PEDIDO ESTANDAR DDMRP | TOG = 0 y NFP = 0 → 0 · NFP > TOG → 0 · NFP < TOG → PAR(TOG − NFP) · si no vacío |
| PEDIDO AJUSTADO DDMRP | igual, con FLUJO NETO (NFP) AJUSTADO |
| PEDIDO AJUSTADO DDMRP JP | igual, con FLUJO NETO (NFP) AJUSTADO JP |

**PASO 11 · Pedidos ajustados a 3 meses**

| Columna | Cálculo |
|---|---|
| PEDIDO ESTANDAR DDMRP AJUS TAMAÑO MAX 3 MESES | el pedido, a lo más TAMAÑO 3 MESES SEGÚN MAX ADU (si el pedido es vacío, el de 3 meses) |
| PEDIDO AJUSTADO DDMRP AJUS TAMAÑO MAX 3 MESES | igual, con PEDIDO AJUSTADO DDMRP |

**PASO 12 · Pedido a piso**

| Columna | Cálculo |
|---|---|
| PEDIDO SUGERIDO AJUSTADO A PISO | PAR(MESES X PEDIR TOTAL × MAX ADU × 30) |

> El 14/12/2026 se quitaron las columnas **MESES POR PEDIR TOTAL AJUSTADO A PISO** y **MESES X PEDIR**: MESES X PEDIR
> TOTAL ahora se calcula directo contra MESES EN PISO X CATEGORIA y el pedido a piso usa MESES X PEDIR TOTAL.

**PASO 13 · Meses del pedido**

| Columna | Cálculo |
|---|---|
| # DE MESES DEL PEDIDO SEGÚN MAX ADU | PEDIDO SUGERIDO AJUSTADO A PISO ÷ MAX ADU ÷ 30 (0 si no hay ADU) |

**Vacíos que se muestran como en Excel** (`VACIO_COMO` en `grupo.py`): los 3 pedidos DDMRP → "E";
PEDIDO SUGERIDO AJUSTADO A PISO → "#¡VALOR!".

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
- **No lleva las 36 columnas de `COLUMNAS_FUERA_EXPORTAR`** (`ddmrp_v1_excel.py`): COD. PROV1, COD. PROV2,
  PROV2, GRUPO, ADU BASE, ADU 90 DÍAS, MAX ADU, ADU SIN PICOS, MESES STOCK EN SEGÚN ADU, las columnas
  "# MESES EN TRANSITO / EN PEDIDOS / EN BACK ORDERS / EN STOCK TOTALSEGUN ADU", "# MES INV TOTAL SEGUN DEMANDA
  90D", "# MES DE STOCK PROYECT MAX ADU DLT", VALIDADOR, MESES EN PISO X CATEGORIA, MESES EN PISO + DLT X
  CATEGORIA CON MAX ADU, LTF, VF, las 6 zonas, TOG, NFP, TAMAÑO 3 MESES, los NFP ajustados y los pedidos DDMRP
  (estándar, ajustado, JP y los de 3 meses).
  **Sí lleva** CODIGO_ITEM y MESES X PEDIR TOTAL. Solo se quitan del archivo: los cálculos no cambian.

**Excel de validación** (`Validacion formulas Excel vs programa - DDMRP Consolidado v1 (…).xlsx`):

- Lleva **todas** las columnas. **40 columnas van como fórmulas de Excel** (`FORMULAS_EXCEL_VALIDACION` en
  `grupo.py`, en el orden del reporte): las 24 del Excel original más las demás fórmulas de `formulas.sql`
  traducidas a Excel. Excel las calcula al abrir.
- Quedan como valores (vienen de datos o de cruces entre empresas): DIAS INV 1 AÑO, DIAS INV 90D, COSTO PROM,
  ULT. COSTO, P. LISTA, ULTIMO FOB, DLT, ADU SIN PICOS, VF, LTF y OBSERVACIONES.
- Hojas: **Sheet1**, **EXPLICACIÓN COLORES** y **LÓGICA EMPRESAS**. (Las hojas VALIDACIÓN y VALORES PROGRAMA
  se quitaron el 11/12/2026.)
- Diferencias conocidas con el programa: PEDIDO SUGERIDO AJUSTADO A PISO y # DE MESES DEL PEDIDO en pocos ítems,
  por el redondeo interno de `REDONDEA.PAR` en Excel.

---

## 11. Tiempos DLT

Botón **⏱ Tiempos DLT** (`ddmrp_v1_dlt.py` en escritorio; lectura y guardado en `ddmrp_v1_dlt_datos.py`, que
también usa la web): la tabla `core.ddmrp_proveedores_dlt` (se llena a mano).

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
| `ddmrp_bodega.py` → `core.ddmrp_bodegas` | SAP HANA | Stock actual en las bodegas de venta, con nombre, **código de barras** (`OITM.CodeBars`) y propiedad; + homologación del stock por código de barras (ROADWING PESADO de STOX → AUTOLLANTA; CST MOTO de MAXXIMUNDO → STOX) |
| `ddmrp_inventario.py` → `core.ddmrp_inventario` | `hec_inventario` | Días del año y de 90 días con 4 o más unidades en alguna bodega de venta (`inv_stock > 3`) |
| `ddmrp_ventas_picos.py` → `core.ddmrp_ventas_picos` | `hec_ventas` | Venta por día, picos (Z modificado > 4), ADU con y sin picos, CV (2 decimales); homologación de ventas y días con inventario por código de barras (`dit_codigobarras`) |
| `ddmrp_proveedores_dlt.py` → `core.ddmrp_proveedores_dlt` | tabla cargada a mano | DLT MAX y DLT MIN |
| `ddmrp_proveedor_item.py` → `core.ddmrp_proveedor_item` | `dim_item`, importaciones | Proveedor 1 y 2 con nombre (IKONIX por marca) |
| `ddmrp_medidas_top.py` → `core.ddmrp_medidas_top` | `core.ddmrp_medidastop` | TOP = 'SI' si la descripción tiene una medida TOP |
| `ddmrp_abc.py` → `core.ddmrp_abc` | `hec_ventas` | Score 20 % unidades + 30 % venta + 50 % utilidad: A hasta 80 %, B hasta 95 %, C el resto; nuevo → C; venta ≤ 0 → D. En la consulta principal, el ítem que no está en `core.ddmrp_abc` (CLASIF. PARETO vacía) sale como **D** (desde el 18/12/2026; no cambia ningún cálculo: MESES EN PISO X CATEGORIA ya daba 2) |

Vistas que lee la consulta principal (se calculan al momento): `core.vw_ddmrp_ventas` (ventas 365 / 90 días, mes
actual, pico, última venta; homologa las ventas por código de barras único en la empresa destino; si no hay
pareja, la venta se queda en su empresa), `core.vw_ddmrp_trans_ped` (tránsitos, pedidos y backorders por tramos) y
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
| Cambiar las reglas del filtro Empresa · Marca (las que vienen marcadas) | `VISTAS` en `grupos\<grupo>\grupo.py` |
| Publicar la versión web en el servidor | push a la rama `main-deploy` (`.github\workflows\deploy.yml`); conexiones y accesos en el `.env` del servidor |

**Errores comunes:** *column "…" does not exist* (la fórmula usa una columna de un paso posterior o del mismo
paso: moverla a un paso después); *column reference … is ambiguous* (un nombre `AS "…"` repetido en
`consulta_principal.sql`); *function … does not exist* (una función de Excel o un error de tipeo).

---

## 15. Pendientes y observaciones

**Pendientes:**

1. **Umbral de días con inventario** (`ddmrp_inventario.py`): LLANTAS cuenta el día con 4 o más (como hoy) y
   LLANTAS MOTO con 2 o más. Falta definir si se mira bodega por bodega o el total del día y si camión entra.
2. **Códigos de barras en SAP**: los ítems sin código de barras (o con `'UF'`) no se homologan; por ejemplo
   MA_2002046 (su pareja ST_2000861 se queda sin P. LISTA) y MA_2001414.
3. **Roles de importador / comercializador** de CST y ROADWING en la hoja LÓGICA EMPRESAS, y si AUTOLLANTA debe
   tomar algo de CST MOTO (tiene ítems CST como AU_2003291 y AU_2003537 que no entran en ninguna regla).

**Observaciones** (para tener en cuenta, sin cambio pedido):

- El FLUJO NETO (NFP) es el STOCK TOTAL; los NFP AJUSTADO restan DLT × MAX ADU (completo o un tercio).
- Las zonas roja y amarilla usan ADU BASE y la verde ADU 90 DÍAS (como en el Excel).
- Los tiempos DLT dependen de que el proveedor esté cargado: sin tiempos, el DLT queda en el promedio de la marca o en 0.

---

## 16. Anexo: fórmulas SQL completas

Copia exacta de las 61 fórmulas de `grupos\llantas\formulas.sql` (las de LUBRICANTES y HERRAMIENTAS son iguales),
en el orden en que se calculan. Cada bloque crea la columna indicada (`AS "COLUMNA"` en el archivo). Si este anexo y
el archivo no coinciden, manda el archivo.

**Paso 1 · AUXILIARES**

`_BARRAS` (línea 43) — Código de barras para unir el mismo ítem entre empresas (homologación). Sin código de barras, con 'UF' o repetido dentro de su empresa: no cruza con ningún otro ítem

```
CASE WHEN NULLIF(TRIM("BARRAS"), '') IS NULL OR UPPER(TRIM("BARRAS")) = 'UF'
     OR COUNT(*) OVER (PARTITION BY "EMPRESA", TRIM("BARRAS")) > 1
THEN 'SIN CRUCE ' || "EMPRESA" || ' ' || "CODIGO_ITEM"
ELSE TRIM("BARRAS") END
```

`_DLT PROVEEDOR` (línea 50) — DLT del proveedor que le toca al ítem: con BACKORDERS el DLT máximo (incluye el tiempo de backorder), sin BACKORDERS el mínimo. Sin proveedor con DLT = 0.

```
COALESCE(CASE WHEN COALESCE("BACKORDERS", 0) > 0 THEN "_DLT MAX PROVEEDOR"
ELSE "_DLT MIN PROVEEDOR" END, 0)
```

**Paso 2 · HOMOLOGACIÓN (la empresa que planifica toma los datos de la otra, por el mismo codigo de barras)**

`DIAS INV 1 AÑO` (línea 60) — DIAS INV 1 AÑO: AUTOLLANTA (ROADWING PESADO) y STOX (CST MOTO) toman los días de la otra empresa

```
CASE
    WHEN "EMPRESA" = 'AUTOLLANTA' THEN COALESCE(MAX("DIAS INV 1 AÑO") FILTER (WHERE "EMPRESA" = 'STOX' AND "PROPIEDAD" = 'ROADWING PESADO') OVER (PARTITION BY "_BARRAS"), "DIAS INV 1 AÑO")
    WHEN "EMPRESA" = 'STOX'       THEN COALESCE(MAX("DIAS INV 1 AÑO") FILTER (WHERE "EMPRESA" = 'MAXXIMUNDO' AND "MARCA" = 'CST' AND "GRUPO" = 'LLANTAS MOTO') OVER (PARTITION BY "_BARRAS"), "DIAS INV 1 AÑO")
    ELSE "DIAS INV 1 AÑO"
END
```

`DIAS INV 90D` (línea 67) — DIAS INV 90D: igual que DIAS INV 1 AÑO

```
CASE
    WHEN "EMPRESA" = 'AUTOLLANTA' THEN COALESCE(MAX("DIAS INV 90D") FILTER (WHERE "EMPRESA" = 'STOX' AND "PROPIEDAD" = 'ROADWING PESADO') OVER (PARTITION BY "_BARRAS"), "DIAS INV 90D")
    WHEN "EMPRESA" = 'STOX'       THEN COALESCE(MAX("DIAS INV 90D") FILTER (WHERE "EMPRESA" = 'MAXXIMUNDO' AND "MARCA" = 'CST' AND "GRUPO" = 'LLANTAS MOTO') OVER (PARTITION BY "_BARRAS"), "DIAS INV 90D")
    ELSE "DIAS INV 90D"
END
```

`COSTO PROM` (línea 74) — COSTO PROM, ULT. COSTO y P. LISTA salen del COMERCIALIZADOR (si allá está en 0 o vacío, queda el propio)

```
CASE
    WHEN "EMPRESA" = 'AUTOLLANTA' THEN COALESCE(NULLIF(MAX("COSTO PROM") FILTER (WHERE "EMPRESA" = 'STOX' AND "PROPIEDAD" = 'ROADWING PESADO') OVER (PARTITION BY "_BARRAS"), 0), "COSTO PROM")
    WHEN "EMPRESA" = 'STOX'       THEN COALESCE(NULLIF(MAX("COSTO PROM") FILTER (WHERE "EMPRESA" = 'MAXXIMUNDO' AND "MARCA" = 'CST' AND "GRUPO" = 'LLANTAS MOTO') OVER (PARTITION BY "_BARRAS"), 0), "COSTO PROM")
    ELSE "COSTO PROM"
END
```

`ULT. COSTO` (línea 80)

```
CASE
    WHEN "EMPRESA" = 'AUTOLLANTA' THEN COALESCE(NULLIF(MAX("ULT. COSTO") FILTER (WHERE "EMPRESA" = 'STOX' AND "PROPIEDAD" = 'ROADWING PESADO') OVER (PARTITION BY "_BARRAS"), 0), "ULT. COSTO")
    WHEN "EMPRESA" = 'STOX'       THEN COALESCE(NULLIF(MAX("ULT. COSTO") FILTER (WHERE "EMPRESA" = 'MAXXIMUNDO' AND "MARCA" = 'CST' AND "GRUPO" = 'LLANTAS MOTO') OVER (PARTITION BY "_BARRAS"), 0), "ULT. COSTO")
    ELSE "ULT. COSTO"
END
```

`P. LISTA` (línea 86)

```
CASE
    WHEN "EMPRESA" = 'AUTOLLANTA' THEN COALESCE(NULLIF(MAX("P. LISTA") FILTER (WHERE "EMPRESA" = 'STOX' AND "PROPIEDAD" = 'ROADWING PESADO') OVER (PARTITION BY "_BARRAS"), 0), "P. LISTA")
    WHEN "EMPRESA" = 'STOX'       THEN COALESCE(NULLIF(MAX("P. LISTA") FILTER (WHERE "EMPRESA" = 'MAXXIMUNDO' AND "MARCA" = 'CST' AND "GRUPO" = 'LLANTAS MOTO') OVER (PARTITION BY "_BARRAS"), 0), "P. LISTA")
    ELSE "P. LISTA"
END
```

`ULTIMO FOB` (línea 93) — ULTIMO FOB sale del IMPORTADOR: IKONIX lo toma de MAXXIMUNDO (si allá está en 0 o vacío, queda el propio)

```
CASE
    WHEN "EMPRESA" = 'IKONIX' THEN COALESCE(NULLIF(MAX("ULTIMO FOB") FILTER (WHERE "EMPRESA" = 'MAXXIMUNDO' AND "MARCA" IN ('UYUSTOOLS', 'DONGCHENG', 'SATA')) OVER (PARTITION BY "_BARRAS"), 0), "ULTIMO FOB")
    ELSE "ULTIMO FOB"
END
```

`DLT` (línea 99) — DLT: el del proveedor; si quedó en 0, el promedio del DLT de los ítems de la misma MARCA que sí tienen

```
CASE
    WHEN "_DLT PROVEEDOR" = 0 AND "MARCA" IS NOT NULL
        THEN COALESCE(AVG("_DLT PROVEEDOR") FILTER (WHERE "_DLT PROVEEDOR" > 0) OVER (PARTITION BY "MARCA"), 0)
    ELSE "_DLT PROVEEDOR"
END
```

**Paso 3 · DÍAS MÍNIMOS**

`DIAS INV 1 AÑO` (línea 108) — Si el ítem tiene más de 4 unidades en stock y un DIAS INV está en 0, pasa a 1

```
CASE WHEN COALESCE("EN STOCK", 0) > 4 AND COALESCE("DIAS INV 1 AÑO", 0) = 0 THEN 1
ELSE "DIAS INV 1 AÑO" END
```

`DIAS INV 90D` (línea 111)

```
CASE WHEN COALESCE("EN STOCK", 0) > 4 AND COALESCE("DIAS INV 90D", 0) = 0 THEN 1
ELSE "DIAS INV 90D" END
```

**Paso 4 · STOCK, DEMANDA, ADU Y FACTORES**

`STOCK TOTAL` (línea 117) — STOCK TOTAL = EN STOCK + TRANSITOS TOTAL + PEDIDOS + BACKORDERS   (vacíos = 0)

```
COALESCE("EN STOCK", 0) + COALESCE("TRANSITOS TOTAL", 0)
+ COALESCE("PEDIDOS", 0) + COALESCE("BACKORDERS", 0)
```

`DEMANDA MES - AÑO` (línea 121) — DEMANDA MES - AÑO = UN (#) - AÑO * 30 / DIAS INV 1 AÑO   (0 si no hay días)

```
COALESCE("UN (#) - AÑO" * 30 / NULLIF("DIAS INV 1 AÑO", 0), 0)
```

`DEMANDA MES 90D` (línea 124) — DEMANDA MES 90D = UN (#) - 90D * 30 / DIAS INV 90D   (0 si no hay días)

```
COALESCE("UN (#) - 90D" * 30 / NULLIF("DIAS INV 90D", 0), 0)
```

`ADU BASE` (línea 127) — ADU BASE = UN (#) - AÑO / DIAS INV 1 AÑO   (demanda diaria del año; 0 si no hay días)

```
COALESCE("UN (#) - AÑO" / NULLIF("DIAS INV 1 AÑO", 0), 0)
```

`ADU 90 DÍAS` (línea 130) — ADU 90 DÍAS = UN (#) - 90D / DIAS INV 90D   (= DEMANDA MES 90D / 30; 0 si no hay días)

```
COALESCE("UN (#) - 90D" / NULLIF("DIAS INV 90D", 0), 0)
```

`% VARIACIÓN DEMANDA` (línea 133) — % VARIACIÓN DEMANDA = (demanda diaria 90D / demanda diaria del año - 1) * 100   (0 si no se puede)

```
COALESCE(("UN (#) - 90D" * NULLIF("DIAS INV 1 AÑO", 0)
/ NULLIF("DIAS INV 90D" * "UN (#) - AÑO", 0) - 1) * 100, 0)
```

`ADU SIN PICOS` (línea 137) — ADU SIN PICOS = el de core.ddmrp_ventas_picos (solo informativo; 0 si no tiene ventas)

```
COALESCE("_ADU SIN PICOS", 0)
```

`VF` (línea 141) — VF (factor de variabilidad) según el CV de las ventas: <= 0.5 -> parámetro 7 (0.2) | <= 1 -> parámetro 8 (0.4) | más -> parámetro 9 (0.6) | sin ventas o CV = 0 -> 0.20

```
CASE
    WHEN NOT "_EN VENTAS PICOS" OR "_CV" = 0 THEN 0.20
    WHEN "_CV" <= 0.5 THEN (SELECT ddmrp_valor_num::numeric FROM core.ddmrp_parametros WHERE ddmrp_id = 7)
    WHEN "_CV" <= 1   THEN (SELECT ddmrp_valor_num::numeric FROM core.ddmrp_parametros WHERE ddmrp_id = 8)
    ELSE                   (SELECT ddmrp_valor_num::numeric FROM core.ddmrp_parametros WHERE ddmrp_id = 9)
END
```

`LTF` (línea 150) — LTF (factor de lead time) según el DLT: <= 60 -> parámetro 6 (0.6) | <= 100 -> parámetro 5 (0.4) | más -> parámetro 4 (0.2) | sin DLT -> 0.20

```
CASE
    WHEN "DLT" = 0    THEN 0.20
    WHEN "DLT" <= 60  THEN (SELECT ddmrp_valor_num::numeric FROM core.ddmrp_parametros WHERE ddmrp_id = 6)
    WHEN "DLT" <= 100 THEN (SELECT ddmrp_valor_num::numeric FROM core.ddmrp_parametros WHERE ddmrp_id = 5)
    ELSE                   (SELECT ddmrp_valor_num::numeric FROM core.ddmrp_parametros WHERE ddmrp_id = 4)
END
```

`MESES EN PISO X CATEGORIA` (línea 158) — MESES EN PISO X CATEGORIA: 3 meses si el PARETO es A o B, si no 2

```
CASE WHEN "CLASIF. PARETO" IN ('A', 'B') THEN 3 ELSE 2 END
```

`P. LISTA VS ULT.COSTO` (línea 161) — P. LISTA VS ULT.COSTO = (P. LISTA - ULT. COSTO) * 100 / P. LISTA   (sin ULT. COSTO = 0; sin P. LISTA = 0)

```
COALESCE(("P. LISTA" - COALESCE("ULT. COSTO", 0)) * 100 / NULLIF("P. LISTA", 0), 0)
```

**Paso 5 · MAX ADU Y NFP**

`MAX ADU` (línea 167) — MAX ADU = MAX(ADU BASE; ADU 90 DÍAS)

```
GREATEST("ADU BASE", "ADU 90 DÍAS")
```

`FLUJO NETO (NFP)` (línea 170) — FLUJO NETO (NFP) = STOCK TOTAL

```
"STOCK TOTAL"
```

`# MES INV TOTAL SEGUN DEMANDA 90D` (línea 174) — # MES INV TOTAL SEGUN DEMANDA 90D = STOCK TOTAL / DEMANDA MES 90D (sin ventas en el año ni en 90 días y con stock = 9999; sin demanda = 0)

```
CASE
    WHEN COALESCE("UN (#) - AÑO", 0) = 0 AND COALESCE("UN (#) - 90D", 0) = 0 AND "STOCK TOTAL" > 0 THEN 9999
    ELSE COALESCE("STOCK TOTAL" * NULLIF("DIAS INV 90D", 0) / NULLIF("UN (#) - 90D" * 30, 0), 0)
END
```

`MESES EN PISO + DLT X CATEGORIA CON MAX ADU` (línea 180) — MESES EN PISO + DLT X CATEGORIA CON MAX ADU = DLT / 30 + MESES EN PISO X CATEGORIA

```
"DLT" / 30 + "MESES EN PISO X CATEGORIA"
```

`ZONA ROJA BASE` (línea 184) — Zonas del buffer (Excel: roja y amarilla con ADU BASE, verde con ADU 90 DÍAS) ZONA ROJA BASE = DLT * ADU BASE * LTF

```
"DLT" * "ADU BASE" * "LTF"
```

`ZONA AMARILLA` (línea 187) — ZONA AMARILLA = DLT * ADU BASE

```
"DLT" * "ADU BASE"
```

`ZONA VERDE` (línea 190) — ZONA VERDE = ADU 90 DÍAS * 30

```
"ADU 90 DÍAS" * 30
```

`_OBS ROJA BASE` (línea 193) — OBSERVACIONES (lógica del ddmrp anterior, con el ADU CON PICOS de core.ddmrp_ventas_picos): zona roja base

```
ROUND(COALESCE("_ADU CON PICOS", 0) * "DLT" * "LTF", 2)
```

**Paso 6 · MESES QUE CUBRE CADA CANTIDAD Y VALIDADOR**

`# MESES EN STOCK CON MAX ADU` (línea 198) — # MESES EN STOCK CON MAX ADU = EN STOCK / MAX ADU / 30   (0 si no hay ADU)

```
COALESCE(COALESCE("EN STOCK", 0) / NULLIF("MAX ADU", 0) / 30, 0)
```

`MESES STOCK EN SEGÚN ADU` (línea 201) — MESES STOCK EN SEGÚN ADU = EN STOCK / ADU BASE / 30   (0 si no hay ADU BASE)

```
COALESCE(COALESCE("EN STOCK", 0) / NULLIF("ADU BASE", 0) / 30, 0)
```

`# MESES EN TRANSITO` (línea 204) — # MESES EN TRANSITO = TRANSITOS TOTAL / MAX ADU / 30

```
COALESCE(COALESCE("TRANSITOS TOTAL", 0) / NULLIF("MAX ADU", 0) / 30, 0)
```

`# MESES EN PEDIDOS` (línea 207) — # MESES EN PEDIDOS = PEDIDOS / MAX ADU / 30

```
COALESCE(COALESCE("PEDIDOS", 0) / NULLIF("MAX ADU", 0) / 30, 0)
```

`# MESES EN BACK ORDERS` (línea 210) — # MESES EN BACK ORDERS = BACKORDERS / MAX ADU / 30

```
COALESCE(COALESCE("BACKORDERS", 0) / NULLIF("MAX ADU", 0) / 30, 0)
```

`# MESES EN STOCK TOTALSEGUN ADU` (línea 213) — # MESES EN STOCK TOTALSEGUN ADU = STOCK TOTAL / ADU BASE / 30

```
COALESCE("STOCK TOTAL" / NULLIF("ADU BASE", 0) / 30, 0)
```

`# MESES EN STOCK TOTAL CON MAX ADU` (línea 216) — # MESES EN STOCK TOTAL CON MAX ADU = STOCK TOTAL / MAX ADU / 30

```
COALESCE("STOCK TOTAL" / NULLIF("MAX ADU", 0) / 30, 0)
```

`STOCK PROYECTADO DLT CON MAX ADU` (línea 219) — STOCK PROYECTADO DLT CON MAX ADU = STOCK TOTAL - DLT * MAX ADU

```
"STOCK TOTAL" - "DLT" * "MAX ADU"
```

`VALIDADOR` (línea 222) — VALIDADOR

```
CASE
    WHEN "STOCK TOTAL" = 0 AND "MAX ADU" = 0 THEN 'REVISAR PARA INACTIVAR'
    WHEN "STOCK TOTAL" = 0 AND "MAX ADU" > 0 THEN 'PEDIR MESES X CATEGORIA'
    WHEN "STOCK TOTAL" > 0 AND "MAX ADU" = 0 THEN 'INFINITO REVISAR FALTA DE VENTAS'
    WHEN "STOCK TOTAL" > 0 AND "MAX ADU" > 0 THEN 'PEDIR BAJO CALCULO'
    ELSE 'FALSO'
END
```

`ZONA ROJA SEGURIDAD` (línea 231) — ZONA ROJA SEGURIDAD = ZONA ROJA BASE * VF

```
"ZONA ROJA BASE" * "VF"
```

`TAMAÑO 3 MESES SEGÚN MAX ADU` (línea 234) — TAMAÑO 3 MESES SEGÚN MAX ADU = MAX ADU * 90

```
"MAX ADU" * 90
```

`FLUJO NETO (NFP) AJUSTADO` (línea 237) — FLUJO NETO (NFP) AJUSTADO = NFP - DLT * MAX ADU   (0 si queda negativo)

```
GREATEST("FLUJO NETO (NFP)" - "DLT" * "MAX ADU", 0)
```

`FLUJO NETO (NFP) AJUSTADO JP` (línea 240) — FLUJO NETO (NFP) AJUSTADO JP = NFP - MAX ADU * DLT / 3   (0 si queda negativo)

```
GREATEST("FLUJO NETO (NFP)" - "MAX ADU" * "DLT" / 3, 0)
```

`_OBS TOG` (línea 243) — OBSERVACIONES (lógica anterior): TOG, NFP y stock proyectado con el ADU con picos (ciclo = parámetro 3)

```
"_OBS ROJA BASE" + ROUND("_OBS ROJA BASE" * "VF", 2) + ROUND(COALESCE("_ADU CON PICOS", 0) * "DLT", 2)
+ GREATEST(ROUND(COALESCE("_ADU CON PICOS", 0)
                 * (SELECT ddmrp_valor_num::numeric FROM core.ddmrp_parametros WHERE ddmrp_id = 3), 2),
           "_OBS ROJA BASE")
```

`_OBS NFP` (línea 248)

```
"STOCK TOTAL" - COALESCE("_ADU CON PICOS", 0) * "DLT"
```

`_OBS STOCK PROY` (línea 250)

```
ROUND("STOCK TOTAL" - "DLT" * COALESCE("_ADU CON PICOS", 0), 2)
```

**Paso 7 · MESES DE STOCK Y ZONAS**

`_MES DE STOCK` (línea 257) — Meses que cubre el stock proyectado (número; vacío = infinito). Lo usa # MES DE STOCK PROYECT MAX ADU DLT. REVISAR PARA INACTIVAR -> 0 | PEDIR MESES X CATEGORIA -> MESES EN PISO X CATEGORIA PEDIR BAJO CALCULO -> STOCK PROYECTADO DLT CON MAX ADU / MAX ADU / 30 | INFINITO... -> vacío

```
CASE "VALIDADOR"
    WHEN 'REVISAR PARA INACTIVAR'  THEN 0
    WHEN 'PEDIR MESES X CATEGORIA' THEN "MESES EN PISO X CATEGORIA"
    WHEN 'PEDIR BAJO CALCULO'      THEN "STOCK PROYECTADO DLT CON MAX ADU" / "MAX ADU" / 30
    WHEN 'FALSO'                   THEN 0
END
```

`ZONA ROJA (TOR)` (línea 265) — ZONA ROJA (TOR) = ZONA ROJA BASE + ZONA ROJA SEGURIDAD

```
"ZONA ROJA BASE" + "ZONA ROJA SEGURIDAD"
```

`_OBS TAMAÑO PEDIDO` (línea 268) — OBSERVACIONES (lógica anterior): tamaño de pedido = TOG - NFP si NFP <= TOG (mínimo 0), si no 0

```
CASE WHEN "_OBS NFP" <= "_OBS TOG" THEN GREATEST("_OBS TOG" - "_OBS NFP", 0) ELSE 0 END
```

**Paso 8 · MESES DE STOCK PROYECTADO, ZONA AMARILLA Y OBSERVACIONES**

`# MES DE STOCK PROYECT MAX ADU DLT` (línea 274) — # MES DE STOCK PROYECT MAX ADU DLT: los meses del stock proyectado, o INFINITO si no hay ventas

```
CASE WHEN "VALIDADOR" = 'INFINITO REVISAR FALTA DE VENTAS' THEN 'INFINITO'
ELSE "_MES DE STOCK"::text END
```

`LIMITE ZONA AMARILLA (TOY)` (línea 278) — LIMITE ZONA AMARILLA (TOY) = ZONA AMARILLA + ZONA ROJA (TOR)

```
"ZONA AMARILLA" + "ZONA ROJA (TOR)"
```

`OBSERVACIONES` (línea 281) — OBSERVACIONES: INACTIVAR si el tamaño de pedido es 0 y no hay stock | LIQUIDAR si es 0 y queda stock proyectado

```
CASE
    WHEN "_OBS TAMAÑO PEDIDO" = 0 AND "STOCK TOTAL" = 0      THEN 'INACTIVAR'
    WHEN "_OBS TAMAÑO PEDIDO" = 0 AND "_OBS STOCK PROY" <> 0 THEN 'LIQUIDAR'
    ELSE '-'
END
```

**Paso 9 · MESES X PEDIR TOTAL Y TAMAÑO DEL BUFFER**

`MESES X PEDIR TOTAL` (línea 297) — MESES X PEDIR TOTAL = MESES EN PISO X CATEGORIA - # MES DE STOCK PROYECT MAX ADU DLT (Excel: =SI.ERROR(SI(Y(BD>=0;BD<=BF);BF-BD;SI(Y(BD>=0;BD>BF);0;SI(BD<0;BF;"e")));0) BD = # MES DE STOCK PROYECT MAX ADU DLT, BF = MESES EN PISO X CATEGORIA) si # MES DE STOCK es INFINITO (sin ventas)                         -> 0 si # MES DE STOCK es 0 o más y menor o igual a MESES EN PISO       -> MESES EN PISO X CATEGORIA - # MES DE STOCK si # MES DE STOCK es mayor a MESES EN PISO                         -> 0 si # MES DE STOCK es negativo                                      -> MESES EN PISO X CATEGORIA cualquier otro caso                                                -> 0

```
CASE
    WHEN "# MES DE STOCK PROYECT MAX ADU DLT" = 'INFINITO' THEN 0
    WHEN COALESCE("# MES DE STOCK PROYECT MAX ADU DLT"::numeric, 0) >= 0
     AND COALESCE("# MES DE STOCK PROYECT MAX ADU DLT"::numeric, 0) <= "MESES EN PISO X CATEGORIA"
        THEN "MESES EN PISO X CATEGORIA" - COALESCE("# MES DE STOCK PROYECT MAX ADU DLT"::numeric, 0)
    WHEN COALESCE("# MES DE STOCK PROYECT MAX ADU DLT"::numeric, 0) >= 0
     AND COALESCE("# MES DE STOCK PROYECT MAX ADU DLT"::numeric, 0) > "MESES EN PISO X CATEGORIA"
        THEN 0
    WHEN COALESCE("# MES DE STOCK PROYECT MAX ADU DLT"::numeric, 0) < 0
        THEN "MESES EN PISO X CATEGORIA"
    ELSE 0
END
```

`TAMAÑO BUFFER (TOG)` (línea 312) — TAMAÑO BUFFER (TOG) = ZONA VERDE + LIMITE ZONA AMARILLA (TOY)

```
"ZONA VERDE" + "LIMITE ZONA AMARILLA (TOY)"
```

**Paso 10 · PEDIDOS DDMRP**

`PEDIDO ESTANDAR DDMRP` (línea 318) — PEDIDO ESTANDAR DDMRP = REDONDEA.PAR(TOG - NFP) si el NFP es menor al TOG; 0 si el NFP es mayor (Excel: =SI(Y(TOG=0; NFP=0); 0; SI(Y(TOG>=0; NFP>=0; NFP>TOG); 0; SI(Y(TOG>=0; NFP>=0; NFP<TOG); REDONDEA.PAR(TOG-NFP); "E"))))

```
CASE
    WHEN "TAMAÑO BUFFER (TOG)" = 0 AND "FLUJO NETO (NFP)" = 0 THEN 0
    WHEN "TAMAÑO BUFFER (TOG)" >= 0 AND "FLUJO NETO (NFP)" >= 0 AND "FLUJO NETO (NFP)" > "TAMAÑO BUFFER (TOG)" THEN 0
    WHEN "TAMAÑO BUFFER (TOG)" >= 0 AND "FLUJO NETO (NFP)" >= 0 AND "FLUJO NETO (NFP)" < "TAMAÑO BUFFER (TOG)"
        THEN PAR("TAMAÑO BUFFER (TOG)" - "FLUJO NETO (NFP)")
END
```

`PEDIDO AJUSTADO DDMRP` (línea 326) — PEDIDO AJUSTADO DDMRP = igual, con FLUJO NETO (NFP) AJUSTADO

```
CASE
    WHEN "TAMAÑO BUFFER (TOG)" = 0 AND "FLUJO NETO (NFP) AJUSTADO" = 0 THEN 0
    WHEN "TAMAÑO BUFFER (TOG)" >= 0 AND "FLUJO NETO (NFP) AJUSTADO" >= 0 AND "FLUJO NETO (NFP) AJUSTADO" > "TAMAÑO BUFFER (TOG)" THEN 0
    WHEN "TAMAÑO BUFFER (TOG)" >= 0 AND "FLUJO NETO (NFP) AJUSTADO" >= 0 AND "FLUJO NETO (NFP) AJUSTADO" < "TAMAÑO BUFFER (TOG)"
        THEN PAR("TAMAÑO BUFFER (TOG)" - "FLUJO NETO (NFP) AJUSTADO")
END
```

`PEDIDO AJUSTADO DDMRP JP` (línea 334) — PEDIDO AJUSTADO DDMRP JP = igual, con FLUJO NETO (NFP) AJUSTADO JP

```
CASE
    WHEN "TAMAÑO BUFFER (TOG)" = 0 AND "FLUJO NETO (NFP) AJUSTADO JP" = 0 THEN 0
    WHEN "TAMAÑO BUFFER (TOG)" >= 0 AND "FLUJO NETO (NFP) AJUSTADO JP" >= 0 AND "FLUJO NETO (NFP) AJUSTADO JP" > "TAMAÑO BUFFER (TOG)" THEN 0
    WHEN "TAMAÑO BUFFER (TOG)" >= 0 AND "FLUJO NETO (NFP) AJUSTADO JP" >= 0 AND "FLUJO NETO (NFP) AJUSTADO JP" < "TAMAÑO BUFFER (TOG)"
        THEN PAR("TAMAÑO BUFFER (TOG)" - "FLUJO NETO (NFP) AJUSTADO JP")
END
```

**Paso 11 · PEDIDOS AJUSTADOS A 3 MESES**

`PEDIDO ESTANDAR DDMRP AJUS TAMAÑO MAX 3 MESES` (línea 345) — PEDIDO ESTANDAR DDMRP AJUS TAMAÑO MAX 3 MESES: el pedido, pero a lo más el tamaño de 3 meses (Excel: =SI(Y(PEDIDO=0; 3 MESES=0); 0; SI(PEDIDO > 3 MESES; 3 MESES; PEDIDO)); si el pedido es "E" queda el de 3 meses)

```
CASE
    WHEN "PEDIDO ESTANDAR DDMRP" = 0 AND "TAMAÑO 3 MESES SEGÚN MAX ADU" = 0 THEN 0
    WHEN "PEDIDO ESTANDAR DDMRP" IS NULL OR "PEDIDO ESTANDAR DDMRP" > "TAMAÑO 3 MESES SEGÚN MAX ADU"
        THEN "TAMAÑO 3 MESES SEGÚN MAX ADU"
    ELSE "PEDIDO ESTANDAR DDMRP"
END
```

`PEDIDO AJUSTADO DDMRP AJUS TAMAÑO MAX 3 MESES` (línea 353) — PEDIDO AJUSTADO DDMRP AJUS TAMAÑO MAX 3 MESES: igual, con el PEDIDO AJUSTADO DDMRP

```
CASE
    WHEN "PEDIDO AJUSTADO DDMRP" = 0 AND "TAMAÑO 3 MESES SEGÚN MAX ADU" = 0 THEN 0
    WHEN "PEDIDO AJUSTADO DDMRP" IS NULL OR "PEDIDO AJUSTADO DDMRP" > "TAMAÑO 3 MESES SEGÚN MAX ADU"
        THEN "TAMAÑO 3 MESES SEGÚN MAX ADU"
    ELSE "PEDIDO AJUSTADO DDMRP"
END
```

**Paso 12 · PEDIDO A PISO**

`PEDIDO SUGERIDO AJUSTADO A PISO` (línea 363) — PEDIDO SUGERIDO AJUSTADO A PISO = REDONDEA.PAR(MESES X PEDIR TOTAL * MAX ADU * 30)

```
PAR("MESES X PEDIR TOTAL" * "MAX ADU" * 30)
```

**Paso 13 · MESES DEL PEDIDO**

`# DE MESES DEL PEDIDO SEGÚN MAX ADU` (línea 368) — # DE MESES DEL PEDIDO SEGÚN MAX ADU = PEDIDO SUGERIDO AJUSTADO A PISO / MAX ADU / 30   (0 si no hay ADU)

```
COALESCE("PEDIDO SUGERIDO AJUSTADO A PISO" / NULLIF("MAX ADU", 0) / 30, 0)
```
