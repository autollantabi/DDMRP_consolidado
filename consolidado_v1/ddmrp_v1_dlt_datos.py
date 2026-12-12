# =============================================================================
# Ventana "Tiempos DLT por proveedor" -> parte de DATOS (sin Qt): lectura, guardado y constantes.
#
# Muestra la tabla core.ddmrp_proveedores_dlt (se llena A MANO: ningún script carga los tiempos) y deja
# agregar filas, quitar filas y cambiar los tiempos. Al guardar:
#   1. se aplican los cambios (todo en una sola transacción: si algo falla no se guarda nada)
#   2. se recalculan DLT MAX y DLT MIN de toda la tabla con la MISMA fórmula de
#      tablas_resumen\ddmrp_proveedores_dlt.py (se usa su SQL_DLT, así hay una sola fórmula):
#        DLT MAX = confirmación + producción + backorder + coord. booking + tránsito + aduana
#        DLT MIN = DLT MAX sin el backorder                     (un tiempo vacío cuenta como 0)
#   3. la ventana del consolidado vuelve a calcular las pestañas de grupos con el nuevo DLT.
# El NOMBRE del proveedor solo se muestra (no está en la tabla): sale de core.ddmrp_proveedor_item
# (proveedor 1 y 2 del ítem) y, si no está ahí, de core.hec_importaciones.
# =============================================================================
import sys
from pathlib import Path

import psycopg2

CARPETA_V1 = Path(__file__).resolve().parent                     # ...\consolidado_v1 (conection y tablas_resumen adentro)
for carpeta in (CARPETA_V1 / "conection", CARPETA_V1 / "tablas_resumen"):
    if str(carpeta) not in sys.path:
        sys.path.insert(0, str(carpeta))
from config import POSTGRES

import ddmrp_proveedores_dlt                      # SQL_DLT: la fórmula de DLT MAX y DLT MIN (una sola)

TABLA = f"{ddmrp_proveedores_dlt.PG_SCHEMA}.{ddmrp_proveedores_dlt.PG_TABLA}"

# Columnas de la ventana: (columna de la tabla, título). None = solo se muestra (no se guarda).
COL_EMPRESA, COL_CODIGO, COL_NOMBRE = 0, 1, 2
TIEMPOS = [
    ("ddmrp_tiempo_confi_pedido",  "CONFIRMACIÓN\nPEDIDO"),
    ("ddmrp_tiempo_producccion",   "PRODUCCIÓN"),
    ("ddmrp_tiempo_backorder",     "BACKORDER"),
    ("ddmrp_tiempo_coord_booking", "COORD.\nBOOKING"),
    ("ddmrp_tiempo_transito",      "TRÁNSITO"),
    ("ddmrp_tiempo_aduana",        "ADUANA"),
]
COLUMNAS = ([("ddmrp_empresa", "EMPRESA"), ("ddmrp_codigo_proveedor", "CÓDIGO\nPROVEEDOR"), (None, "NOMBRE PROVEEDOR")]
            + TIEMPOS + [(None, "DLT MAX"), (None, "DLT MIN")])
PRIMER_TIEMPO = 3
COL_DLT_MAX, COL_DLT_MIN = len(COLUMNAS) - 2, len(COLUMNAS) - 1
SIN_BACKORDER = [c for c, _ in TIEMPOS if c != "ddmrp_tiempo_backorder"]   # los que suma el DLT MIN
# Los mismos que avisa ddmrp_proveedores_dlt.py: en 0 o vacíos el DLT queda incompleto
OBLIGATORIOS = ["ddmrp_tiempo_producccion", "ddmrp_tiempo_transito", "ddmrp_tiempo_aduana"]
ANCHOS = [115, 130, 330] + [100] * len(TIEMPOS) + [85, 85]

COLOR_NUEVA      = "#E2EFDA"     # fila agregada (sin guardar)
COLOR_CAMBIADA   = "#FFF2CC"     # celda cambiada (sin guardar)
COLOR_INCOMPLETO = "#FCE4E4"     # producción, tránsito o aduana en 0 / vacío
COLOR_REPETIDA   = "#FF9999"     # empresa + proveedor repetidos (no deja guardar)
COLOR_SOLO_VER   = "#F2F2F2"     # columnas que no se escriben (nombre, DLT)

SQL_LEER = f"""
SELECT ddmrp_id, ddmrp_empresa, ddmrp_codigo_proveedor, {", ".join(c for c, _ in TIEMPOS)}
FROM {TABLA}
ORDER BY ddmrp_empresa, ddmrp_codigo_proveedor
"""

SQL_NOMBRES = """
SELECT empresa, cod, MIN(nom)
FROM (SELECT empresa, cod_prov1 AS cod, nom_prov1 AS nom FROM core.ddmrp_proveedor_item
      UNION ALL
      SELECT empresa, cod_prov2, nom_prov2 FROM core.ddmrp_proveedor_item) x
WHERE cod IS NOT NULL AND nom IS NOT NULL
GROUP BY empresa, cod
"""

SQL_NOMBRES_IMPORTACIONES = """
SELECT heim_codigoproveedor, MIN(heim_proveedor)
FROM core.hec_importaciones
WHERE heim_codigoproveedor IS NOT NULL AND heim_proveedor IS NOT NULL
GROUP BY heim_codigoproveedor
"""


# =============================================================================
# Base de datos
# =============================================================================
def leer():
    """Filas de la tabla [{"id", columna: valor}], empresas conocidas y nombres de proveedores (solo lectura)."""
    with psycopg2.connect(**POSTGRES) as conn:
        conn.set_session(readonly=True)
        with conn.cursor() as cur:
            cur.execute(SQL_LEER)
            nombres_col = ["id"] + [d[0] for d in cur.description][1:]
            filas = [dict(zip(nombres_col, f)) for f in cur.fetchall()]
            cur.execute(SQL_NOMBRES)
            por_empresa = {(e, c): n for e, c, n in cur.fetchall()}
            cur.execute(SQL_NOMBRES_IMPORTACIONES)
            por_codigo = dict(cur.fetchall())
            cur.execute("SELECT DISTINCT dit_empresa FROM core.dim_item WHERE dit_empresa IS NOT NULL ORDER BY 1")
            empresas = [e for (e,) in cur.fetchall()]
    for (e, c), n in por_empresa.items():                 # si no está en la empresa, el de otra empresa
        por_codigo.setdefault(c, n)
    return filas, empresas, por_empresa, por_codigo


def sentencias(nuevas, cambiadas, quitadas):
    """Lo que se ejecuta al guardar: [(sql, parámetros)], en orden. Al final, DLT MAX y MIN de toda la tabla."""
    lista = []
    if quitadas:
        lista.append((f"DELETE FROM {TABLA} WHERE ddmrp_id = ANY(%s)", (list(quitadas),)))
    for id_fila, valores in cambiadas:
        columnas = list(valores)
        lista.append((f"UPDATE {TABLA} SET " + ", ".join(f"{c} = %s" for c in columnas) + " WHERE ddmrp_id = %s",
                      tuple(valores[c] for c in columnas) + (id_fila,)))
    for valores in nuevas:                                 # ddmrp_id se llena solo (valor por defecto de la tabla)
        columnas = list(valores)
        lista.append((f"INSERT INTO {TABLA} ({', '.join(columnas)}) VALUES ({', '.join(['%s'] * len(columnas))})",
                      tuple(valores[c] for c in columnas)))
    lista.append((ddmrp_proveedores_dlt.SQL_DLT, None))
    return lista


def guardar(nuevas, cambiadas, quitadas):
    """Aplica los cambios y recalcula DLT MAX / MIN, todo en UNA transacción (si algo falla, no se guarda nada)."""
    conn = psycopg2.connect(**POSTGRES)
    try:
        with conn:
            with conn.cursor() as cur:
                for sql, parametros in sentencias(nuevas, cambiadas, quitadas):
                    cur.execute(sql, parametros)
    finally:
        conn.close()




def a_numero(texto):
    """Texto de una celda de tiempo -> número (None si está vacía). Acepta coma o punto decimal."""
    texto = (texto or "").strip().replace(",", ".")
    return float(texto) if texto else None


def a_texto(valor):
    if valor is None:
        return ""
    return f"{valor:g}"

