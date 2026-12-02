# =============================================================================
# DDMRP CONSOLIDADO - v1  (una ventana con una pestaña por GRUPO DE PRODUCTO)
#
# Hace todos los cálculos del Excel "Reporte de Pedidos Consolidado (final, revisado 12-11-2026)" en
# UNA consulta SQL por grupo y los muestra en una ventana (con botón para exportar a Excel).
# Los cálculos son de SOLO LECTURA: no crean ni modifican tablas propias en el DWH. El botón
# "Actualizar todo" corre antes las tablas resumen del DDMRP (las mismas, en el mismo orden, que
# master_llantas.py y el DDMRP.bat). El botón "Tiempos DLT" es lo único que escribe a mano en el DWH:
# la tabla core.ddmrp_proveedores_dlt (tiempos de cada proveedor), y solo cuando se presiona Guardar.
#
# ARCHIVOS (carpeta DDMRP\consolidado_v1):
#   ddmrp_consolidado_v1.py  (este)  grupos de producto (pestañas), tablas resumen y programa  <- se ejecuta este
#   grupos\<grupo>\                   UNA CARPETA POR GRUPO DE PRODUCTO (pestaña de la ventana):
#       grupo.py                         qué ítems entran, columnas, grupos de columnas, colores, indicadores
#       consulta_principal.sql           consulta de los datos de origen (sin cálculos)
#       formulas.sql                     TODAS las fórmulas, en SQL, una por columna  <- cambiar fórmulas aquí
#   ddmrp_v1_motor.py                arma la consulta con las fórmulas (no se toca)
#   ddmrp_v1_ventana.py              cómo se dibuja la ventana, con Qt (PySide6) (normalmente no se toca)
#   ddmrp_v1_legible.py              pestaña Cálculos: muestra cada fórmula del .sql como fórmula de Excel
#   ddmrp_v1_excel.py                botón "Exportar a Excel": formato del Excel final (colores, formatos, anchos)
#   ddmrp_v1_dlt.py                  botón "Tiempos DLT": ver y editar core.ddmrp_proveedores_dlt (se llena a mano)
#   ddmrp_v1_ventana_tk.py           respaldo: la ventana anterior, con tkinter (no se usa)
# Usa además (compartidos con los otros scripts del DDMRP):
#   DDMRP\conection\config.py        conexión al DWH
#   DDMRP\master_llantas.py          la lista de tablas resumen (PROCESOS) y su orden
#   DDMRP\tablas_resumen\            los scripts de las tablas resumen
# =============================================================================
import importlib.util
import logging
import re
import sys
from decimal import Decimal
from pathlib import Path

import pandas as pd
import psycopg2

CARPETA_V1 = Path(__file__).resolve().parent                     # ...\DDMRP\consolidado_v1
CARPETA_DDMRP = CARPETA_V1.parent                                 # ...\DDMRP
CARPETA_GRUPOS = CARPETA_V1 / "grupos"
sys.path.insert(0, str(CARPETA_DDMRP))                            # master_llantas.py
sys.path.insert(0, str(CARPETA_DDMRP / "conection"))              # config.py (conexión al DWH)
sys.path.insert(0, str(CARPETA_DDMRP / "tablas_resumen"))         # tablas resumen y constantes de IKONIX
from config import POSTGRES

import ddmrp_v1_motor as motor
import ddmrp_v1_ventana

log = logging.getLogger("consolidado_v1")


# =============================================================================
# 1. GRUPOS DE PRODUCTO: una pestaña por grupo, en este orden.
#    Cada uno es una carpeta de consolidado_v1\grupos con grupo.py, consulta_principal.sql y formulas.sql.
#    Para agregar un grupo: copiar la carpeta de otro, ajustar sus 3 archivos y agregarlo aquí.
# =============================================================================
GRUPOS_PRODUCTO = [
    "llantas",
    "lubricantes",
    "herramientas",
]


# =============================================================================
# 2. TABLAS RESUMEN: las mismas que corren master_llantas.py y el DDMRP.bat, en el MISMO orden
#    (se toman de master_llantas.PROCESOS, así hay una sola lista). Son comunes a todos los grupos:
#    cada una calcula para todos los ítems.
# =============================================================================
def tablas_resumen():
    import master_llantas
    return list(master_llantas.PROCESOS)


def actualizar_tablas_resumen(avance=None):
    """Corre todas las tablas resumen en orden (como master_llantas.py: si una falla sigue con las
    demás y al final avisa). avance(n, total, nombre) se llama antes de cada una.
    Devuelve [(nombre, error)] de las que fallaron (vacío = todo bien)."""
    procesos = tablas_resumen()
    fallidos = []
    for n, (nombre, ejecutar) in enumerate(procesos, start=1):
        if avance:
            avance(n, len(procesos), nombre)
        log.info("=== Inicio %s ===", nombre)
        try:
            ejecutar()
            log.info("=== Fin %s ===", nombre)
        except Exception as error:                                # sigue con las demás, como el master
            log.exception("=== Error en %s ===", nombre)
            fallidos.append((nombre, str(error)))
    return fallidos


# =============================================================================
# 3. PROGRAMA (normalmente no se toca)
# =============================================================================
def cargar_grupo(carpeta):
    """Lee la configuración de un grupo (grupos\\<carpeta>\\grupo.py) y le agrega las rutas de sus archivos."""
    ruta = CARPETA_GRUPOS / carpeta
    spec = importlib.util.spec_from_file_location(f"grupo_{carpeta}", ruta / "grupo.py")
    grupo = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(grupo)
    grupo.CARPETA = ruta
    grupo.ARCHIVO_CONSULTA = ruta / "consulta_principal.sql"
    grupo.ARCHIVO_FORMULAS = ruta / "formulas.sql"
    grupo.FILTROS_DDMRP = filtros_de_consulta(grupo, sql_origen(grupo))   # tarjetas y embudo (del WHERE)
    return grupo


def sql_origen(grupo):
    """La consulta principal del grupo, tal cual está en consulta_principal.sql (sin el encabezado de
    comentarios ni el ; del final, porque va dentro de la consulta con las fórmulas)."""
    lineas = grupo.ARCHIVO_CONSULTA.read_text(encoding="utf-8").splitlines()
    while lineas and (not lineas[0].strip() or lineas[0].lstrip().startswith("--")):
        lineas.pop(0)
    return "\n".join(lineas).rstrip().rstrip(";").rstrip()


def _fuera_de_parentesis(texto):
    """Para cada posición: True si está fuera de paréntesis y de comillas."""
    nivel, comilla, fuera = 0, None, []
    for c in texto:
        if comilla:
            fuera.append(False)
            if c == comilla:
                comilla = None
            continue
        if c in "'\"":
            comilla = c
        elif c == "(":
            nivel += 1
        elif c == ")":
            nivel -= 1
        fuera.append(nivel == 0 and c not in "'\"")
    return fuera


def filtros_de_consulta(grupo, consulta):
    """Condiciones del WHERE principal (el último fuera de paréntesis) -> tarjetas de "Filtros fijos":
    [{"tarjeta", "valor", "sql", "descripcion"}], en orden."""
    texto = re.sub(r"--[^\n]*", " ", consulta)
    fuera = _fuera_de_parentesis(texto)
    wheres = [m.start() for m in re.finditer(r"\bWHERE\b", texto, re.IGNORECASE) if fuera[m.start()]]
    if not wheres:
        return []
    inicio = wheres[-1] + len("WHERE")
    cortes = [m.start() for m in re.finditer(r"\bAND\b", texto[inicio:], re.IGNORECASE) if fuera[inicio + m.start()]]
    partes, previo = [], inicio
    for c in cortes:
        partes.append(texto[previo:inicio + c])
        previo = inicio + c + 3
    partes.append(texto[previo:])
    etiquetas = getattr(grupo, "TARJETAS_FILTROS", {})
    filtros = []
    for parte in partes:
        cond = " ".join(parte.split()).rstrip(";").strip()
        if not cond:
            continue
        m = re.match(r"^(?:\w+\.)?(\w+)\s*(=|<>|!=|>=|<=|>|<|NOT\s+IN|IN|LIKE|ILIKE|IS)\s*(.*)$", cond, re.I | re.S)
        columna, derecha = (m.group(1), m.group(3)) if m else (cond, "")
        textos = re.findall(r"'([^']*)'", derecha)
        valor = " · ".join(textos) if textos else (derecha or cond)
        tarjeta, descripcion = etiquetas.get(columna, (columna.replace("dit_", "").upper(), ""))
        filtros.append({"tarjeta": tarjeta, "valor": valor, "sql": cond, "descripcion": descripcion})
    return filtros


def sql_embudo(grupo):
    """Cuántos ítems de core.dim_item quedan después de cada filtro (aplicados uno tras otro)."""
    conteos = ["COUNT(*)"] + [
        "COUNT(*) FILTER (WHERE " + " AND ".join(f["sql"] for f in grupo.FILTROS_DDMRP[:i + 1]) + ")"
        for i in range(len(grupo.FILTROS_DDMRP))
    ]
    return f"SELECT {', '.join(conteos)} FROM core.dim_item b"


def a_numero(valor):
    """Texto con número ('12.5') -> número; lo demás ('INFINITO') queda igual."""
    if isinstance(valor, Decimal):
        return float(valor)
    if isinstance(valor, str):
        try:
            return float(valor)
        except ValueError:
            return valor
    return valor


def leer_datos(grupo):
    """Arma la consulta del grupo con sus fórmulas y la ejecuta (solo lectura).
    Devuelve (tabla con las columnas del reporte, conteo por filtro, consulta completa, fórmulas)."""
    pasos = motor.leer_formulas(grupo.ARCHIVO_FORMULAS)
    origen = sql_origen(grupo)
    grupo.FILTROS_DDMRP[:] = filtros_de_consulta(grupo, origen)   # por si se cambió el WHERE
    consulta, _ = motor.armar_consulta(origen, pasos)
    with psycopg2.connect(**POSTGRES) as conn:
        conn.set_session(readonly=True)
        with conn.cursor() as cur:
            # sin JIT: con una consulta tan larga PostgreSQL tarda ~15 s en "compilarla" (solo esta conexión)
            cur.execute("SET jit = off")
            cur.execute(consulta)
            df = pd.DataFrame(cur.fetchall(), columns=[d[0] for d in cur.description])
            cur.execute(sql_embudo(grupo))
            embudo = list(cur.fetchone())    # [total dim_item, después del filtro 1, del 2, ...]
    for col in df.columns:                                 # números de PostgreSQL -> número
        if df[col].map(lambda v: isinstance(v, Decimal)).any():
            df[col] = df[col].map(lambda v: float(v) if isinstance(v, Decimal) else v)
    for col in grupo.COLUMNAS_TEXTO_CON_NUMEROS:           # texto que mezcla números y palabras
        if col in df.columns:
            df[col] = df[col].map(a_numero)
    for col, texto in grupo.VACIO_COMO.items():
        if col in df.columns:
            df[col] = df[col].astype(object).where(df[col].notna(), texto)
    faltan = [c for c in grupo.COLUMNAS_REPORTE if c not in df.columns]
    if faltan:
        raise ValueError(f"Columnas del reporte que no existen (revisa {grupo.CARPETA.name}\\formulas.sql "
                         f"o consulta_principal.sql): {faltan}")
    formulas = [f for p in pasos for f in p["formulas"]]
    resumen_consola(grupo, df, embudo, formulas)
    return df[grupo.COLUMNAS_REPORTE], embudo, consulta, formulas


def resumen_consola(grupo, df, embudo, formulas):
    print("=" * 80)
    print(f"DDMRP CONSOLIDADO v1 · {grupo.NOMBRE}")
    print("=" * 80)
    print(f"core.dim_item (sin filtro): {embudo[0]:,}")
    for f, n in zip(grupo.FILTROS_DDMRP, embudo[1:]):
        print(f"   + {f['sql']:45} -> {n:,}")
    print(f"Ítems repetidos (EMPRESA + CODIGO_ITEM): {df.duplicated(['EMPRESA', 'CODIGO_ITEM']).sum()}")
    print(f"Fórmulas: {len(formulas)} | columnas del reporte: {len(grupo.COLUMNAS_REPORTE)}")


def editar_dlt(ventana):
    """Botón "Tiempos DLT". Devuelve True si se guardaron cambios en core.ddmrp_proveedores_dlt."""
    import ddmrp_v1_dlt
    return ddmrp_v1_dlt.editar(ventana)


def main():
    logging.basicConfig(level=logging.INFO, format="%(asctime)s | %(levelname)s | %(message)s")
    grupos = []
    for carpeta in GRUPOS_PRODUCTO:
        try:
            grupos.append(cargar_grupo(carpeta))
        except Exception as error:
            sys.exit(f"\nERROR en grupos\\{carpeta}\\grupo.py: {error}")
    ddmrp_v1_ventana.VentanaGrupos(
        grupos,
        leer_datos=leer_datos,                            # "Solo recalcular": vuelve a leer datos y fórmulas
        actualizar_tablas_resumen=actualizar_tablas_resumen,   # "Actualizar todo": tablas resumen + recalcular
        nombres_tablas_resumen=[n for n, _ in tablas_resumen()],
        editar_dlt=editar_dlt,                            # "Tiempos DLT": tabla de tiempos por proveedor
    ).abrir()


if __name__ == "__main__":
    main()
