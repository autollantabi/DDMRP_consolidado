# =============================================================================
# DDMRP CONSOLIDADO v1 - VERSIÓN WEB (la misma ventana de escritorio, en el navegador)
#
# Se ejecuta este archivo: levanta un servidor local y abre el navegador en http://localhost:8050
# (para cerrarlo: Ctrl+C en la consola o cerrar la consola).
#
# Es una copia de la ventana de escritorio (ddmrp_consolidado_v1.py + ddmrp_v1_ventana.py): mismas
# pestañas por grupo de producto, indicadores, filtros, grupos [+]/[-], columnas fijas, colores de fila,
# pestañas Filtros y Cálculos, "Exportar a Excel", "Excel de validación", "Actualizar todo",
# "Solo recalcular" y "Tiempos DLT".
# Los DATOS y CÁLCULOS son los mismos: usa los mismos archivos que la versión de escritorio
# (no se duplican):
#   grupos\<grupo>\grupo.py, consulta_principal.sql, formulas.sql   qué ítems, columnas y fórmulas
#   ddmrp_consolidado_v1.py   leer los datos (leer_datos), grupos y tablas resumen ("Actualizar todo")
#   ddmrp_v1_excel.py         formato del Excel exportado
#   ddmrp_v1_legible.py       fórmulas estilo Excel de la pestaña Cálculos
#   ddmrp_v1_dlt.py           lectura y guardado de la tabla de tiempos DLT (core.ddmrp_proveedores_dlt)
# Si se cambia una fórmula o una columna en la carpeta del grupo, cambia en las dos versiones.
#
# Igual que la de escritorio: todo es de SOLO LECTURA, salvo "Actualizar todo" (corre las tablas
# resumen) y "Tiempos DLT" (solo al presionar "Guardar en el DWH").
# Diferencia: "Exportar a Excel" descarga el archivo con el navegador (carpeta de descargas).
#
# Por ahora solo se abre en este computador (HOST = 127.0.0.1). Para publicarlo en un servidor se
# cambian HOST, PUERTO y HOSTS_PERMITIDOS.
# =============================================================================
import datetime as dt
import gzip
import json
import logging
import math
import os
import re
import sys
import tempfile
import threading
import webbrowser
from decimal import Decimal
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import quote, urlparse

import numpy as np
import pandas as pd

CARPETA_V1 = Path(__file__).resolve().parent
if str(CARPETA_V1) not in sys.path:
    sys.path.insert(0, str(CARPETA_V1))

import ddmrp_consolidado_v1 as consolidado          # grupos, leer_datos, tablas resumen (los mismos del escritorio)
import ddmrp_v1_dlt_datos as ddmrp_v1_dlt                              # tabla de tiempos DLT (leer / guardar)
import ddmrp_v1_excel                               # formato del Excel
import ddmrp_v1_legible                             # fórmulas estilo Excel (pestaña Cálculos)
from ddmrp_v1_comun import (AYUDA_SQL, COLUMNA_EMPRESA_MARCA, NOMBRE_EXCEL, NOMBRE_VALIDACION, TITULO_VENTANA,
                            columna_empresa_marca, combinaciones_vistas)

# Configuración por variables de entorno (valores por defecto: solo este computador, como antes).
#   DDMRP_HOST              dirección donde escucha (0.0.0.0 en Docker)
#   DDMRP_PORT              puerto (8050)
#   DDMRP_ALLOWED_HOSTS     nombres de host permitidos en la cabecera Host, separados por coma (ej. ddmrp.empresa.com,
#                           con o sin :puerto). "*" = cualquiera (solo si un proxy/portal ya controla el acceso).
#   DDMRP_FRAME_ANCESTORS   sitios que pueden embeber la página en un iframe, separados por espacio
#                           (ej. "https://portal.empresa.com"). Por defecto solo el mismo origen.
HOST = os.environ.get("DDMRP_HOST", "127.0.0.1")
PUERTO = int(os.environ.get("DDMRP_PORT", "8050"))
_permitidos = [h.strip().lower() for h in os.environ.get("DDMRP_ALLOWED_HOSTS", "").split(",") if h.strip()]
PERMITIR_TODOS_LOS_HOSTS = "*" in _permitidos
HOSTS_PERMITIDOS = ({f"127.0.0.1:{PUERTO}", f"localhost:{PUERTO}"}
                    | {h for h in _permitidos if h != "*"} | {f"{h}:{PUERTO}" for h in _permitidos if h != "*"})
FRAME_ANCESTORS = os.environ.get("DDMRP_FRAME_ANCESTORS", "").strip() or "'self'"

log = logging.getLogger("consolidado_v1_web")


# =============================================================================
# Datos de cada grupo (se leen la primera vez que se abre su pestaña, como en el escritorio)
# =============================================================================
def a_json(v):
    """Un valor de la tabla -> JSON (número, texto, SI/NO o vacío)."""
    if v is None or v is pd.NaT:
        return None
    if isinstance(v, (bool, np.bool_)):
        return bool(v)
    if isinstance(v, (int, np.integer)):
        return int(v)
    if isinstance(v, (float, np.floating, Decimal)):
        v = float(v)
        if math.isnan(v):
            return None
        if math.isinf(v):
            return "inf" if v > 0 else "-inf"
        return v
    if isinstance(v, (dt.date, dt.datetime, pd.Timestamp)):
        return v.strftime("%Y-%m-%d")
    return str(v).strip()


def preparar(grupo, df, embudo, sql, formulas):
    """Todo lo que necesita la página para dibujar la pestaña del grupo (y lo que necesita el Excel)."""
    df = df.reset_index(drop=True)
    columnas = list(df.columns)
    # mismas reglas que VentanaDDMRP.__init__ / _cargar
    numericas = [c for c in columnas
                 if pd.to_numeric(df[c], errors="coerce").notna().mean() > 0.5
                 and not df[c].map(lambda v: isinstance(v, (bool, np.bool_))).any()]
    colores_fila = list(getattr(grupo, "COLORES_FILA", ()))
    color_fila = pd.Series("", index=df.index)
    for nombre, _, _, condicion in colores_fila:
        color_fila[condicion(df).fillna(False).values] = nombre
    grupos = []
    for g in grupo.GRUPOS_COLUMNAS:
        cols = [c for c in g["columnas"] if c in columnas]
        posiciones = [columnas.index(c) for c in cols]
        if not cols or posiciones != list(range(posiciones[0], posiciones[0] + len(cols))):
            raise ValueError(f"Grupo '{g['nombre']}': sus columnas deben existir y estar seguidas")
        grupos.append({"nombre": g["nombre"], "columnas": cols, "abierto": g.get("abierto", False)})
    ancla = getattr(grupo, "COLUMNA_ANCLA", None)
    ancla = ancla if ancla in columnas else None
    corte = columnas.index(ancla) + 1 if ancla else 0
    fijas, moviles = set(columnas[:corte]), set(columnas[corte:])
    for g in grupos:
        if set(g["columnas"]) & fijas and set(g["columnas"]) & moviles:
            raise ValueError(f"Grupo '{g['nombre']}': no puede quedar partido por la columna anclada")
    fecha = dt.datetime.now()

    lista_formulas = []
    for f in formulas:
        legible = ddmrp_v1_legible.a_formula(f["sql"])
        ayudas = ([t for p, t in ddmrp_v1_legible.AYUDA if re.search(p, legible)] if legible else
                  [t for p, t in AYUDA_SQL if re.search(p, f["sql"], re.IGNORECASE)])
        lista_formulas.append({
            "paso": f["paso"], "columna": f["columna"], "descripcion": f["descripcion"], "sql": f["sql"],
            "linea": f["linea"], "legible": legible, "ayudas": ayudas,
            "usa": list(dict.fromkeys(re.findall(r'"([^"]+)"', f["sql"]))),
        })

    valores = {c: [a_json(v) for v in df[c].tolist()] for c in columnas}
    # filtro "Empresa · Marca": solo para filtrar, no es columna de la tabla ni del Excel. Al abrir vienen marcadas
    # las reglas de VISTAS de grupo.py; el botón "General ..." de su lista las vuelve a marcar (no se guarda nada)
    virtuales, predefinidos = {}, {}
    if {"EMPRESA", "MARCA"} <= set(columnas):
        virtuales[COLUMNA_EMPRESA_MARCA] = columna_empresa_marca(df).tolist()
        reglas = combinaciones_vistas(getattr(grupo, "VISTAS", None), set(virtuales[COLUMNA_EMPRESA_MARCA]))
        if reglas:
            predefinidos[COLUMNA_EMPRESA_MARCA] = [[n, v] for n, v in reglas]
    # filtro obligatorio para exportar (una sola opción), como en la ventana
    etiquetas_filtro = {c: e for e, c in grupo.FILTROS_VENTANA if c in columnas}
    obligatorio = getattr(grupo, "FILTRO_OBLIGATORIO_EXPORTAR", None)
    obligatorio = obligatorio if obligatorio in etiquetas_filtro else None
    aviso_exportar = ddmrp_v1_excel.aviso_filtro_exportar(
        grupo.NOMBRE, etiquetas_filtro[obligatorio],
        sorted(v for v in df[obligatorio].dropna().astype(str).str.strip().unique() if v)) if obligatorio else ""
    # formato de cada columna (el mismo de la ventana y el Excel: ddmrp_v1_excel.FORMATO_COLUMNAS);
    # las fechas viajan como aaaa-mm-dd (para ordenar) y la página las muestra como dd/mm/aaaa
    formatos = {}
    for c in columnas:
        if c in ddmrp_v1_excel.FORMATO_COLUMNAS:
            formatos[c] = list(ddmrp_v1_excel.FORMATO_COLUMNAS[c])
        elif df[c].map(lambda v: isinstance(v, (dt.date, dt.datetime, pd.Timestamp))).any():
            formatos[c] = list(ddmrp_v1_excel.FORMATO_FECHA)
    pagina = {
        "nombre": grupo.NOMBRE,
        "archivo_formulas": f"grupos\\{grupo.CARPETA.name}\\formulas.sql",
        "fecha": f"{fecha:%d/%m/%Y  %H:%M:%S}",
        "columnas": columnas,
        "nombres_encabezado": dict(getattr(grupo, "NOMBRES_ENCABEZADO", {}) or {}),
        "numericas": numericas,
        "valores": valores,
        "formatos": formatos,
        "decimales": ddmrp_v1_excel.DECIMALES,
        "color_fila": color_fila.tolist(),
        "colores_fila": [[n, c, e] for n, c, e, _ in colores_fila],
        "grupos": grupos,
        "ocultas": [c for c in getattr(grupo, "COLUMNAS_OCULTAS", ()) if c in columnas],
        "ancla": ancla,
        "filtros_ventana": [[e, c] for e, c in grupo.FILTROS_VENTANA if c in columnas or c in virtuales],
        "virtuales": virtuales,
        "predefinidos": predefinidos,
        "filtros_arbol": list(virtuales),                    # Empresa · Marca: lista en árbol (empresa > marca)
        "indicadores": [list(i) for i in getattr(grupo, "INDICADORES", ()) if i[1] in columnas],
        "filtros_ddmrp": grupo.FILTROS_DDMRP,
        "embudo": [int(n) for n in embudo],
        "sql": sql,
        "formulas": lista_formulas,
        "tiene_validacion": bool(getattr(grupo, "FORMULAS_EXCEL_VALIDACION", None)),
        "filtro_obligatorio": obligatorio,
        "aviso_exportar": aviso_exportar,
    }
    crudo = json.dumps(pagina, ensure_ascii=False, allow_nan=False, separators=(",", ":")).encode("utf-8")
    return {"df": df, "color_fila": color_fila, "fecha": fecha, "grupos": grupos, "ancla": ancla,
            "ocultas": pagina["ocultas"], "colores_fila": colores_fila, "filtros_ventana": pagina["filtros_ventana"],
            "filtro_obligatorio": obligatorio, "aviso_exportar": aviso_exportar,
            "json": crudo, "json_gz": gzip.compress(crudo, 5)}


class Estado:
    """Lo que el servidor guarda mientras está abierto."""

    def __init__(self):
        self.grupos = []
        for carpeta in consolidado.GRUPOS_PRODUCTO:
            try:
                self.grupos.append(consolidado.cargar_grupo(carpeta))
            except Exception as error:
                sys.exit(f"\nERROR en grupos\\{carpeta}\\grupo.py: {error}")
        self.datos = {}                                        # n° de grupo -> preparar(...)
        self.candados = [threading.Lock() for _ in self.grupos]
        self.trabajo = None                                    # "Actualizar todo" / "Solo recalcular" en curso
        self.candado_trabajo = threading.Lock()
        self.n_trabajo = 0

    def leer(self, i):
        """Lee el grupo i (solo lectura). Si falla, quedan los datos de antes."""
        g = self.grupos[i]
        df, embudo, sql, formulas = consolidado.leer_datos(g)
        self.datos[i] = preparar(g, df, embudo, sql, formulas)

    def datos_grupo(self, i):
        with self.candados[i]:
            if i not in self.datos:
                self.leer(i)
            return self.datos[i]

    # --- "Actualizar todo" (todo=True) y "Solo recalcular" (todo=False), en segundo plano ---
    def iniciar_trabajo(self, i, todo):
        with self.candado_trabajo:
            if self.trabajo and not self.trabajo["terminado"]:
                raise RuntimeError("Ya hay una actualización en curso.")
            self.n_trabajo += 1
            self.trabajo = {"id": self.n_trabajo, "grupo": i, "todo": todo, "fase": "inicio", "i": 0, "total": 0,
                            "nombre": "", "terminado": False, "fallidos": None, "error": None}
            trabajo = self.trabajo
        threading.Thread(target=self._correr, args=(trabajo,), daemon=True).start()
        return trabajo["id"]

    def _correr(self, trabajo):
        try:
            if trabajo["todo"]:
                trabajo["fase"] = "tablas"
                fallidos = consolidado.actualizar_tablas_resumen(
                    lambda n, total, nombre: trabajo.update(i=n, total=total, nombre=nombre))
                if fallidos:
                    trabajo["fallidos"] = fallidos
                    return
                trabajo.update(nombre="", fase="recalculando")
            with self.candados[trabajo["grupo"]]:
                self.leer(trabajo["grupo"])
        except BaseException as error:                       # incluye sys.exit de errores de fórmulas
            trabajo["error"] = str(error) or repr(error)
        finally:
            trabajo["terminado"] = True

    # --- botón "Exportar a Excel" / "Excel de validación" ---
    def exportar(self, cuerpo):
        i = int(cuerpo["grupo"])
        g, d = self.grupos[i], self.datos[i]
        df = d["df"]
        indices = [int(x) for x in cuerpo.get("indices", [])]
        if any(x < 0 or x >= len(df) for x in indices):
            raise ValueError("Filas fuera de rango: vuelve a cargar la página.")
        validacion = bool(cuerpo.get("validacion"))
        abiertos = cuerpo.get("abiertos", {})
        grupos = [dict(gr, abierto=bool(abiertos.get(gr["nombre"], gr["abierto"]))) for gr in d["grupos"]]
        filtros = cuerpo.get("filtros", {})
        if d["filtro_obligatorio"] and not ddmrp_v1_excel.filtro_exportar_ok(
                [str(v) for v in filtros.get(d["filtro_obligatorio"], [])]):
            raise ValueError(d["aviso_exportar"])
        # filtros aplicados (en texto, como VentanaDDMRP.filtros_aplicados) y empresas para el nombre del archivo
        lineas = []
        if str(cuerpo.get("buscar", "")).strip():
            lineas.append(f"Buscar: '{str(cuerpo['buscar']).strip()}'")
        for nombre, columna in d["filtros_ventana"]:
            if filtros.get(columna):
                lineas.append(f"{nombre}: " + ", ".join(str(v) for v in filtros[columna]))
        empresas = [str(v) for v in filtros.get("EMPRESA", [])]
        empresas = ("TODAS" if not empresas else " - ".join(empresas) if len(empresas) <= 3
                    else f"{len(empresas)} EMPRESAS")
        hoy = dt.date.today().strftime("%d-%m-%Y")
        nombre = (NOMBRE_VALIDACION if validacion else NOMBRE_EXCEL).format(
            fecha=hoy, grupo=getattr(g, "NOMBRE_EXCEL", g.NOMBRE), empresas=empresas,
            linea=f" ({filtros[d['filtro_obligatorio']][0]})" if d["filtro_obligatorio"] else "")
        nombre = re.sub(r'[\\/:*?"<>|]', "-", nombre)
        with tempfile.TemporaryDirectory() as carpeta:
            ruta = Path(carpeta) / "reporte.xlsx"
            ddmrp_v1_excel.exportar(
                ruta, df.loc[indices], d["color_fila"].loc[indices].tolist(), d["colores_fila"], grupos,
                [] if cuerpo.get("ver_ocultas") else d["ocultas"], d["ancla"], d["fecha"],
                formulas_excel=getattr(g, "FORMULAS_EXCEL_VALIDACION", None) if validacion else None,
                filtros_aplicados=lineas, nombres_encabezado=getattr(g, "NOMBRES_ENCABEZADO", None),
                quitar_columnas=() if validacion else ddmrp_v1_excel.COLUMNAS_FUERA_EXPORTAR,
                logica_empresas=getattr(g, "LOGICA_EMPRESAS", None) if validacion else None)
            return nombre, ruta.read_bytes()


# =============================================================================
# Tiempos DLT (usa ddmrp_v1_dlt: misma lectura, mismo guardado y misma fórmula de DLT MAX / MIN)
# =============================================================================
COLUMNAS_TEXTO_DLT = ("ddmrp_empresa", "ddmrp_codigo_proveedor")
COLUMNAS_DLT = set(COLUMNAS_TEXTO_DLT) | {c for c, _ in ddmrp_v1_dlt.TIEMPOS}


def leer_dlt():
    filas, empresas, por_empresa, por_codigo = ddmrp_v1_dlt.leer()
    for f in filas:
        for c in COLUMNAS_TEXTO_DLT:
            f[c] = (f[c] or "").strip()
        for c, _ in ddmrp_v1_dlt.TIEMPOS:
            f[c] = None if f[c] is None else float(f[c])
    return {
        "tabla": ddmrp_v1_dlt.TABLA,
        "filas": filas,
        "empresas": empresas,
        "por_empresa": [[e, c, n] for (e, c), n in por_empresa.items()],
        "por_codigo": por_codigo,
        "config": {
            "columnas": [[c, t] for c, t in ddmrp_v1_dlt.COLUMNAS],
            "tiempos": [c for c, _ in ddmrp_v1_dlt.TIEMPOS],
            "sin_backorder": ddmrp_v1_dlt.SIN_BACKORDER,
            "obligatorios": ddmrp_v1_dlt.OBLIGATORIOS,
            "anchos": ddmrp_v1_dlt.ANCHOS,
            "colores": {"nueva": ddmrp_v1_dlt.COLOR_NUEVA, "cambiada": ddmrp_v1_dlt.COLOR_CAMBIADA,
                        "incompleto": ddmrp_v1_dlt.COLOR_INCOMPLETO, "repetida": ddmrp_v1_dlt.COLOR_REPETIDA,
                        "solo_ver": ddmrp_v1_dlt.COLOR_SOLO_VER},
        },
    }


def _valores_dlt(valores):
    """Valida lo que manda la página: solo columnas de la tabla, textos y números >= 0."""
    limpios = {}
    for c, v in valores.items():
        if c not in COLUMNAS_DLT:
            raise ValueError(f"Columna no permitida: {c}")
        if c in COLUMNAS_TEXTO_DLT:
            limpios[c] = str(v or "").strip().upper()
        elif v is None:
            limpios[c] = None
        else:
            numero = float(v)
            if not math.isfinite(numero) or numero < 0:
                raise ValueError(f"Valor no válido en {c}: {v}")
            limpios[c] = numero
    return limpios


def guardar_dlt(cuerpo):
    nuevas = [_valores_dlt(v) for v in cuerpo.get("nuevas", [])]
    for v in nuevas:
        if not v.get("ddmrp_empresa") or not v.get("ddmrp_codigo_proveedor"):
            raise ValueError("Falta la empresa o el código del proveedor en una fila nueva.")
    cambiadas = [(int(i), _valores_dlt(v)) for i, v in cuerpo.get("cambiadas", [])]
    quitadas = {int(i) for i in cuerpo.get("quitadas", [])}
    ddmrp_v1_dlt.guardar(nuevas, cambiadas, quitadas)


# =============================================================================
# Servidor
# =============================================================================
class Manejador(BaseHTTPRequestHandler):
    estado = None                                           # Estado (se pone al arrancar)
    protocol_version = "HTTP/1.1"

    def log_message(self, formato, *args):                  # sin una línea por cada pedido en la consola
        pass

    def _enviar(self, codigo, cuerpo, tipo="application/json; charset=utf-8", gz=None, extra=None):
        usar_gz = gz is not None and "gzip" in self.headers.get("Accept-Encoding", "")
        datos = gz if usar_gz else cuerpo
        self.send_response(codigo)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(datos)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Security-Policy", f"frame-ancestors {FRAME_ANCESTORS}")
        if usar_gz:
            self.send_header("Content-Encoding", "gzip")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(datos)

    def _json(self, codigo, objeto):
        self._enviar(codigo, json.dumps(objeto, ensure_ascii=False, default=str).encode("utf-8"))

    def _permitido(self):
        if not PERMITIR_TODOS_LOS_HOSTS and self.headers.get("Host", "").lower() not in HOSTS_PERMITIDOS:
            self._json(403, {"error": "Host no permitido"})
            return False
        return True

    def _atender(self, accion):
        try:
            accion()
        except (ConnectionAbortedError, ConnectionResetError, BrokenPipeError):
            pass
        except BaseException as error:                      # incluye sys.exit de errores de fórmulas
            log.exception("Error en %s", self.path)
            try:
                self._json(500, {"error": str(error) or repr(error)})
            except OSError:
                pass

    def do_GET(self):
        if self._permitido():
            self._atender(self._get)

    def do_POST(self):
        if not self._permitido():
            return
        if self.headers.get("X-DDMRP") != "1":               # solo la página del DDMRP puede escribir
            self._json(403, {"error": "Pedido no permitido"})
            return
        self._atender(self._post)

    def _get(self):
        ruta = urlparse(self.path).path
        e = self.estado
        if ruta in ("/", "/index.html"):
            pagina = PAGINA.encode("utf-8")
            self._enviar(200, pagina, "text/html; charset=utf-8", gz=gzip.compress(pagina))
        elif ruta == "/api/version":                        # qué versión está corriendo (la fija el build de Docker)
            self._json(200, {"commit": os.environ.get("DDMRP_COMMIT", "desconocido"),
                             "build": os.environ.get("DDMRP_BUILD_DATE", "desconocido")})
        elif ruta == "/api/config":
            self._json(200, {"titulo": TITULO_VENTANA, "grupos": [g.NOMBRE for g in e.grupos]})
        elif m := re.fullmatch(r"/api/grupo/(\d+)", ruta):
            i = int(m.group(1))
            if i >= len(e.grupos):
                self._json(404, {"error": "No existe ese grupo"})
                return
            d = e.datos_grupo(i)
            self._enviar(200, d["json"], gz=d["json_gz"])
        elif ruta == "/api/progreso":
            t = e.trabajo
            self._json(200, dict(t) if t else {"terminado": True})
        elif ruta == "/api/dlt":
            self._json(200, leer_dlt())
        else:
            self._json(404, {"error": "No existe"})

    def _post(self):
        ruta = urlparse(self.path).path
        largo = int(self.headers.get("Content-Length", 0) or 0)
        cuerpo = json.loads(self.rfile.read(largo) or b"{}")
        e = self.estado
        if ruta == "/api/actualizar":
            i = int(cuerpo["grupo"])
            if i >= len(e.grupos):
                self._json(404, {"error": "No existe ese grupo"})
                return
            try:
                n = e.iniciar_trabajo(i, bool(cuerpo.get("todo")))
            except RuntimeError as error:
                self._json(409, {"error": str(error)})
                return
            self._json(200, {"id": n})
        elif ruta == "/api/exportar":
            nombre, contenido = e.exportar(cuerpo)
            self._enviar(200, contenido, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                         extra={"X-Nombre-Archivo": quote(nombre)})
        elif ruta == "/api/dlt/guardar":
            guardar_dlt(cuerpo)
            self._json(200, {"ok": True})
        else:
            self._json(404, {"error": "No existe"})


def main():
    logging.basicConfig(level=logging.INFO, format="%(asctime)s | %(levelname)s | %(message)s")
    Manejador.estado = Estado()
    try:
        servidor = ThreadingHTTPServer((HOST, PUERTO), Manejador)
    except OSError as error:
        sys.exit(f"\nNo se pudo abrir el puerto {PUERTO} ({error}). ¿Ya está abierto el DDMRP web en otra consola?")
    servidor.daemon_threads = True
    url = f"http://localhost:{PUERTO}"
    print("=" * 80)
    print(f"DDMRP Consolidado v1 (web) abierto en {url}")
    print(f"Versión: commit {os.environ.get('DDMRP_COMMIT', 'desconocido')} · build {os.environ.get('DDMRP_BUILD_DATE', 'desconocido')}")
    print("Para cerrarlo: Ctrl+C o cerrar esta consola.")
    print("=" * 80)
    if "--sin-navegador" not in sys.argv and not os.environ.get("DDMRP_NO_BROWSER"):
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        servidor.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        servidor.server_close()


# =============================================================================
# La página (HTML + estilo + programa en JavaScript). Mismos colores y textos que ddmrp_v1_ventana.py.
# =============================================================================
PAGINA = r"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<title>DDMRP Consolidado v1</title>
<style>
*{box-sizing:border-box}
html,body{margin:0;height:100%}
body{font:9pt "Segoe UI",Arial,sans-serif;color:#1F1F1F;background:#F3F5F9;display:flex;flex-direction:column;overflow:hidden}
body.esperando,body.esperando *{cursor:wait!important}
button{font:bold 9pt "Segoe UI",Arial,sans-serif;padding:5px 14px;border:1px solid #B4BCCB;border-radius:4px;background:#fff;color:#1F1F1F;cursor:pointer;white-space:nowrap}
button:hover{background:#EEF3FA;border-color:#2F5597}
button:disabled{opacity:.55;cursor:default}
button.presionado{background:#DCE6F4;border-color:#2F5597}
button.exportar{background:#217346;color:#fff;border:none}
button.exportar:hover{background:#185C37}
input,select{font:9pt "Segoe UI",Arial,sans-serif;padding:3px 6px;border:1px solid #C8CFDA;border-radius:4px;background:#fff;color:#1F1F1F;min-height:28px}
input:focus,select:focus{outline:none;border-color:#2F5597}
.estirar{flex:1}
.negrita{font-weight:bold}
.gris{color:#595959}
.pre{white-space:pre}
.campo{color:#595959;font-size:8pt;font-weight:bold;white-space:nowrap}

/* pestañas de grupos (arriba) */
#arriba{background:#16294A;display:flex;align-items:flex-end;flex:none}
.pestana{color:#BDD7EE;margin:6px 2px 0 0;padding:8px 30px;font-size:10.5pt;font-weight:bold;border-radius:6px 6px 0 0;cursor:pointer;user-select:none}
.pestana:first-child{margin-left:12px}
.pestana.activa{background:#1F3864;color:#fff}
.pestana:not(.activa):hover{background:#23406F;color:#fff}
#botonDLT{margin:6px 12px 2px auto;background:#2F5597;color:#fff;border:none;padding:6px 16px}
#botonDLT:hover{background:#1F3864}
#botonDLT:disabled{background:#BFBFBF;color:#595959;opacity:1}
#contenido{flex:1;min-height:0;display:flex;flex-direction:column}
.contenedor{flex:1;min-height:0;flex-direction:column}
.cargando{margin:auto;font-size:12pt;color:#595959;text-align:center;white-space:pre-wrap;display:flex;flex-direction:column;gap:12px;align-items:center;max-width:900px}

/* barra de título de cada grupo */
.grupo{flex:1;min-height:0;display:flex;flex-direction:column}
.barra{background:#1F3864;color:#fff;display:flex;align-items:center;padding:10px 18px;flex:none}
.barra .titulo{font-size:16pt;font-weight:bold;white-space:nowrap}
.subtitulo{color:#BDD7EE;white-space:pre}
.barra-izq{margin-right:40px}
.caja-fecha{background:#2F5597;border-radius:4px;padding:3px 12px 4px}
.chico{color:#BDD7EE;font-size:7pt;font-weight:bold}
.fecha{font-size:12pt;font-weight:bold;white-space:pre}
button.actualizar{background:#FFC000;color:#1F1F1F;border:none;font-size:10pt;padding:7px 16px;margin-left:10px}
button.actualizar:hover{background:#FFD966}
button.actualizar:disabled{background:#BFBFBF;color:#595959;opacity:1}
button.recalcular{background:transparent;color:#fff;border:1px solid #8EA9DB;padding:6px 14px;margin-left:6px}
button.recalcular:hover{background:#2F5597}
button.recalcular:disabled{color:#8EA9DB;border-color:#4A5F86;opacity:1}
.fijos-titulo{color:#BDD7EE;font-weight:bold;white-space:nowrap}
.fijo{background:#E2EFDA;border-radius:4px;padding:3px 10px 4px;margin-left:8px;color:#375623;white-space:nowrap}
.fijo-titulo{font-size:7pt;font-weight:bold}
.fijo-valor{font-size:10pt;font-weight:bold}

/* pestañas internas */
.cuerpo{flex:1;min-height:0;display:flex;flex-direction:column;padding:8px 10px 10px}
.subpestanas{display:flex;flex:none}
.subpestana{background:#E4E8F0;padding:7px 18px;font-weight:bold;border:1px solid #D9DEE7;border-bottom:none;margin-right:2px;border-radius:5px 5px 0 0;cursor:pointer;user-select:none}
.subpestana.activa{background:#F3F5F9;color:#2F5597;margin-bottom:-1px;padding-bottom:8px;z-index:1}
.subpestana:not(.activa):hover{background:#EEF2F8}
.subcuerpo{flex:1;min-height:0;border:1px solid #D9DEE7;background:#F3F5F9;display:flex;flex-direction:column}
.tab{flex:1;min-height:0;flex-direction:column;padding:10px 10px 8px;gap:8px}
.tab-scroll{overflow:auto}

/* indicadores */
.indicadores{display:flex;gap:10px;flex:none}
.tarjeta{flex:1;background:#fff;border:1px solid #D9DEE7;border-left:5px solid #2F5597;border-radius:4px;padding:7px 18px 7px 14px;min-width:0}
.tarjeta-titulo{color:#595959;font-size:8pt;font-weight:bold;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.tarjeta-valor{font-size:15pt;font-weight:bold;white-space:nowrap}
.tarjeta-nota{color:#595959;font-size:8pt}

/* panel de filtros */
.panel{background:#fff;border:1px solid #D9DEE7;border-radius:4px;padding:10px 14px;display:flex;flex-direction:column;gap:8px;flex:none}
.fila1{display:flex;align-items:center;gap:8px}
input.buscar{flex:3;min-width:320px;padding:5px 10px;font-size:10pt;border-radius:5px}
input.activo{background:#FFF8E1;border:2px solid #F1C232}
.contador{background:#FFF2CC;color:#7A5C00;border:1px solid #F1C232;border-radius:10px;padding:2px 10px;font-weight:bold;white-space:nowrap}
.separador{width:1px;height:26px;background:#D9DEE7;margin:0 6px;flex:none}
label.check{display:flex;align-items:center;gap:5px;white-space:nowrap;cursor:pointer;margin-left:8px}
label.check input{min-height:0;width:14px;height:14px;accent-color:#2F5597}
.rejilla-filtros{display:grid;column-gap:10px;row-gap:3px}
.filtro{display:flex;align-items:center;text-align:left;padding:4px 8px;font-weight:normal;min-height:28px;width:100%;min-width:90px}
.filtro:hover{background:#fff}
.filtro-texto{flex:1;overflow:hidden;white-space:nowrap;text-overflow:ellipsis}
.flecha{color:#595959;margin-left:6px}
.filtro.activo{background:#FFF8E1;border:2px solid #F1C232;padding:3px 7px}
.popup-filtro{position:fixed;z-index:50;background:#fff;border:1px solid #9DB4D8;border-radius:6px;padding:8px;display:flex;flex-direction:column;gap:6px;box-shadow:0 4px 14px rgba(0,0,0,.18)}
.popup-filtro .lista{flex:1;overflow:auto;border:1px solid #D9DEE7}
.popup-filtro .item{display:flex;align-items:center;gap:6px;padding:2px 4px;white-space:nowrap;cursor:pointer}
.popup-filtro .item:hover{background:#EEF3FA}
.popup-filtro .item input{min-height:0;margin:0;accent-color:#2F5597}
.arbol-hijos{display:none;padding-left:26px}
.arbol-nodo.abierto>.arbol-hijos,.arbol-nodo.buscando>.arbol-hijos{display:block}
.arbol-empresa{font-weight:600}
.arbol-flecha{display:inline-block;width:14px;text-align:center;cursor:pointer;color:#595959;transition:transform .12s}
.arbol-nodo.abierto .arbol-flecha,.arbol-nodo.buscando .arbol-flecha{transform:rotate(90deg)}
.arbol-nombre{cursor:pointer;flex:1}
.popup-botones{display:flex;gap:6px}
.popup-botones button{flex:1}

/* leyenda */
.leyenda-fila{display:flex;align-items:center;gap:8px;flex:none;flex-wrap:wrap}
.leyenda{background:#fff;border:1px solid #D9DEE7;border-radius:10px;padding:3px 10px 3px 8px;display:flex;align-items:center;gap:6px;color:#404040}
.muestra{width:14px;height:14px;border:1px solid #7F7F7F;border-radius:3px;flex:none}

/* tabla de datos: parte fija (izq) + parte que se desplaza (der) */
.marco{flex:1;min-height:150px;display:flex;background:#fff;border:1px solid #C9D2E0;overflow:hidden}
.pane{overflow-x:scroll;position:relative;flex:none;background:#fff}
.pane.izq{overflow-y:hidden}
.pane.der{overflow-y:scroll;flex:1}
.ancla{width:3px;background:#8EA9DB;flex:none}
.interior{position:relative;min-height:100%}
.franja{position:sticky;top:0;height:22px;background:#fff;z-index:4}
.enc{position:sticky;top:22px;display:flex;z-index:3;background:#DDEBF7}
.th{flex:none;position:relative;background:#DDEBF7;font-weight:bold;border-right:1px solid #C2D3EA;border-bottom:1px solid #9DB4D8;display:flex;align-items:center;justify-content:center;text-align:center;padding:2px 4px;cursor:pointer;overflow:hidden;line-height:16px;user-select:none}
.th:hover{background:#BDD7EE}
.redim{position:absolute;right:0;top:0;bottom:0;width:6px;cursor:col-resize;z-index:1}
.cuerpo-filas{position:relative}
.fila{position:absolute;left:0;height:22px;display:flex}
.td{flex:none;height:22px;line-height:21px;padding:0 4px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;border-right:1px solid #E3E7EE;border-bottom:1px solid #E3E7EE}
.td.der{text-align:right}
.fila.sel{background:#2F5597;color:#fff}
.g-linea{position:absolute;height:0;border-top:1px solid #7F7F7F}
.g-tick{position:absolute;width:0;height:6px;border-left:1px solid #7F7F7F}
.g-boton{position:absolute;width:14px;height:14px;border:1px solid #7F7F7F;background:#fff;font:bold 9pt "Segoe UI",Arial,sans-serif;line-height:12px;text-align:center;color:#404040;cursor:pointer;z-index:2;user-select:none}
.pie{display:flex;align-items:center;gap:10px;flex:none}
::-webkit-scrollbar{width:14px;height:14px;background:#EEF1F5}
::-webkit-scrollbar-thumb{background:#B8C2D3;border-radius:5px;border:2px solid #EEF1F5}
::-webkit-scrollbar-thumb:hover{background:#8EA0BD}
::-webkit-scrollbar-corner{background:#EEF1F5}

/* pestaña Filtros */
.hoja{display:flex;flex-direction:column;gap:12px;padding:4px 12px 4px 4px}
.ficha{background:#fff;border:1px solid #D9DEE7;border-radius:6px;padding:12px 16px 14px;display:flex;flex-direction:column;gap:6px}
.ficha-titulo{font-size:11pt;font-weight:bold;color:#2F5597}
.embudo{display:grid;grid-template-columns:26px minmax(380px,auto) 1fr auto auto;column-gap:14px;row-gap:10px;align-items:start}
.circulo{width:26px;height:26px;border-radius:13px;background:#2F5597;color:#fff;font-weight:bold;display:flex;align-items:center;justify-content:center}
.emb-nombre{font-weight:bold;font-size:10pt}
.codigo{font-family:Consolas,monospace;font-size:9pt;color:#5F6368;user-select:text}
.barra-embudo{height:14px;margin-top:2px;background:#E8EDF5;border-radius:5px;min-width:160px;overflow:hidden}
.barra-embudo div{height:100%;background:#2F5597;border-radius:5px}
.numero{font-size:13pt;font-weight:bold;text-align:right}
.quita{color:#C00000;font-weight:bold}
.resultado{font-size:11pt;font-weight:bold;color:#1F3864}
.fila-res{display:flex;align-items:flex-start;gap:10px}
.fila-res .tarjeta{flex:none}
.chips{display:flex;flex-wrap:wrap;gap:6px;align-items:center;flex:1}
.chip-quitar{background:#FFF2CC;color:#5C4400;border:1px solid #F1C232;border-radius:11px;padding:3px 11px}
.chip-quitar:hover{background:#FFE599;border-color:#F1C232}
.datos-filtro{display:grid;grid-template-columns:auto 1fr;column-gap:12px;row-gap:4px}
.botones{display:flex;gap:6px}
pre.sql,pre.formula{margin:0;background:#fff;border:1px solid #D9DEE7;font-family:Consolas,monospace;font-size:9pt;padding:6px;overflow:auto;white-space:pre}
pre.sql.consulta{max-height:none;min-height:420px}

/* pestaña Cálculos */
.calc-arriba{display:flex;align-items:center;gap:8px;flex:none}
.seccion{font-size:11pt;font-weight:bold}
.ejemplo-caja{position:relative}
input.ejemplo{width:440px}
.popup-ejemplo{position:fixed;z-index:50;background:#fff;border:1px solid #9DB4D8;max-height:320px;overflow:auto;box-shadow:0 4px 14px rgba(0,0,0,.18)}
.popup-ejemplo .item{padding:3px 8px;white-space:nowrap;cursor:pointer}
.popup-ejemplo .item:hover{background:#2F5597;color:#fff}
.calc-cuerpo{flex:1;min-height:0;display:flex}
.calc-izq{width:360px;flex:none;display:flex;flex-direction:column;gap:6px;min-width:150px}
.divisor{width:4px;background:#D9DEE7;cursor:col-resize;flex:none;margin:0 2px}
.arbol{flex:1;overflow:auto;background:#fff;border:1px solid #D9DEE7;padding:2px 0}
.nodo-titulo{font-weight:bold;color:#2F5597;padding:3px 6px}
.hoja-arbol{padding:3px 6px 3px 20px;cursor:pointer;white-space:nowrap}
.hoja-arbol.aux{color:#7F7F7F}
.hoja-arbol:hover{background:#EEF3FA}
.hoja-arbol.sel{background:#2F5597;color:#fff}
.ficha-panel{flex:1;min-width:0;overflow:auto}
.hoja-ficha{display:flex;flex-direction:column;gap:10px;padding:4px 8px 8px 14px}
.paso{color:#2F5597;font-size:8pt;font-weight:bold}
.fila-titulo{display:flex;align-items:center;gap:8px;flex-wrap:wrap}
.grande{font-size:18pt;font-weight:bold;color:#1F3864;user-select:text}
.tag{background:#FFF4CE;color:#7A5C00;border-radius:4px;padding:3px 8px;font-size:8pt;font-weight:bold}
.que-hace{font-size:10pt}
pre.formula{background:#FBFCFE;border:1px solid #C5D5F0;border-radius:4px;font-size:11pt;white-space:pre-wrap;max-height:420px}
.pie-formula{display:flex;align-items:center;gap:8px}
.ayuda{line-height:1.4}
.relacion{display:grid;grid-template-columns:auto 1fr;column-gap:10px;row-gap:6px;align-items:start}
.chip{background:#E8F0FE;color:#1F3864;border:1px solid #C5D5F0;border-radius:11px;padding:3px 11px;font-weight:normal}
.chip:hover{background:#D2E3FC;border-color:#2F5597}
.chip-origen{background:#F1F3F4;color:#3C4043;border:1px solid #DADCE0;border-radius:11px;padding:3px 11px}
.ejemplo-rej{display:grid;grid-template-columns:auto auto 1fr;column-gap:16px;row-gap:3px;align-items:center}
.ejemplo-rej .valor{font-family:Consolas,monospace;font-size:10pt;user-select:text}
.linea-rej{grid-column:1 / 3;border-top:1px solid #D9DEE7;margin:3px 0}
.resultado-valor{font-family:Consolas,monospace;font-size:12pt;font-weight:bold;background:#FFF2CC;border-radius:4px;padding:2px 8px;user-select:text}

/* mensajes (como QMessageBox) */
.modal-fondo{position:fixed;inset:0;background:rgba(20,30,50,.35);z-index:100;display:flex;align-items:center;justify-content:center}
.modal{background:#fff;border-radius:6px;box-shadow:0 8px 30px rgba(0,0,0,.3);min-width:380px;max-width:760px;max-height:85vh;display:flex;flex-direction:column}
.modal-titulo{background:#1F3864;color:#fff;font-weight:bold;padding:8px 14px;border-radius:6px 6px 0 0}
.modal-texto{padding:16px 18px;white-space:pre-wrap;overflow:auto;font-size:9.5pt;line-height:1.4}
.modal-texto.error{border-left:5px solid #C00000}
.modal-botones{display:flex;justify-content:flex-end;gap:8px;padding:0 14px 12px}
.modal-botones .primario{background:#2F5597;color:#fff;border-color:#2F5597}

/* ventana Tiempos DLT */
.ventana-dlt{background:#fff;border-radius:6px;box-shadow:0 8px 30px rgba(0,0,0,.3);width:min(1320px,96vw);height:min(720px,92vh);display:flex;flex-direction:column}
.dlt-cuerpo{flex:1;min-height:0;display:flex;flex-direction:column;gap:8px;padding:12px 14px}
.dlt-barra{display:flex;gap:8px}
.dlt-barra input{flex:1}
.dlt-tabla{flex:1;min-height:0;overflow:auto;border:1px solid #D9DEE7}
table.tabla-dlt{border-collapse:collapse;table-layout:fixed;width:100%}
.tabla-dlt th{position:sticky;top:0;background:#DDEBF7;border-right:1px solid #C2D3EA;border-bottom:1px solid #9DB4D8;height:40px;font-weight:bold;z-index:1}
.tabla-dlt td{border-right:1px solid #E3E7EE;border-bottom:1px solid #E3E7EE;height:24px;padding:0;overflow:hidden;white-space:nowrap}
.tabla-dlt td.num,.tabla-dlt th.num{width:42px;background:#F3F5F9;text-align:center;color:#595959;cursor:pointer;user-select:none}
.tabla-dlt tr.sel td.num{background:#2F5597;color:#fff}
.tabla-dlt tr.sel td{box-shadow:inset 0 0 0 999px rgba(47,85,151,.10)}
.tabla-dlt td input{border:none;background:transparent;width:100%;height:23px;min-height:0;border-radius:0;padding:0 5px}
.tabla-dlt td input:focus{background:#fff;outline:2px solid #2F5597;outline-offset:-2px}
.tabla-dlt td input.der{text-align:right}
.tabla-dlt td span{display:block;padding:0 5px;overflow:hidden;text-overflow:ellipsis}
.tabla-dlt td span.der{text-align:right}
.dlt-pie{display:flex;align-items:center;gap:6px}
.cuadro{width:14px;height:14px;border:1px solid #A6A6A6;flex:none}
</style>
</head>
<body>
<div id="arriba"><div id="pestanas" style="display:flex"></div><button id="botonDLT" title="Tabla de tiempos DLT por proveedor (core.ddmrp_proveedores_dlt): se llena a mano.&#10;Se pueden agregar, quitar y cambiar filas. Al guardar se recalculan DLT MAX / MIN&#10;y las pestañas de grupos.">⏱&nbsp;&nbsp;Tiempos DLT</button></div>
<div id="contenido"></div>
<script>
"use strict";
// ----------------------------------------------------------------------------- diseño (como ddmrp_v1_ventana.py)
const FILA_PAR = "#F7F9FC", ALTO_FILA = 22, ANCHO_MAX_COL = 380, LINEAS_ENCABEZADO = 5, MAX_PARTE_FIJA = 0.6;
const TODAS = "(Todas)", VACIO = "(Vacío)";
const COLORES_TARJETAS = ["#2F5597", "#7F7F7F", "#31859C", "#8064A2", "#FFC000", "#00B050"];
const TEXTO_ACTUALIZAR = "⟳  Actualizar todo", TEXTO_RECALCULAR = "Solo recalcular";

// ----------------------------------------------------------------------------- ayudas
const $ = (s, e = document) => e.querySelector(s);
function h(tag, props, ...hijos) {
  const e = document.createElement(tag);
  if (props) for (const [k, v] of Object.entries(props)) {
    if (v === null || v === undefined || v === false) continue;
    if (k === "class") e.className = v;
    else if (k === "text") e.textContent = v;
    else if (k === "html") e.innerHTML = v;
    else if (k === "style") e.style.cssText = v;
    else if (k.startsWith("on")) e.addEventListener(k.slice(2), v);
    else e.setAttribute(k, v === true ? "" : v);
  }
  for (const x of hijos.flat()) if (x !== null && x !== undefined && x !== false) e.append(x.nodeType ? x : String(x));
  return e;
}
function esc(s) { return String(s).replace(/[&<>"]/g, c => ({"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;"}[c])); }
const dormir = ms => new Promise(r => setTimeout(r, ms));
const ENTERO = new Intl.NumberFormat("en-US", {maximumFractionDigits: 0});
const fmt = n => ENTERO.format(n);
function esperando(si) { document.body.classList.toggle("esperando", si); }

async function api(metodo, url, cuerpo) {
  const r = await fetch(url, {method: metodo, headers: metodo === "POST" ? {"Content-Type": "application/json", "X-DDMRP": "1"} : {},
                              body: cuerpo ? JSON.stringify(cuerpo) : undefined});
  if (!r.ok) {
    let m = await r.text();
    try { m = JSON.parse(m).error || m; } catch (e) {}
    throw new Error(m);
  }
  return r.json();
}

// Cómo se ve cada valor: con el formato de su columna, igual que la ventana (FORMATO_COLUMNAS de
// ddmrp_v1_excel.py; las demás con 2 decimales). "Todos" = el número completo (pestaña Cálculos).
const FORMATOS = {};
function formateador(dec) {
  if (!FORMATOS[dec]) FORMATOS[dec] = dec === "Todos"
    ? new Intl.NumberFormat("en-US", {maximumFractionDigits: 10})
    : new Intl.NumberFormat("en-US", {minimumFractionDigits: +dec, maximumFractionDigits: +dec});
  return FORMATOS[dec];
}
function aTexto(v, formato) {                                // formato: [tipo, decimales] o "Todos"
  if (v === null || v === undefined) return "";
  if (typeof v === "boolean") return v ? "SI" : "NO";
  if (typeof v === "number") {
    if (formato === "Todos") return formateador("Todos").format(v);
    const [tipo, dec] = formato || ["numero", 2];
    if (tipo === "dolar") return (v < 0 ? "-$" : "$") + formateador(dec).format(Math.abs(v));
    if (tipo === "porcentaje") return formateador(dec).format(v) + "%";      // el valor ya viene *100
    return formateador(dec).format(v);
  }
  const f = formato && formato[0] === "fecha" && /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(v).trim());
  if (f) return `${f[3]}/${f[2]}/${f[1]}`;                   // aaaa-mm-dd -> dd/mm/aaaa
  return String(v).trim();
}
function aNumero(v) {                                         // como pd.to_numeric(errors="coerce")
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return v ? 1 : 0;
  if (typeof v === "string") {
    const t = v.trim();
    if (/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(t)) return parseFloat(t);
  }
  return NaN;
}
const compararTexto = (a, b) => a < b ? -1 : a > b ? 1 : 0;
const lienzo = document.createElement("canvas").getContext("2d");
function medir(texto, negrita) { lienzo.font = (negrita ? "bold " : "") + "9pt 'Segoe UI'"; return lienzo.measureText(texto).width; }
function envolver(texto, anchoPx) {
  const lineas = []; let actual = "";
  for (const p of texto.split(/\s+/).filter(Boolean)) {
    const prueba = (actual + " " + p).trim();
    if (!actual || medir(prueba, true) <= anchoPx) actual = prueba;
    else { lineas.push(actual); actual = p; }
  }
  if (actual) lineas.push(actual);
  return lineas;
}
function tarjeta(titulo, color, nota) {
  const valor = h("div", {class: "tarjeta-valor"});
  const caja = h("div", {class: "tarjeta", style: color ? `border-left-color:${color}` : null},
                 h("div", {class: "tarjeta-titulo"}, titulo), valor, nota ? h("div", {class: "tarjeta-nota"}, nota) : null);
  return [caja, valor];
}
function seccion(titulo, subtitulo, ...hijos) {
  return h("div", {class: "ficha"}, h("div", {class: "ficha-titulo"}, titulo),
           subtitulo ? h("div", {class: "gris"}, subtitulo) : null, ...hijos);
}
const separador = () => h("div", {class: "separador"});

// Colores para leer SQL y las fórmulas estilo Excel (como ResaltadorSQL / ResaltadorFormula)
const REGLAS_SQL = [
  [/\b(SELECT|FROM|WHERE|WITH|AS|CASE|WHEN|THEN|ELSE|END|AND|OR|NOT|IS|NULL|IN|FILTER|OVER|PARTITION|BY|ORDER|GROUP|MATERIALIZED|LEFT|JOIN|ON|DISTINCT|UNION|ALL|LIMIT|BETWEEN|LIKE|ILIKE|EXISTS|ASC|DESC)\b/gi, "color:#0B57D0;font-weight:bold"],
  [/\b[A-Za-z_][A-Za-z0-9_]*(?=\s*\()/g, "color:#8E24AA;font-weight:bold"],
  [/\b\d+(\.\d+)?\b/g, "color:#B45F06"],
  [/'[^']*'/g, "color:#188038"],
  [/"[^"]*"/g, "color:#1F3864;background:#E8F0FE"],
  [/--.*$/g, "color:#7F7F7F;font-style:italic"],
];
const REGLAS_FORMULA = [
  [/\b\d+(\.\d+)?\b/g, "color:#B45F06"],
  [/[A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑ.]*(?=\()/g, "color:#8E24AA;font-weight:bold"],
  [/\b(VACÍO|VERDADERO|FALSO|mismo)\b/g, "color:#0B57D0;font-weight:bold"],
  [/"[^"]*"/g, "color:#188038"],
  [/\[[^\]]*\]/g, "color:#1F3864;background:#E8F0FE"],
  [/^=/g, "color:#0B57D0;font-weight:bold"],
];
function resaltar(texto, reglas, titulo = false) {
  return texto.split("\n").map((linea, n) => {
    if (titulo && n === 0) return `<span style="color:#1F3864;font-weight:bold">${esc(linea)}</span>`;
    const estilo = new Array(linea.length).fill("");
    for (const [re, st] of reglas) {
      re.lastIndex = 0; let m;
      while ((m = re.exec(linea))) {
        if (!m[0].length) { re.lastIndex++; continue; }
        for (let k = m.index; k < m.index + m[0].length; k++) estilo[k] = st;
      }
    }
    let out = "", k = 0;
    while (k < linea.length) {
      const st = estilo[k]; let j = k;
      while (j < linea.length && estilo[j] === st) j++;
      const parte = esc(linea.slice(k, j));
      out += st ? `<span style="${st}">${parte}</span>` : parte;
      k = j;
    }
    return out;
  }).join("\n");
}

// Mensajes (como QMessageBox)
function dialogo(titulo, texto, botones, tipo) {
  return new Promise(resolver => {
    const fondo = h("div", {class: "modal-fondo msg"});
    const cerrar = v => { fondo.remove(); window.removeEventListener("keydown", tecla, true); resolver(v); };
    const tecla = e => {
      if (fondo !== [...document.querySelectorAll(".modal-fondo")].pop()) return;
      if (e.key === "Escape") { e.stopPropagation(); e.preventDefault(); cerrar(botones.length > 1 ? false : true); }
    };
    const caja = h("div", {class: "modal"}, h("div", {class: "modal-titulo"}, titulo),
                   h("div", {class: "modal-texto " + (tipo || "")}, texto),
                   h("div", {class: "modal-botones"}, botones.map(([t, v, clase]) => h("button", {class: clase || null, onclick: () => cerrar(v)}, t))));
    fondo.append(caja);
    document.body.append(fondo);
    window.addEventListener("keydown", tecla, true);
    caja.querySelector(".modal-botones button:last-child").focus();
  });
}
const mensaje = (titulo, texto, tipo) => dialogo(titulo, texto, [["Aceptar", true, "primario"]], tipo);
const preguntar = (titulo, texto) => dialogo(titulo, texto, [["No", false], ["Sí", true, "primario"]]);

// ----------------------------------------------------------------------------- ventana con una pestaña por grupo
const app = {grupos: [], paneles: {}, cargando: new Set(), pendientes: new Set(), ocupado: false, actual: -1, contenedores: []};

async function iniciar() {
  let cfg;
  try { cfg = await api("GET", "api/config"); }
  catch (e) { document.body.append(h("div", {class: "cargando"}, "No se pudo conectar con el programa: " + e.message)); return; }
  document.title = cfg.titulo;
  app.grupos = cfg.grupos;
  cfg.grupos.forEach((nombre, i) => {
    $("#pestanas").append(h("div", {class: "pestana", onclick: () => cambiar(i)}, nombre));
    const c = h("div", {class: "contenedor", style: "display:none"});
    $("#contenido").append(c);
    app.contenedores.push(c);
  });
  $("#botonDLT").addEventListener("click", tiemposDLT);
  document.addEventListener("mousedown", e => {                // un clic afuera cierra las listas desplegables
    for (const p of document.querySelectorAll(".popup-filtro, .popup-ejemplo"))
      if (!p.contains(e.target) && !(p._dueno && p._dueno.contains(e.target))) p._cerrar();
  });
  cambiar(0);
}

function cambiar(i) {
  if (i === app.actual) return;
  app.actual = i;
  document.querySelectorAll(".pestana").forEach((t, k) => t.classList.toggle("activa", k === i));
  app.contenedores.forEach((c, k) => c.style.display = k === i ? "flex" : "none");
  const panel = app.paneles[i];
  if (panel) {
    panel.redibujar();
    if (app.pendientes.has(i) && !app.ocupado) {              // las tablas resumen cambiaron desde que se leyó
      app.pendientes.delete(i);
      panel.actualizar(false);
    }
    return;
  }
  cargarGrupo(i);
}

function mensajeCarga(i, texto, reintentar) {
  const c = app.contenedores[i];
  c.innerHTML = "";
  c.append(h("div", {class: "cargando"}, texto,
             reintentar ? h("button", {onclick: () => cargarGrupo(i)}, "Volver a intentar") : null));
}

async function cargarGrupo(i) {
  if (app.cargando.has(i)) return;
  app.cargando.add(i);
  const nombre = app.grupos[i];
  mensajeCarga(i, `Leyendo los datos y haciendo los cálculos de ${nombre}...`);
  esperando(true);
  let datos;
  try { datos = await api("GET", `api/grupo/${i}`); }
  catch (e) {
    app.cargando.delete(i); esperando(false);
    mensajeCarga(i, `No se pudo leer ${nombre}:\n\n${e.message}`, true);
    return;
  }
  app.cargando.delete(i); esperando(false);
  try {
    const c = app.contenedores[i];
    c.innerHTML = "";
    app.paneles[i] = new Panel(i, c, datos);
    app.paneles[i].habilitarBotones(!app.ocupado);
  } catch (e) {
    console.error(e);
    mensajeCarga(i, `No se pudo armar la pestaña ${nombre} (revisa la carpeta del grupo):\n\n${e.message}`, true);
  }
}

function bloquear(si) {                                       // mientras una pestaña actualiza, ninguna otra puede
  app.ocupado = si;
  for (const p of Object.values(app.paneles)) p.habilitarBotones(!si);
  $("#botonDLT").disabled = si;
}

// ----------------------------------------------------------------------------- filtro de una columna (FiltroMultiple)
class Filtro {
  constructor(col, titulo, alCambiar, predefinidos = []) {
    this.col = col; this.titulo = titulo; this.alCambiar = alCambiar;
    this.predefinidos = predefinidos;                         // [[texto del botón, valores que marca]] (Empresa · Marca)
    this.valores = []; this.elegidos = []; this.popup = null;
    this.texto = h("span", {class: "filtro-texto"});
    this.boton = h("button", {class: "filtro", onclick: () => this.popup ? this.cerrar() : this.abrir()},
                   this.texto, h("span", {class: "flecha"}, "▾"));
    this.pintar();
  }
  activo() { return this.elegidos.length > 0; }
  pintar() {
    const e = this.elegidos;
    this.texto.textContent = !e.length ? TODAS : e.length === 1 ? e[0] : `(${e.length}) ` + e.join(", ");
    this.boton.title = `Filtrar por ${this.titulo}: clic para marcar uno o varios valores` + (e.length ? "\n\nMarcados:\n" + e.join("\n") : "");
    this.boton.classList.toggle("activo", this.activo());
  }
  ponerValores(v) {                                           // los que quedan con los demás filtros
    if (v.length !== this.valores.length || v.some((x, k) => x !== this.valores[k])) {
      this.valores = v;
      if (this.popup) this.llenar();
    }
  }
  fijar(elegidos, avisar = true) {
    this.elegidos = [...new Set(elegidos)];
    this.pintar();
    if (this.popup) this.llenar();
    if (avisar) this.alCambiar();
  }
  limpiar(avisar = true) { this.fijar([], avisar); }
  abrir() {
    this.buscar = h("input", {type: "search", placeholder: "Buscar…  (Enter: marca los que coinciden)", oninput: () => this.filtrarLista(),
                              onkeydown: e => { if (e.key === "Enter") this.marcarVisibles(); if (e.key === "Escape") this.cerrar(); }});
    this.lista = h("div", {class: "lista"});
    const reglas = this.predefinidos.length ? h("div", {class: "popup-botones"}, ...this.predefinidos.map(([texto, valores]) =>
      h("button", {title: "Marca solo las combinaciones de la regla:\n" + valores.join("\n"), onclick: () => this.fijar(valores)}, texto))) : null;
    this.popup = h("div", {class: "popup-filtro"}, this.buscar, reglas, this.lista,
                   h("div", {class: "popup-botones"}, h("button", {onclick: () => this.marcarVisibles()}, "Marcar visibles"),
                     h("button", {onclick: () => this.limpiar()}, "Quitar todo"), h("button", {onclick: () => this.cerrar()}, "Cerrar")));
    this.popup._dueno = this.boton;
    this.popup._cerrar = () => this.cerrar();
    document.body.append(this.popup);
    this.llenar();
    const r = this.boton.getBoundingClientRect();
    let masLargo = "";
    for (const v of this.valores) if (v.length > masLargo.length) masLargo = v;
    const ancho = Math.min(Math.max(r.width, 300, medir(masLargo, false) + 60), 520), alto = 400;
    const izq = Math.max(4, Math.min(r.left, window.innerWidth - ancho - 4));
    const arriba = r.bottom + 2 + alto > window.innerHeight ? Math.max(4, r.top - alto - 2) : r.bottom + 2;
    Object.assign(this.popup.style, {left: izq + "px", top: arriba + "px", width: ancho + "px", height: alto + "px"});
    this.buscar.focus();
  }
  cerrar() { if (this.popup) { this.popup.remove(); this.popup = null; } }
  llenar() {
    const arriba = this.lista.scrollTop;
    const elegidos = new Set(this.elegidos), disponibles = new Set(this.valores);
    const frag = document.createDocumentFragment();
    // los marcados que ya no quedan con los demás filtros van primero, para poder quitarlos
    for (const v of [...this.elegidos.filter(x => !disponibles.has(x)), ...this.valores]) {
      const cb = h("input", {type: "checkbox"});
      cb.checked = elegidos.has(v);
      cb.addEventListener("change", () => this.cambio(v, cb.checked));
      frag.append(h("label", {class: "item"}, cb, v));
    }
    this.lista.innerHTML = "";
    this.lista.append(frag);
    this.filtrarLista();
    this.lista.scrollTop = arriba;
  }
  filtrarLista() {
    const b = this.buscar.value.trim().toUpperCase();
    for (const it of this.lista.children) it.style.display = b && !it.textContent.toUpperCase().includes(b) ? "none" : "";
  }
  cambio(v, si) {
    if (si && !this.elegidos.includes(v)) this.elegidos.push(v);
    else if (!si) this.elegidos = this.elegidos.filter(x => x !== v);
    this.pintar();
    this.alCambiar();
  }
  marcarVisibles() {
    const visibles = [...this.lista.children].filter(it => it.style.display !== "none").map(it => it.textContent);
    this.fijar([...this.elegidos, ...visibles]);
  }
}

// ----------------------------------------------------------------------------- filtro Empresa · Marca en árbol (FiltroArbol)
// Como el filtro de fechas de Power BI: cada empresa con su casilla y, al desplegarla (›), sus marcas. Marcar la
// empresa marca todas sus marcas; a medias = solo algunas. Los valores siguen siendo "EMPRESA · MARCA".
const SEP = " · ";
class FiltroArbol extends Filtro {
  pintar() {
    super.pintar();
    if (!this.elegidos.length) return;
    const por = new Map();
    for (const v of this.elegidos) { const e = v.split(SEP)[0]; por.set(e, (por.get(e) || 0) + 1); }
    this.texto.textContent = [...por].map(([e, n]) => `${e} (${n})`).join(", ");
  }
  llenar() {
    if (!this.abiertas) this.abiertas = new Set();            // empresas desplegadas (se mantienen al rehacer)
    const arriba = this.lista.scrollTop, elegidos = new Set(this.elegidos), disponibles = new Set(this.valores);
    const grupos = new Map();
    for (const v of [...this.elegidos.filter(x => !disponibles.has(x)), ...this.valores]) {
      const k = v.indexOf(SEP), e = k < 0 ? v : v.slice(0, k), m = k < 0 ? "" : v.slice(k + SEP.length);
      if (!grupos.has(e)) grupos.set(e, new Map());
      grupos.get(e).set(m, v);
    }
    const frag = document.createDocumentFragment();
    for (const e of [...grupos.keys()].sort(compararTexto)) {
      const hijos = [...grupos.get(e)].sort((a, b) => compararTexto(a[0], b[0]));
      const cont = h("div", {class: "arbol-hijos"});
      for (const [m, v] of hijos) {
        const cb = h("input", {type: "checkbox"});
        cb.checked = elegidos.has(v);
        cb.addEventListener("change", () => this.cambio(v, cb.checked));
        const it = h("label", {class: "item"}, cb, m);
        it._valor = v;
        cont.append(it);
      }
      const marcadas = hijos.filter(([, v]) => elegidos.has(v)).length;
      const cbE = h("input", {type: "checkbox"});
      cbE.checked = marcadas === hijos.length; cbE.indeterminate = marcadas > 0 && marcadas < hijos.length;
      cbE.addEventListener("change", () => {               // la empresa: marca o quita todas sus marcas (las visibles)
        const vis = [...cont.children].filter(it => it.style.display !== "none").map(it => it._valor);
        this.fijar(cbE.checked ? [...this.elegidos, ...vis] : this.elegidos.filter(x => !vis.includes(x)));
      });
      const nodo = h("div", {class: "arbol-nodo" + (this.abiertas.has(e) ? " abierto" : "")});
      const abrir = () => { nodo.classList.toggle("abierto"); nodo.classList.contains("abierto") ? this.abiertas.add(e) : this.abiertas.delete(e); };
      nodo.append(h("div", {class: "item arbol-empresa"}, h("span", {class: "arbol-flecha", onclick: abrir}, "›"), cbE,
                    h("span", {class: "arbol-nombre", onclick: abrir}, e)), cont);
      frag.append(nodo);
    }
    this.lista.innerHTML = "";
    this.lista.append(frag);
    this.filtrarLista();
    this.lista.scrollTop = arriba;
  }
  filtrarLista() {
    const b = this.buscar.value.trim().toUpperCase();
    for (const nodo of this.lista.children) {
      let vis = 0;
      for (const it of nodo.lastChild.children) {
        const ok = !b || it._valor.toUpperCase().includes(b);
        it.style.display = ok ? "" : "none";
        vis += ok;
      }
      nodo.style.display = vis ? "" : "none";
      nodo.classList.toggle("buscando", !!b);             // al buscar se ven las marcas que coinciden
    }
  }
  cambio(v, si) { super.cambio(v, si); this.llenar(); }    // para que la casilla de la empresa quede al día
  marcarVisibles() {
    const vis = [];
    for (const nodo of this.lista.children) for (const it of nodo.lastChild.children) if (it.style.display !== "none" && nodo.style.display !== "none") vis.push(it._valor);
    this.fijar([...this.elegidos, ...vis]);
  }
}

// ----------------------------------------------------------------------------- lo de cada pestaña de grupo (VentanaDDMRP)
class Panel {
  constructor(i, cont, p) {
    this.i = i; this.cont = cont;
    this.orden = {}; this.verOcultas = false; this.buscado = "";
    this.anchos = {}; this.lineas = {}; this.seleccion = new Set(); this.anclaSel = null;
    this.itemEjemplo = null; this.formulaActual = null; this.actualizando = false; this.indices = [];
    this.cargarDatos(p, true);
    this.construir();
    this.filtrar();
  }

  cargarDatos(p, primera) {
    this.p = p; this.columnas = p.columnas; this.n = p.color_fila.length; this.vals = p.valores;
    this.colorFila = p.color_fila; this.numericas = new Set(p.numericas); this.formulas = p.formulas;
    this.embudo = p.embudo; this.sql = p.sql;
    this.pos = {}; this.columnas.forEach((c, k) => this.pos[c] = k);
    if (primera) {
      this.grupos = p.grupos.map(g => ({nombre: g.nombre, columnas: g.columnas, abierto: g.abierto}));
      this.ocultas = p.ocultas; this.ancla = p.ancla;
      const corte = this.ancla ? this.columnas.indexOf(this.ancla) + 1 : 0;
      this.fijas = this.columnas.slice(0, corte); this.moviles = this.columnas.slice(corte);
      this.filtrosVentana = p.filtros_ventana; this.indicadores = p.indicadores;
      this.coloresFila = p.colores_fila; this.nombresEnc = p.nombres_encabezado || {};
    }
    this.colorDe = {};
    for (const [n, c] of p.colores_fila) this.colorDe[n] = c;
    if (this.itemEjemplo !== null && this.itemEjemplo >= this.n) this.itemEjemplo = null;
    this.seleccion = new Set([...this.seleccion].filter(x => x < this.n));
    this.prepararTextos();
  }

  prepararTextos() {                                          // texto de cada celda y texto para el buscador
    const numero = ["numero", this.p.decimales];
    this.textos = {};
    for (const c of this.columnas) {
      const v = this.vals[c], t = new Array(this.n), formato = (this.p.formatos || {})[c] || numero;
      for (let r = 0; r < this.n; r++) t[r] = aTexto(v[r], formato);
      this.textos[c] = t;
    }
    for (const [c, t] of Object.entries(this.p.virtuales || {})) this.textos[c] = t;   // Empresa · Marca (solo filtra)
    const cols = this.columnas.map(c => this.textos[c]), b = new Array(this.n);
    for (let r = 0; r < this.n; r++) {
      let s = cols[0][r];
      for (let k = 1; k < cols.length; k++) s += " | " + cols[k][r];
      b[r] = s.toUpperCase();
    }
    this.busqueda = b;
  }

  construir() {
    const raiz = h("div", {class: "grupo"});
    this.cont.append(raiz);
    raiz.append(this.barraTitulo());
    this.subpestanas = h("div", {class: "subpestanas"});
    this.tabs = [h("div", {class: "tab"}), h("div", {class: "tab tab-scroll"}), h("div", {class: "tab"})];
    ["Datos del ítem", "Filtros", "Cálculos"].forEach((t, k) => this.subpestanas.append(h("div", {class: "subpestana", onclick: () => this.verTab(k)}, t)));
    raiz.append(h("div", {class: "cuerpo"}, this.subpestanas, h("div", {class: "subcuerpo"}, ...this.tabs)));
    this.verTab(0);
    this.pestanaDatos();
    this.pestanaFiltros();
    this.pestanaCalculos();
  }

  verTab(k) {
    [...this.subpestanas.children].forEach((t, j) => t.classList.toggle("activa", j === k));
    this.tabs.forEach((t, j) => t.style.display = j === k ? "flex" : "none");
    if (k === 0) this.redibujar();
  }

  // ======================================================================= barra de título
  barraTitulo() {
    this.lblSub = h("div", {class: "subtitulo"});
    this.lblFecha = h("div", {class: "fecha"});
    this.bActualizar = h("button", {class: "actualizar", onclick: () => this.actualizar(true),
      title: "Corre todas las tablas resumen del DDMRP (en el orden de master_llantas.py)\ny después vuelve a leer los datos y a hacer los cálculos. Tarda 1 a 2 minutos."}, TEXTO_ACTUALIZAR);
    this.bRecalcular = h("button", {class: "recalcular", onclick: () => this.actualizar(false),
      title: "Vuelve a leer los datos y las fórmulas (formulas.sql) sin correr las tablas\nresumen. Úsalo cuando cambias una fórmula. Tarda unos segundos."}, TEXTO_RECALCULAR);
    const barra = h("div", {class: "barra"},
      h("div", {class: "barra-izq"}, h("div", {class: "titulo"}, `DDMRP CONSOLIDADO · ${this.p.nombre}`), this.lblSub),
      h("div", {class: "caja-fecha"}, h("div", {class: "chico"}, "DATOS AL"), this.lblFecha),
      this.bActualizar, this.bRecalcular, h("div", {class: "estirar"}),
      h("div", {class: "fijos-titulo"}, "Filtros fijos:"),
      ...this.p.filtros_ddmrp.map(f => h("div", {class: "fijo"}, h("div", {class: "fijo-titulo"}, "✔ " + f.tarjeta), h("div", {class: "fijo-valor"}, f.valor))));
    this.mostrarFecha();
    return barra;
  }
  mostrarFecha() {
    this.lblFecha.textContent = this.p.fecha;
    this.lblSub.textContent = `Solo lectura  ·  ${fmt(this.n)} ítems  ·  ${this.formulas.length} fórmulas`;
  }
  habilitarBotones(si) { this.bActualizar.disabled = !si; this.bRecalcular.disabled = !si; }

  // ======================================================================= Actualizar todo / Solo recalcular
  async actualizar(todo) {
    if (this.actualizando || app.ocupado) return;
    if (todo && !await preguntar("Actualizar todo",
        "Se van a actualizar las tablas resumen del DDMRP en el DWH, igual que el DDMRP.bat\n" +
        "(ddmrp_bodega, ddmrp_inventario, ddmrp_ventas_picos, ...). Tarda 1 a 2 minutos.\n\n" +
        "Después se recalculan los datos de esta pestaña. ¿Continuar?")) return;
    this.actualizando = true;
    bloquear(true);
    const boton = todo ? this.bActualizar : this.bRecalcular;
    boton.textContent = "⟳  Actualizando...";
    esperando(true);
    this.estado("Actualizando: leyendo el DWH y haciendo los cálculos...");
    try {
      const {id} = await api("POST", "api/actualizar", {grupo: this.i, todo});
      let t;
      while (true) {
        await dormir(400);
        t = await api("GET", "api/progreso");
        if (t.id !== id) throw new Error("Se perdió el seguimiento de la actualización.");
        if (t.terminado) break;
        if (t.fase === "tablas" && t.nombre) {
          boton.textContent = `⟳  Tablas resumen ${t.i}/${t.total}...`;
          this.estado(`Actualizando tablas resumen: ${t.i} de ${t.total} · ${t.nombre}...`);
        } else if (todo && t.fase === "recalculando") {
          boton.textContent = "⟳  Recalculando...";
          this.estado("Tablas resumen listas. Leyendo el DWH y haciendo los cálculos...");
        }
      }
      esperando(false);
      if (t.fallidos) {
        const detalle = t.fallidos.map(([n, e]) => `  • ${n}: ${e}`).join("\n");
        await mensaje("Actualizar todo", "Fallaron estas tablas resumen (las demás sí se actualizaron):\n\n" +
                      `${detalle}\n\nNo se recalculó: los datos de antes siguen en pantalla.`, "error");
        return;
      }
      if (t.error) {
        await mensaje("Actualizar", `No se pudo actualizar (los datos de antes siguen en pantalla):\n\n${t.error}`, "error");
        return;
      }
      this.estado("Actualizando: preparando la tabla...");
      const datos = await api("GET", `api/grupo/${this.i}`);
      const faltan = this.columnas.filter(c => !datos.columnas.includes(c));
      if (faltan.length) { await mensaje("Actualizar", `Faltan columnas del reporte: ${faltan.join(", ")}`, "error"); return; }
      this.recargar(datos);                                  // con los filtros y el orden que estaban
      if (todo) app.pendientes = new Set(Object.keys(app.paneles).map(Number).filter(k => k !== this.i));
    } catch (e) {
      esperando(false);
      await mensaje("Actualizar", `No se pudo actualizar (los datos de antes siguen en pantalla):\n\n${e.message}`, "error");
    } finally {
      esperando(false);
      this.actualizando = false;
      this.bActualizar.textContent = TEXTO_ACTUALIZAR;
      this.bRecalcular.textContent = TEXTO_RECALCULAR;
      bloquear(false);
      this.textoEstado();
    }
  }

  recargar(datos) {
    this.cargarDatos(datos, false);
    this.pestanaFiltros();
    this.pestanaCalculos();
    this.mostrarFecha();
    this.filtrar();
  }

  // ======================================================================= pestaña 1: Datos del ítem
  pestanaDatos() {
    const t = this.tabs[0];
    const fila = h("div", {class: "indicadores"});
    const [caja, lbl] = tarjeta("ÍTEMS MOSTRADOS", COLORES_TARJETAS[0], "con los filtros de abajo");
    this.lblMostrados = lbl;
    fila.append(caja);
    this.lblIndicador = [];
    this.indicadores.forEach(([titulo, col, tipo], k) => {
      const nota = tipo === "items" ? "ítems con valor mayor a 0" : "unidades (suma)";
      const [c, l] = tarjeta(titulo.toUpperCase(), COLORES_TARJETAS[(k + 1) % COLORES_TARJETAS.length], nota);
      c.title = `${col}: ${nota}`;
      fila.append(c);
      this.lblIndicador.push([col, tipo, l]);
    });
    t.append(fila, this.panelFiltros(), this.leyenda(), this.tablaDatos());
    this.lblEstado = h("div", {class: "gris pre"});
    t.append(h("div", {class: "pie"}, this.lblEstado, h("div", {class: "estirar"}),
               h("div", {class: "gris"}, "[+] abre un grupo de columnas · [-] lo cierra · clic en un encabezado para ordenar · arrastra el borde de un encabezado para cambiar el ancho")));
    this.calcularAnchos();
    this.aplicarColumnas();
  }

  panelFiltros() {
    this.inpBuscar = h("input", {type: "search", class: "buscar", placeholder: "🔍  Buscar en todo: código, descripción, marca, proveedor...",
                                 oninput: () => { this.buscado = this.inpBuscar.value; this.filtrar(); }});
    this.lblActivos = h("div", {class: "contador", style: "display:none"});
    this.chkOcultas = h("input", {type: "checkbox", onchange: () => { this.verOcultas = this.chkOcultas.checked; this.aplicarColumnas(); }});
    const fila1 = h("div", {class: "fila1"}, this.inpBuscar, this.lblActivos,
      h("button", {onclick: () => this.limpiar()}, "✕  Limpiar filtros"), separador(),
      h("label", {class: "check"}, this.chkOcultas, "Mostrar columnas ocultas"), h("div", {class: "estirar"}), separador(),
      h("button", {class: "exportar", title: "Guarda lo que se ve (filtros y orden actuales) con el formato del Excel final", onclick: () => this.exportar(false)}, "Exportar a Excel"),
      this.p.tiene_validacion ? h("button", {title: "Excel con las fórmulas como fórmulas de Excel y la hoja LÓGICA EMPRESAS", onclick: () => this.exportar(true)}, "Excel de validación") : null);
    const rejilla = h("div", {class: "rejilla-filtros", style: `grid-template-columns:repeat(${this.filtrosVentana.length},minmax(90px,1fr))`});
    this.filtros = {};
    for (const [nombre] of this.filtrosVentana) rejilla.append(h("div", {class: "campo"}, nombre.toUpperCase()));
    for (const [nombre, col] of this.filtrosVentana) {
      const predef = (this.p.predefinidos || {})[col] || [];
      const Clase = (this.p.filtros_arbol || []).includes(col) ? FiltroArbol : Filtro;
      const f = new Clase(col, nombre, () => this.filtrar(), predef);
      if (predef.length) f.fijar(predef[0][1], false);        // al abrir vienen marcadas las reglas (no se guarda)
      this.filtros[col] = f;
      rejilla.append(f.boton);
    }
    return h("div", {class: "panel"}, fila1, rejilla);
  }

  marcarFiltros() {
    const buscado = !!this.buscado.trim();
    this.inpBuscar.classList.toggle("activo", buscado);
    const a = (buscado ? 1 : 0) + Object.values(this.filtros).filter(f => f.activo()).length;
    this.lblActivos.textContent = `${a} filtro${a !== 1 ? "s" : ""} activo${a !== 1 ? "s" : ""}`;
    this.lblActivos.style.display = a > 0 ? "" : "none";
  }

  leyenda() {
    const f = h("div", {class: "leyenda-fila"}, h("span", {class: "campo"}, "COLOR DE FILA"));
    for (const [n, c, e] of this.coloresFila)
      f.append(h("div", {class: "leyenda", title: `${n}: ${e}`}, h("span", {class: "muestra", style: `background:${c}`}),
                 h("span", {html: `<b>${esc(n)}</b>&nbsp;&nbsp;${esc(e)}`})));
    return f;
  }

  // ----------------------------------------------------------------------- la tabla (parte fija + parte desplazable)
  tablaDatos() {
    const parte = cols => {
      const franja = h("div", {class: "franja"}), enc = h("div", {class: "enc"}), cuerpo = h("div", {class: "cuerpo-filas"});
      const interior = h("div", {class: "interior"}, franja, enc, cuerpo);
      return {div: h("div", {class: "pane"}, interior), interior, franja, enc, cuerpo, cols, vis: [], x: {}, ancho: 0};
    };
    this.izq = parte(this.fijas); this.der = parte(this.moviles);
    this.izq.div.classList.add("izq"); this.der.div.classList.add("der");
    this.marco = h("div", {class: "marco"}, this.izq.div, h("div", {class: "ancla"}), this.der.div);
    this.der.div.addEventListener("scroll", () => { this.izq.div.scrollTop = this.der.div.scrollTop; this.programarFilas(); });
    this.izq.div.addEventListener("scroll", () => { if (this.izq.div.scrollTop !== this.der.div.scrollTop) this.izq.div.scrollTop = this.der.div.scrollTop; });
    this.izq.div.addEventListener("wheel", e => {               // las dos partes bajan juntas con UNA barra
      if (e.deltaY && !e.shiftKey) { this.der.div.scrollTop += e.deltaMode === 1 ? e.deltaY * ALTO_FILA : e.deltaY; e.preventDefault(); }
    }, {passive: false});
    for (const p of [this.izq, this.der]) p.cuerpo.addEventListener("mousedown", e => this.clicFila(e));
    new ResizeObserver(() => this.redibujar()).observe(this.marco);
    return this.marco;
  }

  calcularAnchos() {                                          // ancho según el contenido y encabezado en varias líneas
    let maxLineas = 1;
    for (const c of this.columnas) {
      const texto = this.nombresEnc[c] || c;
      let masLargo = "";
      for (const t of this.textos[c]) if (t.length > masLargo.length) masLargo = t;
      const palabras = texto.split(/\s+/).filter(Boolean);
      let palabra = palabras[0] || "";
      for (const p of palabras) if (medir(p, true) > medir(palabra, true)) palabra = p;
      let ancho = Math.ceil(Math.max(medir(masLargo, false) + 20, medir(palabra, true) + 18, 48));
      ancho = Math.min(ancho, ANCHO_MAX_COL);
      let lineas = envolver(texto, ancho - 12);
      while (lineas.length > LINEAS_ENCABEZADO && ancho < ANCHO_MAX_COL) { ancho += 10; lineas = envolver(texto, ancho - 12); }
      this.lineas[c] = lineas.length ? lineas : [texto];
      this.anchos[c] = ancho;
      maxLineas = Math.max(maxLineas, lineas.length);
    }
    this.altoEnc = maxLineas * 16 + 10;
  }

  aplicarColumnas() {        // las de un grupo cerrado no se ven; las ocultas solo con "Mostrar columnas ocultas"
    const cerradas = new Set();
    for (const g of this.grupos) if (!g.abierto) g.columnas.forEach(c => cerradas.add(c));
    const ocultas = this.verOcultas ? new Set() : new Set(this.ocultas);
    this.visibles = new Set(this.columnas.filter(c => !cerradas.has(c) && !ocultas.has(c)));
    this.disponer();
    this.actualizarResumen();
  }

  disponer() {
    for (const p of [this.izq, this.der]) {
      p.vis = p.cols.filter(c => this.visibles.has(c));
      p.x = {};
      let x = 0;
      for (const c of p.vis) { p.x[c] = [x, x + this.anchos[c]]; x += this.anchos[c]; }
      p.ancho = x;
      p.interior.style.width = x + "px";
      this.dibujarEncabezado(p);
    }
    this.redibujar();
  }

  dibujarEncabezado(p) {
    p.enc.innerHTML = "";
    p.enc.style.height = this.altoEnc + "px";
    for (const c of p.vis) {
      const lineas = [...this.lineas[c]];
      if (c in this.orden) lineas[lineas.length - 1] += this.orden[c] ? " ▼" : " ▲";
      const redim = h("div", {class: "redim"});
      const celda = h("div", {class: "th", style: `width:${this.anchos[c]}px`, title: `${c}\n(clic para ordenar)`},
                      h("div", {html: lineas.map(esc).join("<br>")}), redim);
      celda.addEventListener("click", () => { if (!this.arrastrando) this.ordenar(c); });
      redim.addEventListener("mousedown", e => this.empezarAncho(e, c));
      redim.addEventListener("click", e => e.stopPropagation());
      p.enc.append(celda);
    }
  }

  empezarAncho(e, c) {                                        // arrastrar el borde de un encabezado
    e.preventDefault(); e.stopPropagation();
    const x0 = e.clientX, w0 = this.anchos[c];
    this.arrastrando = true;
    const mover = ev => { this.anchos[c] = Math.max(36, w0 + ev.clientX - x0); this.disponer(); };
    const soltar = () => {
      window.removeEventListener("mousemove", mover); window.removeEventListener("mouseup", soltar);
      setTimeout(() => this.arrastrando = false, 0);
    };
    window.addEventListener("mousemove", mover); window.addEventListener("mouseup", soltar);
  }

  redibujar() {        // ancho de la parte fija (máximo 60 % del ancho: si no entra, tiene su propia barra)
    if (!this.marco || !this.marco.isConnected) return;
    const disponible = this.marco.clientWidth;
    if (!disponible) return;
    let ancho = this.izq.ancho;
    if (disponible > 200) ancho = Math.min(ancho, Math.floor(disponible * MAX_PARTE_FIJA));
    this.izq.div.style.width = ancho + "px";
    this.dibujarFranja(this.izq);
    this.dibujarFranja(this.der);
    this.pintarFilas();
  }

  dibujarFranja(p) {   // grupo abierto = línea que termina en [-]; cerrado = [+] (sobre la columna que sigue al grupo)
    const f = p.franja;
    f.innerHTML = "";
    if (!p.vis.length) return;
    const fin = Math.max(...p.vis.map(c => p.x[c][1])), y = 11, usados = [];
    for (const g of this.grupos) {
      if (!p.cols.includes(g.columnas[0])) continue;
      const ultima = this.pos[g.columnas[g.columnas.length - 1]];
      const siguiente = this.columnas.slice(ultima + 1).find(c => c in p.x);
      const propias = g.columnas.filter(c => c in p.x);
      let xb = siguiente !== undefined ? p.x[siguiente][0] + 10 : propias.length ? p.x[propias[propias.length - 1]][1] - 10 : fin - 10;
      while (usados.some(u => Math.abs(xb - u) < 16)) xb += 16;   // grupos seguidos: uno al lado del otro
      usados.push(xb);
      if (g.abierto && propias.length) {
        const x0 = p.x[propias[0]][0] + 3;
        f.append(h("div", {class: "g-linea", style: `left:${x0}px;width:${Math.max(0, xb - 7 - x0)}px;top:${y}px`}),
                 h("div", {class: "g-tick", style: `left:${x0}px;top:${y}px`}));
      }
      const b = h("div", {class: "g-boton", style: `left:${xb - 7}px;top:${y - 7}px`}, g.abierto ? "-" : "+");
      b.addEventListener("click", () => this.abrirCerrar(g));
      b.addEventListener("mouseenter", () => this.estado(`Grupo de columnas: ${g.nombre}  (clic para abrir / cerrar)`));
      b.addEventListener("mouseleave", () => this.textoEstado());
      f.append(b);
    }
  }

  programarFilas() {
    if (this._cuadro) return;
    this._cuadro = requestAnimationFrame(() => { this._cuadro = null; this.pintarFilas(); });
  }

  pintarFilas() {                                             // solo se dibujan las filas que se ven
    if (!this.izq) return;
    const total = this.indices.length;
    for (const p of [this.izq, this.der]) p.cuerpo.style.height = total * ALTO_FILA + "px";
    const arriba = this.der.div.scrollTop, alto = this.der.div.clientHeight;
    const desde = Math.max(0, Math.floor(arriba / ALTO_FILA) - 4);
    const hasta = Math.min(total, Math.ceil((arriba + alto) / ALTO_FILA) + 4);
    for (const p of [this.izq, this.der]) {
      const partes = [];
      for (let k = desde; k < hasta; k++) {
        const r = this.indices[k], color = this.colorFila[r], sel = this.seleccion.has(r);
        const fondo = color ? this.colorDe[color] : k % 2 ? FILA_PAR : "#FFFFFF";
        let html = `<div class="fila${sel ? " sel" : ""}" data-k="${k}" style="top:${k * ALTO_FILA}px;width:${p.ancho}px;${sel ? "" : "background:" + fondo}">`;
        for (const c of p.vis)
          html += `<div class="td${this.numericas.has(c) ? " der" : ""}" style="width:${this.anchos[c]}px">${esc(this.textos[c][r])}</div>`;
        partes.push(html + "</div>");
      }
      p.cuerpo.innerHTML = partes.join("");
    }
  }

  clicFila(e) {                         // seleccionar una fila (Ctrl / Mayús para varias); pasa a ser el ejemplo
    const fila = e.target.closest(".fila");
    if (!fila) return;
    const k = +fila.dataset.k, r = this.indices[k];
    if (e.shiftKey && this.anclaSel !== null) {
      const [a, b] = [Math.min(this.anclaSel, k), Math.max(this.anclaSel, k)];
      this.seleccion = new Set(this.indices.slice(a, b + 1));
    } else if (e.ctrlKey) {
      this.seleccion.has(r) ? this.seleccion.delete(r) : this.seleccion.add(r);
      this.anclaSel = k;
    } else {
      this.seleccion = new Set([r]);
      this.anclaSel = k;
    }
    this.pintarFilas();
    this.elegirEjemplo(r);
  }

  // ----------------------------------------------------------------------- filtros, orden e indicadores
  coincide(col, elegidos) {          // ítems cuyo valor es UNO de los elegidos; (Vacío) = sin valor
    const t = this.textos[col], m = new Uint8Array(this.n);
    if (!elegidos.length) { m.fill(1); return m; }
    const set = new Set(elegidos.filter(v => v !== VACIO)), vacio = elegidos.includes(VACIO);
    for (let r = 0; r < this.n; r++) m[r] = set.has(t[r]) || (vacio && t[r].trim() === "") ? 1 : 0;
    return m;
  }

  filtrar() {
    const cols = Object.keys(this.filtros), mascaras = {};
    for (const c of cols) mascaras[c] = this.coincide(c, this.filtros[c].elegidos);
    const b = this.buscado.trim().toUpperCase(), busq = new Uint8Array(this.n);
    for (let r = 0; r < this.n; r++) busq[r] = !b || this.busqueda[r].includes(b) ? 1 : 0;
    // cada lista desplegable muestra solo los valores que quedan con los DEMÁS filtros
    for (const c of cols) {
      const t = this.textos[c], valores = new Set();
      for (let r = 0; r < this.n; r++) {
        if (!busq[r]) continue;
        let ok = true;
        for (const d of cols) if (d !== c && !mascaras[d][r]) { ok = false; break; }
        if (ok) valores.add(t[r]);
      }
      const ordenados = [...valores].sort(compararTexto);
      this.filtros[c].ponerValores([...ordenados.filter(v => v.trim()), ...(valores.has("") ? [VACIO] : [])]);
    }
    const indices = [];
    for (let r = 0; r < this.n; r++) {
      if (!busq[r]) continue;
      let ok = true;
      for (const d of cols) if (!mascaras[d][r]) { ok = false; break; }
      if (ok) indices.push(r);
    }
    this.indices = indices;
    this.aplicarOrden();
    this.pintar();
  }

  aplicarOrden() {                       // números como número, textos como texto (vacíos al final)
    for (const [c, desc] of Object.entries(this.orden)) {
      if (this.numericas.has(c)) {
        const v = this.vals[c];
        const pares = this.indices.map(r => [r, aNumero(v[r])]);
        pares.sort((a, b) => {
          const na = Number.isNaN(a[1]), nb = Number.isNaN(b[1]);
          if (na || nb) return na === nb ? 0 : na ? 1 : -1;
          return a[1] === b[1] ? 0 : (desc ? (b[1] > a[1] ? 1 : -1) : (a[1] > b[1] ? 1 : -1));
        });
        this.indices = pares.map(x => x[0]);
      } else {
        const t = this.textos[c];
        this.indices.sort((a, b) => { const x = compararTexto(t[a], t[b]); return desc ? -x : x; });
      }
    }
  }

  ordenar(c) {
    const desc = !(c in this.orden ? this.orden[c] : true);
    this.orden = {[c]: desc};
    this.dibujarEncabezado(this.izq);
    this.dibujarEncabezado(this.der);
    this.aplicarOrden();
    this.pintar();
  }

  pintar() {
    this.pintarFilas();
    this.lblMostrados.textContent = `${fmt(this.indices.length)} de ${fmt(this.n)}`;
    for (const [col, tipo, lbl] of this.lblIndicador) {
      const v = this.vals[col];
      let cuenta = 0, suma = 0;
      for (const r of this.indices) {
        const x = aNumero(v[r]);
        if (Number.isNaN(x)) continue;
        if (x > 0) cuenta++;
        suma += x;
      }
      lbl.textContent = tipo === "items" ? fmt(cuenta) : fmt(suma);
    }
    this.marcarFiltros();
    this.textoEstado();
    this.actualizarResumen();
  }

  estado(texto) { if (this.lblEstado) this.lblEstado.textContent = texto; }
  textoEstado() {
    this.estado(`Mostrando ${fmt(this.indices.length)} de ${fmt(this.n)} ítems   ·   'Exportar a Excel' guarda solo lo filtrado, en el orden actual`);
  }

  abrirCerrar(g) { g.abierto = !g.abierto; this.aplicarColumnas(); }

  limpiar() {
    for (const f of Object.values(this.filtros)) f.limpiar(false);
    this.inpBuscar.value = ""; this.buscado = "";
    this.filtrar();
  }

  // ----------------------------------------------------------------------- Exportar a Excel / Excel de validación
  async exportar(validacion) {
    const titulo = validacion ? "Excel de validación" : "Exportar a Excel";
    const obligatorio = this.p.filtro_obligatorio;              // hay que elegir UNA opción en ese filtro
    if (obligatorio && this.filtros[obligatorio]) {
      const e = this.filtros[obligatorio].elegidos;
      if (!(e.length === 1 && e[0] !== VACIO)) { await mensaje(titulo, this.p.aviso_exportar); return; }
    }
    const n = this.indices.length;
    this.estado(`Exportando ${fmt(n)} ítems a Excel...`);
    esperando(true);
    try {
      const r = await fetch("api/exportar", {method: "POST", headers: {"Content-Type": "application/json", "X-DDMRP": "1"},
        body: JSON.stringify({grupo: this.i, indices: this.indices, validacion, ver_ocultas: this.verOcultas,
                              abiertos: Object.fromEntries(this.grupos.map(g => [g.nombre, g.abierto])),
                              buscar: this.buscado.trim(),
                              filtros: Object.fromEntries(Object.entries(this.filtros).map(([c, f]) => [c, f.elegidos]))})});
      if (!r.ok) { let m = await r.text(); try { m = JSON.parse(m).error || m; } catch (e) {} throw new Error(m); }
      const nombre = decodeURIComponent(r.headers.get("X-Nombre-Archivo") || "reporte.xlsx");
      const url = URL.createObjectURL(await r.blob());
      const a = h("a", {href: url, download: nombre});
      document.body.append(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 60000);
      esperando(false);
      this.textoEstado();
      await mensaje(titulo, `Se exportaron ${fmt(n)} ítems a:\n${nombre}\n\n(se guardó en la carpeta de descargas del navegador)`);
    } catch (e) {
      esperando(false);
      this.textoEstado();
      await mensaje(titulo, `No se pudo exportar:\n${e.message}`, "error");
    }
  }

  // ======================================================================= pestaña 2: Filtros
  pestanaFiltros() {
    const t = this.tabs[1];
    t.innerHTML = "";
    const hoja = h("div", {class: "hoja"});
    t.append(hoja);
    // 1. embudo
    const total = Math.max(this.embudo[0], 1);
    const pasos = [["", "Todos los ítems", "core.dim_item completo", "", this.embudo[0], null]];
    this.p.filtros_ddmrp.forEach((f, k) => pasos.push([String(k + 1), f.tarjeta, f.descripcion, f.sql, this.embudo[k + 1], this.embudo[k] - this.embudo[k + 1]]));
    const rej = h("div", {class: "embudo"});
    for (const [num, nombre, desc, sql, quedan, quita] of pasos)
      rej.append(h("div", {class: "circulo"}, num || "∑"),
                 h("div", null, h("div", {class: "emb-nombre"}, nombre), desc ? h("div", {class: "gris"}, desc) : null, sql ? h("div", {class: "codigo"}, sql) : null),
                 h("div", {class: "barra-embudo"}, h("div", {style: `width:max(4px,${(quedan / total * 100).toFixed(3)}%)`})),
                 h("div", {class: "numero"}, fmt(quedan)),
                 quita === null ? h("div", {class: "gris"}, "ítems") : quita ? h("div", {class: "quita"}, `quita ${fmt(quita)}`) : h("div", {class: "gris"}, "no quita ninguno"));
    hoja.append(seccion("1.  ¿Qué ítems entran al reporte?",
      "Filtros fijos del DDMRP. Se aplican en la consulta a core.dim_item, uno tras otro: cada barra muestra cuántos ítems quedan después de ese filtro.",
      rej, h("div", {class: "resultado"}, `→  Entran al reporte ${fmt(this.embudo[this.embudo.length - 1])} ítems.`)));
    // 2. lo que se está viendo
    const [caja, lbl] = tarjeta("ÍTEMS MOSTRADOS");
    this.lblResItems = lbl;
    this.chips = h("div", {class: "chips"});
    this.lblRes = {};
    const datos = h("div", {class: "datos-filtro"});
    for (const nombre of ["Orden", "Grupos cerrados", "Columnas ocultas"]) {
      this.lblRes[nombre] = h("div");
      datos.append(h("div", {class: "negrita"}, nombre + ":"), this.lblRes[nombre]);
    }
    hoja.append(seccion("2.  Lo que estás viendo en 'Datos del ítem'", "Filtros puestos en la pestaña Datos del ítem. Clic en ✕ para quitar uno.",
                        h("div", {class: "fila-res"}, caja, this.chips), datos));
    // 3. consulta SQL
    const pre = h("pre", {class: "sql consulta", style: "display:none"});
    let lista = false;
    const ver = h("button", {onclick: () => {
      const si = pre.style.display === "none";
      if (si && !lista) { pre.innerHTML = resaltar(this.sql, REGLAS_SQL); lista = true; }
      pre.style.display = si ? "" : "none";
      ver.textContent = si ? "Ocultar consulta" : "Mostrar consulta";
      ver.classList.toggle("presionado", si);
    }}, "Mostrar consulta");
    hoja.append(seccion("3.  Consulta SQL que se ejecuta",
      "Datos de origen + todas las fórmulas, en una sola consulta de solo lectura. Azul = palabras de SQL, morado = funciones, recuadro = columnas, verde = textos.",
      h("div", {class: "botones"}, ver, h("button", {onclick: () => this.copiarConsulta()}, "Copiar consulta (para pgAdmin)")), pre));
    this.actualizarResumen();
  }

  actualizarResumen() {                     // pestaña Filtros, sección 2
    if (!this.chips || !this.filtros) return;
    this.chips.innerHTML = "";
    const activos = [];
    const buscado = this.buscado.trim();
    if (buscado) activos.push([`Buscar: '${buscado}'`, () => { this.inpBuscar.value = ""; this.buscado = ""; this.filtrar(); }]);
    for (const [nombre, col] of this.filtrosVentana) {
      const e = this.filtros[col].elegidos;
      if (e.length) activos.push([`${nombre}: ` + e.slice(0, 4).join(", ") + (e.length > 4 ? ` y ${e.length - 4} más` : ""), () => this.filtros[col].limpiar()]);
    }
    if (!activos.length) this.chips.append(h("span", {class: "gris"}, "Sin filtros: se ven todos los ítems."));
    for (const [texto, quitar] of activos)
      this.chips.append(h("button", {class: "chip-quitar", title: "Quitar este filtro", onclick: quitar}, `${texto}   ✕`));
    this.lblResItems.textContent = `${fmt(this.indices.length)} de ${fmt(this.n)}`;
    const orden = Object.entries(this.orden).map(([c, d]) => `${c} (${d ? "mayor a menor" : "menor a mayor"})`).join(", ");
    this.lblRes["Orden"].textContent = orden || "EMPRESA, CODIGO_ITEM (por defecto)";
    this.lblRes["Grupos cerrados"].textContent = this.grupos.filter(g => !g.abierto).map(g => g.nombre).join(", ") || "(ninguno)";
    this.lblRes["Columnas ocultas"].textContent = this.verOcultas ? "se muestran" : (this.ocultas.join(", ") || "(ninguna)");
  }

  async copiarConsulta() {
    try {
      await navigator.clipboard.writeText("SET jit = off;   -- más rápido (solo esta sesión)\n\n" + this.sql);
      await mensaje("Consulta SQL", "Consulta copiada. Pégala en pgAdmin para ejecutarla (solo lectura).");
    } catch (e) { await mensaje("Consulta SQL", "No se pudo copiar: " + e.message, "error"); }
  }

  // ======================================================================= pestaña 3: Cálculos
  pestanaCalculos() {
    const t = this.tabs[2];
    t.innerHTML = "";
    this.calculadaEn = {};
    this.formulas.forEach((f, i) => (this.calculadaEn[f.columna] = this.calculadaEn[f.columna] || []).push(i));
    this.nombresItems = null;
    const nPasos = new Set(this.formulas.map(f => f.paso)).size;
    this.inpEjemplo = h("input", {type: "search", class: "ejemplo", title: "Escribe un código o parte de la descripción. También puedes seleccionar una fila en 'Datos del ítem'.",
      oninput: () => this.listaEjemplo(), onfocus: () => { this.inpEjemplo.select(); this.listaEjemplo(); },
      onkeydown: e => {
        if (e.key === "Escape") { this.cerrarEjemplo(); this.marcarEjemplo(); }
        if (e.key === "Enter" && this.popEjemplo) { const it = this.popEjemplo.querySelector(".item"); if (it) it.click(); }
      }});
    t.append(h("div", {class: "calc-arriba"},
      h("div", {class: "estirar"}, h("div", {class: "seccion"}, "¿Cómo se calcula cada columna?"),
        h("div", {class: "gris"}, `${this.formulas.length} fórmulas en ${nPasos} pasos. Cada paso usa lo calculado en los anteriores. Elige una columna a la izquierda; las fórmulas se cambian en ${this.p.archivo_formulas}.`)),
      h("span", {class: "campo"}, "ÍTEM DE EJEMPLO"), h("div", {class: "ejemplo-caja"}, this.inpEjemplo)));
    this.inpFormula = h("input", {type: "search", placeholder: "Buscar columna o texto en la fórmula (ej. REDONDEA.PAR)...", oninput: () => this.buscarEnArbol()});
    this.arbol = h("div", {class: "arbol"});
    this.hojasArbol = {};
    this.nodosArbol = [];
    const pasos = {};
    this.formulas.forEach((f, i) => {
      if (!pasos[f.paso]) {
        const hijos = h("div");
        const nodo = h("div", null, h("div", {class: "nodo-titulo"}, `Paso ${f.paso}`), hijos);
        nodo._hijos = hijos;
        this.arbol.append(nodo);
        this.nodosArbol.push(nodo);
        pasos[f.paso] = nodo;
      }
      const hoja = h("div", {class: "hoja-arbol" + (f.columna.startsWith("_") ? " aux" : ""), title: f.descripcion || null, onclick: () => this.verFormula(i)}, f.columna);
      hoja._i = i;
      pasos[f.paso]._hijos.append(hoja);
      this.hojasArbol[i] = hoja;
    });
    const izq = h("div", {class: "calc-izq"}, this.inpFormula, this.arbol);
    const divisor = h("div", {class: "divisor"});
    divisor.addEventListener("mousedown", e => {
      e.preventDefault();
      const x0 = e.clientX, w0 = izq.offsetWidth;
      const mover = ev => izq.style.width = Math.max(150, w0 + ev.clientX - x0) + "px";
      const soltar = () => { window.removeEventListener("mousemove", mover); window.removeEventListener("mouseup", soltar); };
      window.addEventListener("mousemove", mover); window.addEventListener("mouseup", soltar);
    });
    this.fichaDiv = h("div", {class: "ficha-panel"});
    t.append(h("div", {class: "calc-cuerpo"}, izq, divisor, this.fichaDiv));
    if (this.itemEjemplo === null || this.itemEjemplo >= this.n) this.itemEjemplo = this.n ? 0 : null;
    this.marcarEjemplo();
    const actual = this.formulaActual;
    this.formulaActual = null;
    const primera = actual !== null && actual < this.formulas.length ? actual : Math.max(0, this.formulas.findIndex(f => !f.columna.startsWith("_")));
    if (this.formulas.length) this.verFormula(primera);
  }

  nombreItem(r) {
    return ["CODIGO_ITEM", "EMPRESA", "DESCRIPCION"].filter(c => c in this.pos)
      .map(c => { const v = this.vals[c][r]; return v === null ? "None" : String(v); }).join(" · ");
  }
  marcarEjemplo() { if (this.inpEjemplo) this.inpEjemplo.value = this.itemEjemplo === null ? "" : this.nombreItem(this.itemEjemplo); }
  cerrarEjemplo() { if (this.popEjemplo) { this.popEjemplo.remove(); this.popEjemplo = null; } }
  listaEjemplo() {
    if (!this.nombresItems) this.nombresItems = Array.from({length: this.n}, (_, r) => this.nombreItem(r));
    const b = this.inpEjemplo.value.trim().toUpperCase();
    const encontrados = [];
    for (let r = 0; r < this.n && encontrados.length < 300; r++)
      if (!b || this.nombresItems[r].toUpperCase().includes(b)) encontrados.push(r);
    this.cerrarEjemplo();
    const pop = h("div", {class: "popup-ejemplo"});
    for (const r of encontrados)
      pop.append(h("div", {class: "item", onmousedown: e => { e.preventDefault(); this.cerrarEjemplo(); this.elegirEjemplo(r); }, onclick: () => { this.cerrarEjemplo(); this.elegirEjemplo(r); }}, this.nombresItems[r]));
    if (!encontrados.length) pop.append(h("div", {class: "item gris"}, "(ningún ítem)"));
    pop._dueno = this.inpEjemplo;
    pop._cerrar = () => { this.cerrarEjemplo(); this.marcarEjemplo(); };
    const rc = this.inpEjemplo.getBoundingClientRect();
    Object.assign(pop.style, {left: rc.left + "px", top: rc.bottom + 2 + "px", minWidth: rc.width + "px", maxWidth: (window.innerWidth - rc.left - 10) + "px"});
    document.body.append(pop);
    this.popEjemplo = pop;
  }
  elegirEjemplo(r) {
    if (r === null || r === undefined || r >= this.n) return;
    this.itemEjemplo = r;
    this.marcarEjemplo();
    if (this.formulaActual !== null) this.verFormula(this.formulaActual, true);
  }

  buscarEnArbol() {
    const texto = this.inpFormula.value.trim().toUpperCase();
    for (const nodo of this.nodosArbol) {
      let alguno = false;
      for (const hoja of nodo._hijos.children) {
        const f = this.formulas[hoja._i];
        const ve = !texto || f.columna.toUpperCase().includes(texto) || (f.legible || "").toUpperCase().includes(texto)
                   || f.sql.toUpperCase().includes(texto) || (f.descripcion || "").toUpperCase().includes(texto);
        hoja.style.display = ve ? "" : "none";
        alguno = alguno || ve;
      }
      nodo.style.display = alguno ? "" : "none";
    }
  }

  irA(j) { this.inpFormula.value = ""; this.buscarEnArbol(); this.verFormula(j); }

  origen(col, antes) {          // fórmula que calculó 'col' antes de la fórmula 'antes' (null = dato de origen)
    const l = this.calculadaEn[col] || [];
    for (let k = l.length - 1; k >= 0; k--) if (l[k] < antes) return l[k];
    return null;
  }
  valorEj(col) {
    if (this.itemEjemplo === null || !(col in this.pos)) return null;
    return aTexto(this.vals[col][this.itemEjemplo], "Todos") || "(vacío)";
  }

  verFormula(i, forzar = false) {
    if (i === this.formulaActual && !forzar) return;
    this.formulaActual = i;
    for (const [k, hoja] of Object.entries(this.hojasArbol)) hoja.classList.toggle("sel", +k === i);
    const f = this.formulas[i], col = f.columna, veces = this.calculadaEn[col];
    const hoja = h("div", {class: "hoja-ficha"});
    // encabezado: paso, nombre y etiquetas
    hoja.append(h("div", {class: "paso"}, `PASO ${f.paso.toUpperCase()}`));
    const tags = [];
    if (col.startsWith("_")) tags.push("AUXILIAR: se usa en otras fórmulas, no se muestra en la tabla");
    if (veces.length > 1) { const n = veces.indexOf(i) + 1; tags.push(`se calcula ${veces.length} veces · esta es la ${n}ª` + (n === veces.length ? " (la final)" : "")); }
    else if (!(col in this.pos) && !col.startsWith("_")) tags.push("no está en las columnas del reporte");
    hoja.append(h("div", {class: "fila-titulo"}, h("div", {class: "grande"}, col), ...tags.map(x => h("span", {class: "tag"}, x))));
    // qué hace
    hoja.append(seccion("¿Qué hace?", null, h("div", {class: "que-hace"},
      f.descripcion || `(sin explicación en ${this.p.archivo_formulas}: se puede agregar con un comentario  -- ...  encima de la fórmula)`)));
    // fórmula (estilo Excel) y, en un botón, cómo está escrita en el .sql
    const sqlCol = `${f.sql}\n    AS "${col}"`;
    const caja = h("pre", {class: "formula", html: f.legible ? resaltar(`${col}\n${f.legible}`, REGLAS_FORMULA, true) : resaltar(sqlCol, REGLAS_SQL)});
    const codigo = h("pre", {class: "sql", style: "display:none;max-height:360px", html: resaltar(sqlCol, REGLAS_SQL)});
    const verSql = h("button", {onclick: () => {
      const si = codigo.style.display === "none";
      codigo.style.display = si ? "" : "none";
      verSql.textContent = si ? "Ocultar el .sql" : "Ver cómo está escrita en el .sql";
      verSql.classList.toggle("presionado", si);
    }}, "Ver cómo está escrita en el .sql");
    hoja.append(seccion("Fórmula", "[COLUMNA] = valor de esa columna para el ítem · verde = texto · morado = función", caja,
      h("div", {class: "pie-formula"}, h("div", {class: "gris"}, `Se calcula con ${this.p.archivo_formulas}, línea ${f.linea} (ahí se cambia).`), h("div", {class: "estirar"}), verSql),
      codigo));
    // ejemplo con un ítem (justo debajo de la fórmula)
    const usa = f.usa;
    if (this.itemEjemplo !== null) {
      const rej = h("div", {class: "ejemplo-rej"});
      let aviso = false;
      for (const c of usa) {
        const valor = this.valorEj(c);
        rej.append(h("div", null, c));
        if (valor === null) rej.append(h("div", {class: "gris"}, "(auxiliar: no se guarda en la tabla)"));
        else {
          const calculos = this.calculadaEn[c] || [];
          let texto = valor;
          if (calculos.length && calculos[calculos.length - 1] !== this.origen(c, i)) { texto += "  *"; aviso = true; }
          rej.append(h("div", {class: "valor pre"}, texto));
        }
        rej.append(h("div"));
      }
      rej.append(h("div", {class: "linea-rej"}), h("div"));
      const v = this.valorEj(col);
      rej.append(h("div", {class: "resultado"}, `= ${col}`), h("div", null, h("span", {class: "resultado-valor"}, v !== null ? v : "(auxiliar: no se guarda en la tabla)")), h("div"));
      hoja.append(seccion(`Ejemplo con un ítem:  ${this.nombreItem(this.itemEjemplo)}`,
        "Valores con todos los decimales. Cambia el ítem arriba a la derecha o seleccionando una fila en 'Datos del ítem'.", rej,
        aviso || veces.length > 1 ? h("div", {class: "gris"}, "* La tabla guarda el valor FINAL de cada columna. Esta columna (o alguna que usa) se vuelve a calcular en otro paso, así que el valor mostrado puede ser el de ese otro paso.") : null));
    }
    // cómo leerla: solo lo que usa esta fórmula
    if (f.ayudas.length) hoja.append(seccion("Cómo leer esta fórmula", "Lo que significa cada parte", ...f.ayudas.map(x => h("div", {class: "ayuda", html: x}))));
    // usa / se usa en
    const usadaPor = [];
    for (let j = i + 1; j < this.formulas.length; j++) if (this.formulas[j].usa.includes(col) && this.origen(col, j) === i) usadaPor.push(j);
    const chipsUsa = h("div", {class: "chips"});
    for (const c of usa) {
      const j = this.origen(c, i);
      if (j === null) chipsUsa.append(h("span", {class: "chip-origen", title: "Viene de la consulta de datos de origen (SQL_ITEMS en ddmrp_consolidado_v1.py)"}, `${c}  · dato de origen`));
      else chipsUsa.append(h("button", {class: "chip", title: this.formulas[j].descripcion || null, onclick: () => this.irA(j)}, `${c}  · paso ${this.formulas[j].paso.split("·")[0].trim()}`));
    }
    const chipsUsada = h("div", {class: "chips"});
    for (const j of usadaPor) chipsUsada.append(h("button", {class: "chip", title: this.formulas[j].descripcion || null, onclick: () => this.irA(j)}, this.formulas[j].columna));
    hoja.append(seccion("Relación con otras columnas", "Clic en una columna calculada para ver su fórmula",
      h("div", {class: "relacion"},
        h("span", {class: "campo"}, "USA"), usa.length ? chipsUsa : h("span", {class: "gris"}, "(ninguna columna: es un valor fijo)"),
        h("span", {class: "campo"}, "SE USA EN"), usadaPor.length ? chipsUsada : h("span", {class: "gris"}, "(ninguna fórmula: es un resultado final del reporte)"))));
    this.fichaDiv.innerHTML = "";
    this.fichaDiv.append(hoja);
    this.fichaDiv.scrollTop = 0;
  }
}

// ----------------------------------------------------------------------------- botón "Tiempos DLT"
async function tiemposDLT() {
  if (app.ocupado || app.cargando.size) { await mensaje("Tiempos DLT", "Espera a que termine de leer o actualizar los datos."); return; }
  let datos;
  esperando(true);
  try { datos = await api("GET", "api/dlt"); }
  catch (e) { esperando(false); await mensaje("Tiempos DLT", `No se pudo abrir la tabla de tiempos DLT:\n\n${e.message}`, "error"); return; }
  esperando(false);
  const guardado = await new VentanaDLT(datos).abrir();
  if (!guardado) return;
  const actual = app.actual;                    // la pestaña abierta se recalcula ya y las demás al volver a ellas
  app.pendientes = new Set(Object.keys(app.paneles).map(Number).filter(k => k !== actual));
  if (app.paneles[actual]) app.paneles[actual].actualizar(false);
}

function numeroDLT(texto) {                     // texto de una celda de tiempo -> número (null si está vacía)
  const t = (texto || "").trim().replace(",", ".");
  if (!t) return null;
  const v = parseFloat(t);
  return Number.isNaN(v) ? null : v;
}
function textoDLT(v) {                          // como f"{v:g}" de Python
  if (v === null || v === undefined) return "";
  let s = Number(v).toPrecision(6);
  if (s.includes("e")) {
    let [m, e] = s.split("e");
    if (m.includes(".")) m = m.replace(/0+$/, "").replace(/\.$/, "");
    const n = parseInt(e, 10);
    return `${m}e${n < 0 ? "-" : "+"}${String(Math.abs(n)).padStart(2, "0")}`;
  }
  if (s.includes(".")) s = s.replace(/0+$/, "").replace(/\.$/, "");
  return s;
}

class VentanaDLT {
  constructor(d) {
    this.d = d; this.cfg = d.config;
    this.porEmpresa = new Map(d.por_empresa.map(([e, c, n]) => [e + "\u0000" + c, n]));
    this.porCodigo = d.por_codigo;
    this.guardado = false;
  }
  abrir() { return new Promise(resolver => { this.resolver = resolver; this.construir(); this.cargar(this.d); }); }

  construir() {
    const cfg = this.cfg;
    this.colEmpresa = 0; this.colCodigo = 1; this.colNombre = 2; this.primerTiempo = 3;
    this.colMax = cfg.columnas.length - 2; this.colMin = cfg.columnas.length - 1;
    this.buscar = h("input", {type: "search", placeholder: "Buscar empresa, código o nombre del proveedor...", oninput: () => this.filtrar()});
    this.tbody = h("tbody");
    const lista = h("datalist", {id: "empresasDLT"}, ...this.d.empresas.map(e => h("option", {value: e})));
    this.tabla = h("table", {class: "tabla-dlt"},
      h("colgroup", null, h("col", {style: "width:42px"}), ...cfg.anchos.map((a, k) => h("col", {style: k === this.colNombre ? "" : `width:${a}px`}))),
      h("thead", null, h("tr", null, h("th", {class: "num"}), ...cfg.columnas.map(([, t]) => h("th", {html: esc(t).replace(/\n/g, "<br>")})))),
      this.tbody);
    this.lblEstado = h("span", {class: "gris"});
    const c = cfg.colores;
    const leyenda = [[c.nueva, "fila nueva"], [c.cambiada, "celda cambiada"], [c.incompleto, "producción, tránsito o aduana en 0 (DLT incompleto)"],
                     [c.repetida, "empresa + proveedor repetidos"]]
      .flatMap(([color, texto]) => [h("span", {class: "cuadro", style: `background:${color}`}), h("span", {class: "gris", style: "margin-right:10px"}, texto)]);
    this.fondo = h("div", {class: "modal-fondo"},
      h("div", {class: "ventana-dlt"},
        h("div", {class: "modal-titulo"}, `Tiempos DLT por proveedor  ·  ${this.d.tabla}`),
        h("div", {class: "dlt-cuerpo"},
          h("div", {class: "seccion"}, "TIEMPOS DLT POR PROVEEDOR (días)"),
          h("div", {class: "gris"}, "Esta tabla se llena a mano. Clic en una celda para cambiarla. DLT MAX = suma de todos los tiempos · DLT MIN = sin el backorder (un tiempo vacío cuenta como 0). Al guardar se recalculan DLT MAX y MIN y las pestañas del consolidado."),
          h("div", {class: "dlt-barra"}, this.buscar,
            h("button", {onclick: () => this.agregar()}, "+  Agregar fila"),
            h("button", {onclick: () => this.quitar()}, "−  Quitar filas seleccionadas"),
            h("button", {onclick: () => this.deshacer()}, "Deshacer cambios")),
          h("div", {class: "dlt-tabla"}, this.tabla, lista),
          h("div", {class: "dlt-pie"}, ...leyenda, h("div", {class: "estirar"}), this.lblEstado,
            h("button", {style: "margin-left:10px", onclick: () => this.cerrar()}, "Cerrar"),
            h("button", {class: "exportar", onclick: () => this.guardar()}, "Guardar en el DWH")))));
    document.body.append(this.fondo);
    this.tecla = e => {
      if (e.key === "Escape" && this.fondo === [...document.querySelectorAll(".modal-fondo")].pop()) { e.preventDefault(); this.cerrar(); }
    };
    window.addEventListener("keydown", this.tecla, true);
  }

  cargar(d) {
    this.filas = [];
    this.originales = {};
    for (const f of d.filas) this.originales[f.id] = f;
    this.quitadas = new Set();
    this.anclaSel = null;
    this.tbody.innerHTML = "";
    for (const f of d.filas) this.nuevaFila(f);
    this.pintarTodas();
    this.filtrar();
  }

  nuevaFila(valores) {
    const cfg = this.cfg;
    const fila = {id: valores.id ?? null, celdas: [], sel: false};
    const num = h("td", {class: "num"});
    num.addEventListener("mousedown", e => { e.preventDefault(); this.seleccionar(fila, e); });
    const tr = h("tr", null, num);
    cfg.columnas.forEach(([columna], c) => {
      let celda;
      if (columna === null) celda = h("span", {class: c >= this.primerTiempo ? "der" : null});
      else {
        const texto = c < this.primerTiempo ? (valores[columna] || "") : textoDLT(valores[columna]);
        celda = h("input", {type: "text", class: c >= this.primerTiempo ? "der" : null, value: texto, spellcheck: "false",
                            list: c === this.colEmpresa ? "empresasDLT" : null, inputmode: c >= this.primerTiempo ? "decimal" : null});
        celda._previo = texto;
        celda.addEventListener("input", () => {
          if (c >= this.primerTiempo && !/^\d{0,4}([.,]\d{0,2})?$/.test(celda.value)) { celda.value = celda._previo; return; }
          celda._previo = celda.value;
          if (c === this.colEmpresa || c === this.colCodigo) this.pintarTodas(); else this.pintarFila(fila);
          this.textoEstado();
        });
        celda.addEventListener("change", () => {          // al salir de la celda: mayúsculas / 45,5 -> 45.5
          if (c === this.colEmpresa || c === this.colCodigo) celda.value = celda.value.trim().toUpperCase();
          else if (celda.value.trim()) celda.value = textoDLT(numeroDLT(celda.value));
          celda._previo = celda.value;
          this.pintarTodas();
          this.textoEstado();
        });
        celda.addEventListener("focus", () => { if (!fila.sel) this.seleccionar(fila, {}); });
      }
      fila.celdas.push(celda);
      tr.append(h("td", null, celda));
    });
    fila.tr = tr;
    this.tbody.append(tr);
    this.filas.push(fila);
    this.numerar();
    return fila;
  }

  numerar() { this.filas.forEach((f, k) => f.tr.firstChild.textContent = k + 1); }
  texto(fila, c) { const x = fila.celdas[c]; return x.tagName === "INPUT" ? x.value : x.textContent; }
  valores(fila) {
    const cfg = this.cfg;
    const v = {ddmrp_empresa: this.texto(fila, this.colEmpresa).trim(), ddmrp_codigo_proveedor: this.texto(fila, this.colCodigo).trim()};
    cfg.tiempos.forEach((col, k) => v[col] = numeroDLT(this.texto(fila, this.primerTiempo + k)));
    return v;
  }

  repetidas() {
    const vistas = new Map(), repetidas = new Set();
    for (const f of this.filas) {
      const v = this.valores(f);
      if (!v.ddmrp_empresa || !v.ddmrp_codigo_proveedor) continue;
      const clave = v.ddmrp_empresa + "\u0000" + v.ddmrp_codigo_proveedor;
      if (vistas.has(clave)) { repetidas.add(f); repetidas.add(vistas.get(clave)); }
      else vistas.set(clave, f);
    }
    return repetidas;
  }
  pintarTodas() { const r = this.repetidas(); for (const f of this.filas) this.pintarFila(f, r); }
  pintarFila(fila, repetidas) {
    const cfg = this.cfg, col = cfg.colores;
    const v = this.valores(fila), original = fila.id === null ? null : this.originales[fila.id];
    const repetida = (repetidas || this.repetidas()).has(fila);
    const nombre = this.porEmpresa.get(v.ddmrp_empresa + "\u0000" + v.ddmrp_codigo_proveedor) || this.porCodigo[v.ddmrp_codigo_proveedor] || "";
    fila.celdas[this.colNombre].textContent = nombre;
    fila.celdas[this.colNombre].title = nombre;
    const max = cfg.tiempos.reduce((s, c) => s + (v[c] || 0), 0), min = cfg.sin_backorder.reduce((s, c) => s + (v[c] || 0), 0);
    fila.celdas[this.colMax].textContent = textoDLT(max);
    fila.celdas[this.colMin].textContent = textoDLT(min);
    cfg.columnas.forEach(([columna], c) => {
      let color = null;
      if (repetida && (c === this.colEmpresa || c === this.colCodigo)) color = col.repetida;
      else if (cfg.obligatorios.includes(columna) && !v[columna]) color = col.incompleto;
      else if (original === null) color = col.nueva;
      else if (columna && v[columna] !== original[columna]) color = col.cambiada;
      else if (columna === null) color = col.solo_ver;
      fila.celdas[c].parentElement.style.background = color || "";
      if (c === this.colMax || c === this.colMin) fila.celdas[c].style.fontWeight = "bold";
    });
  }

  seleccionar(fila, e) {
    const k = this.filas.indexOf(fila);
    if (e.shiftKey && this.anclaSel !== null) {
      const [a, b] = [Math.min(this.anclaSel, k), Math.max(this.anclaSel, k)];
      this.filas.forEach((f, j) => f.sel = j >= a && j <= b);
    } else if (e.ctrlKey) { fila.sel = !fila.sel; this.anclaSel = k; }
    else { this.filas.forEach(f => f.sel = f === fila); this.anclaSel = k; }
    for (const f of this.filas) f.tr.classList.toggle("sel", f.sel);
  }

  filtrar() {
    const b = this.buscar.value.trim().toUpperCase();
    for (const f of this.filas) {
      const texto = [this.colEmpresa, this.colCodigo, this.colNombre].map(c => this.texto(f, c)).join(" ").toUpperCase();
      f.tr.style.display = b && !texto.includes(b) ? "none" : "";
    }
    this.textoEstado();
  }

  agregar() {
    this.buscar.value = "";
    const fila = this.nuevaFila({id: null});
    this.pintarTodas();
    this.filtrar();
    fila.tr.scrollIntoView({block: "nearest"});
    fila.celdas[this.colEmpresa].focus();
  }

  async quitar() {
    const filas = this.filas.filter(f => f.sel);
    if (!filas.length) { await mensaje("Quitar filas", "Selecciona primero las filas (clic en el número de la fila)."); return; }
    const detalle = filas.map(f => `  • ${this.texto(f, this.colEmpresa)}  ${this.texto(f, this.colCodigo)}  ${this.texto(f, this.colNombre)}`).join("\n");
    if (!await preguntar("Quitar filas", `¿Quitar estas ${filas.length} filas?\n\n${detalle}\n\n(Se borran del DWH recién al presionar 'Guardar en el DWH'.)`)) return;
    for (const f of filas) {
      if (f.id !== null) this.quitadas.add(f.id);
      f.tr.remove();
    }
    this.filas = this.filas.filter(f => !f.sel);
    this.anclaSel = null;
    this.numerar();
    this.pintarTodas();
    this.textoEstado();
  }

  async deshacer() {
    const [n, c, q] = this.cambios();
    if (!n.length && !c.length && !q.size) return;
    if (!await preguntar("Deshacer cambios", "¿Descartar los cambios sin guardar y volver a leer la tabla?")) return;
    try { this.d = await api("GET", "api/dlt"); this.cargar(this.d); }
    catch (e) { await mensaje("Deshacer cambios", `No se pudo volver a leer la tabla:\n\n${e.message}`, "error"); }
  }

  cambios() {                                 // (nuevas, cambiadas, quitadas) comparando con lo que se leyó
    const nuevas = [], cambiadas = [];
    for (const f of this.filas) {
      const v = this.valores(f);
      if (f.id === null) nuevas.push(v);
      else {
        const o = this.originales[f.id], distintos = {};
        for (const [c, x] of Object.entries(v)) if (x !== o[c]) distintos[c] = x;
        if (Object.keys(distintos).length) cambiadas.push([f.id, distintos]);
      }
    }
    return [nuevas, cambiadas, new Set(this.quitadas)];
  }

  textoEstado() {
    const [n, c, q] = this.cambios();
    const visibles = this.filas.filter(f => f.tr.style.display !== "none").length;
    let texto = `${visibles} de ${this.filas.length} proveedores`;
    if (n.length || c.length || q.size) texto += `   ·   SIN GUARDAR: ${n.length} nuevas, ${c.length} cambiadas, ${q.size} quitadas`;
    this.lblEstado.textContent = texto;
  }

  async guardar() {
    const [nuevas, cambiadas, quitadas] = this.cambios();
    if (!nuevas.length && !cambiadas.length && !quitadas.size) { await mensaje("Guardar", "No hay cambios para guardar."); return; }
    const errores = [];
    this.filas.forEach((f, r) => {
      const v = this.valores(f);
      if (!v.ddmrp_empresa || !v.ddmrp_codigo_proveedor) errores.push(`Fila ${r + 1}: falta la empresa o el código del proveedor.`);
    });
    if (this.repetidas().size) errores.push("Hay empresa + proveedor repetidos (en rojo): deja solo una fila de cada uno.");
    if (errores.length) { await mensaje("Guardar", "No se guardó:\n\n" + errores.join("\n"), "error"); return; }
    const titulos = Object.fromEntries(this.cfg.columnas.filter(([c]) => c).map(([c, t]) => [c, t.replace(/\n/g, " ").toLowerCase()]));
    const lineas = [];
    for (const v of nuevas) lineas.push(`  + agregar  ${v.ddmrp_empresa}  ${v.ddmrp_codigo_proveedor}`);
    for (const [id, distintos] of cambiadas) {
      const o = this.originales[id];
      const orden = ["ddmrp_empresa", "ddmrp_codigo_proveedor", ...this.cfg.tiempos].filter(c => c in distintos);
      const cambios = orden.map(c => {
        const antes = c in o && typeof o[c] !== "string" ? textoDLT(o[c]) : (o[c] ?? "");
        const ahora = typeof distintos[c] === "string" ? distintos[c] : textoDLT(distintos[c]);
        return `${titulos[c]} ${antes} → ${ahora}`;
      }).join(", ");
      lineas.push(`  ✎ cambiar  ${o.ddmrp_empresa}  ${o.ddmrp_codigo_proveedor}: ${cambios}`);
    }
    for (const id of quitadas) { const o = this.originales[id]; lineas.push(`  − quitar   ${o.ddmrp_empresa}  ${o.ddmrp_codigo_proveedor}`); }
    if (!await preguntar("Guardar en el DWH", `Se van a guardar estos cambios en ${this.d.tabla}:\n\n` + lineas.join("\n") +
                         "\n\nDespués se recalculan DLT MAX y DLT MIN y las pestañas del consolidado. ¿Continuar?")) return;
    esperando(true);
    try { await api("POST", "api/dlt/guardar", {nuevas, cambiadas, quitadas: [...quitadas]}); }
    catch (e) { esperando(false); await mensaje("Guardar", `No se guardó nada (el DWH quedó como estaba):\n\n${e.message}`, "error"); return; }
    esperando(false);
    this.guardado = true;
    await mensaje("Guardar", "Guardado. Se van a recalcular las pestañas del consolidado.");
    this.salir();
  }

  async cerrar() {
    const [n, c, q] = this.cambios();
    if (!this.guardado && (n.length || c.length || q.size))
      if (!await preguntar("Cerrar", "Hay cambios sin guardar. ¿Cerrar sin guardar?")) return;
    this.salir();
  }
  salir() {
    window.removeEventListener("keydown", this.tecla, true);
    this.fondo.remove();
    this.resolver(this.guardado);
  }
}

iniciar();
</script>
</body>
</html>
"""


if __name__ == "__main__":
    main()
