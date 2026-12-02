# =============================================================================
# Genera DOCUMENTACION_VERSIONES_DDMRP.html: una página con 4 pestañas, una por versión del DDMRP
#   1. master_llantas.py            DDMRP LLANTAS (normal)          -> core.ddmrp_llantas
#   2. llantas_mes.py               DDMRP LLANTAS MENSUALIZADO      -> core.ddmrp_llantas_mes
#   3. ddmrp_consolidado.py         DDMRP LLANTAS CONSOLIDADO       -> core.ddmrp_llantas_consolidado
#   4. consolidado_v1/              DDMRP CONSOLIDADO v1 (ventana, solo lectura)
#
# Las fórmulas, su explicación y su SQL se leen DEL CÓDIGO (pasos, comentarios y consultas), así la
# documentación siempre dice lo mismo que los scripts. Si se cambia una fórmula, se vuelve a correr:
#     C:\Users\plituma\Documents\Scripts\.venv\Scripts\python.exe documentacion\generar_documentacion_versiones.py
# Solo importa los scripts (no se conecta a la base ni ejecuta nada).
# =============================================================================
import datetime as dt
import html
import re
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
for carpeta in (RAIZ, RAIZ / "conection", RAIZ / "tablas_resumen", RAIZ / "consolidado_v1"):
    sys.path.insert(0, str(carpeta))

import ddmrp_consolidado as consolidado         # noqa: E402
import ddmrp_consolidado_v1 as v1               # noqa: E402
import ddmrp_v1_legible as legible              # noqa: E402
import ddmrp_v1_motor as motor                  # noqa: E402
import llantas_mes                               # noqa: E402
import master_llantas                            # noqa: E402

SALIDA = Path(__file__).resolve().parent / "DOCUMENTACION_VERSIONES_DDMRP.html"
e = html.escape


# =============================================================================
# Lectura del código
# =============================================================================
def comentario(fuente, variable, etiqueta=""):
    """Comentario que explica la variable: las líneas # justo encima, o el bloque # ---- más cercano
    (si entre el bloque y la variable no hay otra fórmula SQL_, o si el bloque nombra la etiqueta [n])."""
    lineas = fuente.splitlines()
    i = next((k for k, l in enumerate(lineas) if re.match(rf"{variable}\s*=", l)), None)
    if i is None:
        return ""
    j = i - 1
    while j >= 0 and lineas[j].startswith("#"):
        j -= 1
    bloque = lineas[j + 1:i]
    if not [l for l in bloque if not re.match(r"#\s*-{5,}", l)]:
        fin = next((k for k in range(i - 1, -1, -1) if re.match(r"#\s*-{5,}", lineas[k])), None)
        if fin is None:
            return ""
        ini = next((k for k in range(fin - 1, -1, -1) if re.match(r"#\s*-{5,}", lineas[k])), None)
        if ini is None:
            return ""
        bloque = lineas[ini + 1:fin]
        entre = "\n".join(lineas[fin + 1:i])
        tag = re.match(r"(\[\w+\])", etiqueta.strip())
        if re.search(r"^SQL_\w+\s*=", entre, re.M) and not (tag and tag.group(1) in "\n".join(bloque)):
            return ""
    texto = [re.sub(r"^#\s?", "", l) for l in bloque if not re.match(r"#\s*-{5,}", l)]
    return "\n".join(texto).strip("\n")


def pasos(modulo, extra=None):
    """[(etiqueta, explicación, sql)] en el orden de PASOS, con el comentario de cada fórmula."""
    fuente = Path(modulo.__file__).read_text(encoding="utf-8")
    bloque = fuente[fuente.index("\nPASOS = ["):]
    bloque = bloque[:bloque.index("\n]\n")]
    salida = []
    for m in re.finditer(r'\*(PASOS_\w+)|\("([^"]+)",\s*(SQL_\w+)', bloque):
        if m.group(1):
            explic = comentario(fuente, m.group(1))
            for nombre, sql, *_ in getattr(modulo, m.group(1)):
                salida.append((nombre, explic, sql))
        else:
            nombre, var = m.group(2), m.group(3)
            salida.append((nombre, comentario(fuente, var, nombre), getattr(modulo, var)))
    assert len(salida) == len(modulo.PASOS), f"{modulo.__name__}: {len(salida)} pasos leídos de {len(modulo.PASOS)}"
    for k, (nombre, explic, sql) in enumerate(salida):
        if extra and nombre.strip() in extra:
            salida[k] = (nombre, (extra[nombre.strip()] + ("\n\n" + explic if explic else "")).strip(), sql)
    return salida


def columnas_select(sql, tablas, calculos=None):
    """Columnas del SELECT base: [(columna, de dónde sale)]."""
    cuerpo = sql[re.search(r"(?m)^SELECT\b", sql).end():]       # el SELECT principal (no el de un WITH)
    cuerpo = cuerpo[:re.search(r"\nFROM core\.dim_item b", cuerpo).start()]
    marcas = {}
    for linea in cuerpo.splitlines():
        m = re.search(r'AS\s+"([^"]+)"\s*,?\s*--\s*(.*)$', linea)
        if m:
            marcas[m.group(1)] = m.group(2).strip()
    cuerpo = re.sub(r"--[^\n]*", "", cuerpo)
    partes, nivel, actual = [], 0, ""
    for c in cuerpo:
        nivel += {"(": 1, ")": -1}.get(c, 0)
        if c == "," and nivel == 0:
            partes.append(actual)
            actual = ""
        else:
            actual += c
    partes.append(actual)
    salida = []
    for p in partes:
        m = re.search(r'(.*)\s+AS\s+"([^"]+)"\s*$', p.strip(), re.S | re.I)
        if not m:
            continue
        expr, col = " ".join(m.group(1).split()), m.group(2)
        if re.match(r"^(0|NULL)::", expr) or re.match(r"^'NO'::text$", expr):
            if calculos and col in calculos:                 # pasos que llenan la columna
                origen = "se calcula en el paso " + " · ".join(
                    re.match(r"(\[\w+\]|.+)", t).group(1) for t in calculos[col][0])
            else:
                origen = f"se calcula con la fórmula {marcas.get(col, '')}".strip()
        else:
            usados = sorted({tablas[a] for a in re.findall(r"\b([a-z]{1,2})\.", expr) if a in tablas})
            origen = f"<code>{e(expr)}</code>" + (f" <span class='muted'>· {', '.join(usados)}</span>" if usados else "")
            salida.append((col, origen, True))
            continue
        salida.append((col, e(origen), False))
    return salida


TABLAS_MASTER = {"b": "core.dim_item", "a": "core.vw_ddmrp_ventas", "c": "core.ddmrp_inventario",
                 "d": "core.ddmrp_bodegas", "e": "core.vw_ddmrp_trans_ped", "f": "core.ddmrp_abc"}
TABLAS_V1 = {"b": "core.dim_item", "p": "core.ddmrp_proveedor_item", "t": "core.ddmrp_medidas_top",
             "f": "core.ddmrp_abc", "v": "core.vw_ddmrp_ventas", "i": "core.ddmrp_inventario",
             "s": "core.ddmrp_bodegas", "e": "core.vw_ddmrp_trans_ped", "vp": "core.ddmrp_ventas_picos",
             "dl": "DLT del proveedor", "ik": "DLT de IKONIX por marca"}

# Explicación en palabras para los pasos que en el código solo tienen la fórmula de Excel
EXTRA_MASTER = {
    "NFP JP": "NFP JP = REDONDEA.PAR(STOCK TOTAL − ADU × DLT ÷ 3)\n"
              "Flujo neto de JP: al stock total le resta solo un tercio de la demanda del lead time.",
    "PROD SIN VENTAS SIN STOCK": "'REVISAR' si TAMAÑO PEDIDO = 0 y STOCK TOTAL = 0; si no '0'.\n"
                                 "Marca los ítems que no piden y no tienen nada (candidatos a inactivar).",
    "PROD CON STOCK SIN VENTAS": "'LIQUIDAR' si TAMAÑO PEDIDO = 0 y STOCK PROYECTADO DLT ≠ 0; si no '0'.\n"
                                 "Marca los ítems que no piden pero tienen stock proyectado.",
    "VALIDADOR": "VALIDADOR = TAMAÑO PEDIDO (0 si no hay pedido). Lo usa PEDIDO SUGERIDO JP.",
    "PEDIDO SUGERIDO JP": "En este orden:\n"
                          "  VALIDADOR > 0 y NFP JP ≤ 0           → REDONDEA.PAR(TAMAÑO BUFFER (TOG))\n"
                          "  TOG > 0 y NFP JP < TOG                → REDONDEA.PAR(TOG − NFP JP)\n"
                          "  cualquier otro caso                   → '0'   (antes decía 'REVISAR')\n"
                          "Usa el TOG desde el 09/11/2026 (antes usaba TAMAÑO PEDIDO). Columna de texto.",
    "OBSERVACIONES": "'INACTIVAR' si PROD SIN VENTAS SIN STOCK = 'REVISAR'\n"
                     "'LIQUIDAR'  si PROD CON STOCK SIN VENTAS = 'LIQUIDAR'\n"
                     "'-'         en los demás casos. Es el último paso.",
}


# =============================================================================
# HTML
# =============================================================================
def pre(texto, clase="expl"):
    return f'<pre class="{clase}">{e(texto)}</pre>' if texto else ""


def resaltar_formula(texto):
    t = e(texto)
    t = re.sub(r"\[([^\]]+)\]", r'<span class="c">[\1]</span>', t)
    t = re.sub(r"([A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑ.]*)(?=\()", r'<span class="f">\1</span>', t)
    return f'<pre class="formula">{t}</pre>'


def tarjetas_pasos(lista):
    """Una tarjeta por paso: número, nombre, explicación y el SQL en un desplegable."""
    salida = []
    for k, (nombre, explic, sql) in enumerate(lista, start=1):
        m = re.match(r"\s*(\[[^\]]+\])\s*(.*)", nombre)
        tag, titulo = (m.group(1), m.group(2)) if m else ("", nombre)
        salida.append(f'''
      <div class="paso" data-buscar="{e((nombre + ' ' + explic).upper())}">
        <div class="paso-cab"><span class="orden">{k}</span><span class="tag">{e(tag)}</span><span class="tit">{e(titulo)}</span></div>
        {pre(explic) or '<p class="muted">Sin comentario en el código.</p>'}
        <details><summary>Ver el SQL que se ejecuta</summary>{pre(sql.strip(), "sql")}</details>
      </div>''')
    return "\n".join(salida)


def tabla(cabeceras, filas, clase=""):
    cab = "".join(f"<th>{c}</th>" for c in cabeceras)
    cuerpo = "".join("<tr>" + "".join(f"<td>{c}</td>" for c in fila) + "</tr>" for fila in filas)
    return f'<div class="tabla {clase}"><table><tr>{cab}</tr>{cuerpo}</table></div>'


def tabla_base(cols):
    filas = [(f"<b>{e(c)}</b>", o) for c, o, _ in cols]
    return tabla(["Columna", "De dónde sale"], filas)


def seccion(titulo, contenido, sub=""):
    sub = f'<p class="lead">{sub}</p>' if sub else ""
    return f'<section><h3>{titulo}</h3>{sub}{contenido}</section>'


def ficha(datos):
    return '<div class="fichas">' + "".join(
        f'<div class="ficha"><div class="k">{k}</div><div class="v">{v}</div></div>' for k, v in datos) + "</div>"


def lista(items):
    return "<ul>" + "".join(f"<li>{i}</li>" for i in items) + "</ul>"


def buscador():
    return '<input class="buscar" type="search" placeholder="Buscar una columna o fórmula en esta pestaña…">'


TABLAS_RESUMEN = tabla(["#", "Script → tabla", "Qué da"], [
    ("1", "<code>ddmrp_bodega.py</code> → <code>core.ddmrp_bodegas</code>", "Stock actual en las bodegas de venta (SAP HANA), con la homologación del stock"),
    ("2", "<code>ddmrp_inventario.py</code> → <code>core.ddmrp_inventario</code>", "Días del año y de 90 días con 4 o más unidades en alguna bodega de venta (<code>inv_stock &gt; 3</code>)"),
    ("3", "<code>ddmrp_ventas_picos.py</code> → <code>core.ddmrp_ventas_picos</code>", "Venta por día, picos (Z modificado), ADU con y sin picos, CV"),
    ("4", "<code>ddmrp_proveedores_dlt.py</code> → <code>core.ddmrp_proveedores_dlt</code>", "DLT MAX (con backorder) y DLT MIN de cada proveedor"),
    ("5", "<code>ddmrp_proveedor_item.py</code> → <code>core.ddmrp_proveedor_item</code>", "Proveedor 1 y 2 de cada ítem"),
    ("6", "<code>ddmrp_medidas_top.py</code> → <code>core.ddmrp_medidas_top</code>", "TOP SI / NO"),
    ("7", "<code>ddmrp_abc.py</code> → <code>core.ddmrp_abc</code>", "Clasificación pareto A / B / C / D"),
])


# =============================================================================
# Pestaña 1: master_llantas.py
# =============================================================================
def pestana_master():
    m = master_llantas
    lista_pasos = pasos(m, EXTRA_MASTER)
    fuente = Path(m.__file__).read_text(encoding="utf-8")
    marcas = dict(re.findall(r"\('([^']+)',\s*'[^']*'\),\s*#\s*(.*)", fuente))
    calc = [(c, e(f"se agrega a la tabla y se calcula con la fórmula {marcas.get(c, '')}"), False)
            for c, _ in m.COLUMNAS_CALCULADAS]
    return f'''
  {ficha([("Script", "<code>master_llantas.py</code>"), ("Tabla", "<code>core.ddmrp_llantas</code>"),
          ("Excel", "<code>export_excel_llantas.py</code><br><span class='muted'>Manual Formato de Reporte de DDMRP</span>"),
          ("Se corre", "<code>DDMRP.bat</code> opción 1 (o 4)"), ("Fórmulas", f"{len(lista_pasos)} pasos")])}
  {seccion("En pocas palabras", lista([
      "Es la <b>primera versión</b>: el DDMRP clásico, una fila por ítem de llanta (LLANTAS o LLANTAS MOTO) activa y de compra.",
      "La demanda es el <b>ADU con picos</b> de <code>ddmrp_ventas_picos</code>: ventas del año ÷ días con inventario.",
      "Buffer: <b>zona roja</b> = ADU × DLT × LTF (+ seguridad × VF) · <b>amarilla</b> = ADU × DLT · <b>verde</b> = MAX(ADU × 30 ; roja base). TOG = roja + amarilla + verde.",
      "<b>Flujo neto</b> = STOCK TOTAL − ADU × DLT. <b>TAMAÑO PEDIDO</b> = TOG − flujo neto; <b>NUEVO TAMAÑO PEDIDO</b> lo sube al par (0 si hay más de 4 meses de inventario).",
      "Columnas de JP: <b>NFP JP</b> (resta solo un tercio de la demanda del DLT) y <b>PEDIDO SUGERIDO JP</b> (con el TOG desde el 09/11/2026).",
      "Cada fórmula guarda el resultado con 2 decimales.",
  ]))}
  {seccion("Fórmulas principales", tabla(["Columna", "Fórmula"], [
      ("ADU", "ADU_CON_PICOS de ddmrp_ventas_picos"), ("ZONA ROJA BASE", "ADU × DLT × LTF"),
      ("ZONA ROJA SEGURIDAD", "ZONA ROJA BASE × VF"), ("ZONA ROJA (TOR)", "BASE + SEGURIDAD"),
      ("ZONA AMARILLA", "ADU × DLT"), ("LIMITE ZONA AMARILLA (TOY)", "TOR + AMARILLA"),
      ("ZONA VERDE", "MAX(ADU × 30 ; ZONA ROJA BASE)"), ("TAMAÑO BUFFER (TOG)", "TOY + VERDE"),
      ("FLUJO NETO (NFP)", "STOCK TOTAL − ADU × DLT"), ("TAMAÑO PEDIDO", "TOG − NFP si NFP ≤ TOG, si no 0"),
      ("NUEVO TAMAÑO PEDIDO", "0 si MES INV TOTAL &gt; 4; si no TAMAÑO PEDIDO al par de arriba"),
      ("PEDIDO SUGERIDO JP", "REDONDEA.PAR(TOG − NFP JP) (ver paso)"),
  ]), "El detalle exacto de cada una está abajo, en el orden en que se calculan.")}
  {seccion("Datos de entrada", TABLAS_RESUMEN + tabla_base(columnas_select(m.SQL_DDMRP, TABLAS_MASTER, como_se_calcula(m, EXTRA_MASTER)[0]) + calc),
           "Antes de calcular corren las 7 tablas resumen. Luego se carga la tabla base (una fila por ítem) con estas columnas:")}
  {seccion("Todas las fórmulas, en el orden en que se calculan", buscador() + tarjetas_pasos(lista_pasos),
           "Lista <code>PASOS</code> de <code>master_llantas.py</code>. Cada paso usa lo que calcularon los anteriores. En el código cada fórmula tiene su número: busca <code>[n]</code>. [H1]/[H2]/[H3] son las homologaciones.")}
'''


# =============================================================================
# Pestaña 2: llantas_mes.py
# =============================================================================
def pestana_mes():
    m = llantas_mes
    lista_pasos = pasos(m)
    return f'''
  {ficha([("Script", "<code>llantas_mes.py</code>"), ("Tabla", "<code>core.ddmrp_llantas_mes</code>"),
          ("Excel", "<code>export_excel_llantas_mes.py</code><br><span class='muted'>DDMRP_GRUPOVI_LLANTAS_V16</span>"),
          ("Se corre", "<code>DDMRP.bat</code> opción 2 (o 4)"), ("Fórmulas", f"{len(lista_pasos)} pasos")])}
  {seccion("En pocas palabras", lista([
      "Es la <b>segunda versión</b>: replica las fórmulas del Excel <em>DDMRP_GRUPOVI_LLANTAS_V16</em> (hoja Sheet1). Usa las mismas tablas resumen, el mismo filtro de ítems y las mismas homologaciones que la versión 1.",
      "Calcula <b>dos ADU</b>: <b>ADU BASE</b> = UN (#) - AÑO ÷ DIAS INV 1 AÑO y <b>ADU 90 DÍAS</b> = DEMANDA MES 90D ÷ 30. Todas las fórmulas usan el <b>ADU mayor</b> = MAX(ADU BASE ; ADU 90 DÍAS).",
      "Buffer con el ADU mayor; la <b>zona verde</b> es ADU mayor × 30 (ya no se compara con la roja).",
      f"<b>Flujo neto</b> = STOCK TOTAL (no resta la demanda del lead time); el <b>FLUJO NETO AJUSTADO</b> sí la resta.",
      f"Todo se mide en <b>meses</b>: meses en stock, en tránsito, en pedidos… <b>MESES EN PISO X CATEGORIA</b> = {m.MESES_PISO_AB} (pareto A o B) o {m.MESES_PISO_OTROS} (resto), más el DLT en meses.",
      "Tres pedidos: <b>PEDIDO ESTANDAR DDMRP</b>, <b>PEDIDO AJUSTADO DDMRP</b> y <b>PEDIDO SUGERIDO AJUSTADO A PISO</b> (a lo más 3 o 2 meses de piso, al par).",
      "Calcula sin redondear, como Excel, y redondea a 2 decimales al final (paso [33]).",
  ]))}
  {seccion("Fórmulas principales", tabla(["Columna", "Fórmula"], [
      ("ADU BASE", "UN (#) - AÑO ÷ DIAS INV 1 AÑO"), ("ADU 90 DÍAS", "DEMANDA MES 90D ÷ 30"),
      ("ADU mayor", "MAX(ADU BASE ; ADU 90 DÍAS)  (no es columna: lo usan las fórmulas)"),
      ("ZONA ROJA BASE", "ADU mayor × DLT × LTF"), ("ZONA ROJA SEGURIDAD", "BASE × VF"),
      ("ZONA AMARILLA", "ADU mayor × DLT"), ("ZONA VERDE", "ADU mayor × 30"),
      ("TAMAÑO BUFFER (TOG)", "TOR + AMARILLA + VERDE"), ("FLUJO NETO (NFP)", "STOCK TOTAL"),
      ("PEDIDO ESTANDAR DDMRP", "MAX(TOG − NFP ; 0)"),
      ("FLUJO NETO (NFP) AJUSTADO", "MAX(STOCK TOTAL − ADU mayor × DLT ; 0)"),
      ("PEDIDO AJUSTADO DDMRP", "TOG − NFP AJUSTADO; si da negativo, TOR + VERDE ÷ 2"),
      ("MESES X PEDIR TOTAL", "MAX(MESES EN PISO + DLT − MES DE STOCK PROYECTADO ; 0)"),
      ("PEDIDO SUGERIDO AJUSTADO A PISO", "REDONDEA.PAR(MIN(MESES X PEDIR TOTAL ; MESES EN PISO) × 30 × ADU mayor)"),
  ]))}
  {seccion("Datos de entrada", TABLAS_RESUMEN + tabla_base(columnas_select(m.SQL_DDMRP, TABLAS_MASTER, como_se_calcula(m)[0])),
           "Las mismas 7 tablas resumen. La tabla base ya trae todas las columnas en el orden del Excel; las que van en 0 se llenan con las fórmulas:")}
  {seccion("Todas las fórmulas, en el orden en que se calculan", buscador() + tarjetas_pasos(lista_pasos),
           "Lista <code>PASOS</code> de <code>llantas_mes.py</code>. Los números [n] son los mismos de la versión 1 cuando la columna existe allá; [M1]–[M5] son las fórmulas propias del mensualizado. Cada comentario trae la fórmula del Excel V16.")}
'''


# =============================================================================
# Pestaña 3: ddmrp_consolidado.py
# =============================================================================
def como_se_calcula(modulo, extra=None):
    """columna -> (pasos que la calculan, explicación del último) según el SQL de cada paso;
    las columnas que no calcula ningún paso -> de dónde salen en la tabla base."""
    salida = {}
    for nombre, explic, sql in pasos(modulo, extra):
        cuerpo = sql.split(" FROM ", 1)[0] if "SET" in sql else ""
        for col in re.findall(r'(?:SET|,)\s*"([^"]+)"\s*=', cuerpo):
            tags, anterior = salida.get(col, ([], ""))
            solo_redondeo = nombre.strip().startswith("[33]")       # el redondeo final no es la fórmula
            salida[col] = (tags + [nombre.strip()], anterior if solo_redondeo and anterior else explic)
    base = {c: o for c, o, es_dato in columnas_select(modulo.SQL_DDMRP, TABLAS_MASTER) if es_dato}
    return salida, base


def celda_calculo(col, calculos, base):
    if col in calculos:
        tags, explic = calculos[col]
        primera = explic.splitlines()[0] if explic else ""
        return (f"<details><summary>{e(' · '.join(tags))}: {e(primera)}</summary>{pre(explic)}</details>"
                if explic else e(" · ".join(tags)))
    if col in base:
        return "dato de origen: " + base[col]
    return ""


def pestana_consolidado():
    filas, n_mes, n_master, n_propia = [], 0, 0, 0
    calc_mes, base_mes = como_se_calcula(llantas_mes)
    calc_nor, base_nor = como_se_calcula(master_llantas, EXTRA_MASTER)
    for nombre, expr in consolidado.COLUMNAS:
        mm = re.match(r'^m\."([^"]+)"$', expr)
        ml = re.match(r'^(ROUND\()?l\."([^"]+)"', expr)
        if mm:
            n_mes += 1
            origen, col = "<span class='b mes'>Mensualizado</span>", mm.group(1)
            calculo = celda_calculo(col, calc_mes, base_mes)
        elif ml:
            n_master += 1
            origen, col = "<span class='b nor'>Normal</span>", ml.group(2)
            calculo = celda_calculo(col, calc_nor, base_nor)
            if ml.group(1):
                calculo += " <span class='muted'>(se guarda redondeada a 2 decimales)</span>"
        else:
            n_propia += 1
            origen, col = "<span class='b pro'>Propia</span>", "—"
            calculo = "número del VALIDADOR del mensualizado → 'PEDIR BAJO CALCULO'; los textos quedan igual (ver arriba)"
        filas.append((f"<b>{e(nombre)}</b>", origen,
                      f"<code>{e(col)}</code>" + (" <span class='muted'>(cambia de nombre)</span>" if col not in ("—", nombre) else ""),
                      calculo))
    validador = next(x for n, x in consolidado.COLUMNAS if n == "VALIDADOR")
    return f'''
  {ficha([("Script", "<code>ddmrp_consolidado.py</code>"), ("Tabla", "<code>core.ddmrp_llantas_consolidado</code>"),
          ("Excel", "<code>export_excel_consolidado.py</code><br><span class='muted'>REORDENADO_UNIFICADO.xlsx</span>"),
          ("Se corre", "<code>DDMRP.bat</code> opción 3 (o 4)"),
          ("Columnas", f"{len(consolidado.COLUMNAS)}: {n_mes} del mensualizado · {n_master} del normal · {n_propia} propia")])}
  {seccion("En pocas palabras", lista([
      "Es la <b>tercera versión</b>: une la versión 1 (normal) y la 2 (mensualizado) en una sola tabla, con las columnas y el orden del Excel <em>REORDENADO_UNIFICADO.xlsx</em>.",
      "<b>No tiene fórmulas propias</b> (salvo el texto del VALIDADOR): usa las de <code>master_llantas.py</code> y <code>llantas_mes.py</code>. Si se cambia una fórmula allá, el consolidado la toma sola.",
      "Las columnas que existen en los dos modelos con valores distintos (zonas, TOG / flujo neto internos del normal, STOCK PROYECTADO DLT del normal) solo van si el Excel unificado las usa.",
      "No toca <code>core.ddmrp_llantas</code> ni <code>core.ddmrp_llantas_mes</code>: calcula los dos modelos de nuevo, en tablas temporales.",
  ]))}
  {seccion("Cómo se arma, paso a paso", '<ol class="pasos-n">' + "".join(f"<li>{x}</li>" for x in [
      "Corre <b>una sola vez</b> las 7 tablas resumen (las mismas de las versiones 1 y 2). Si una falla, se detiene y no toca la tabla.",
      f"Crea la tabla temporal <code>{consolidado.TMP_MASTER}</code> con la tabla base de <code>master_llantas.py</code> y ejecuta <b>todos sus pasos</b> ({len(master_llantas.PASOS)}), exactamente como en la pestaña 1.",
      f"Crea la tabla temporal <code>{consolidado.TMP_MES}</code> con la tabla base de <code>llantas_mes.py</code> y ejecuta <b>todos sus pasos</b> ({len(llantas_mes.PASOS)}), exactamente como en la pestaña 2.",
      "Revisa que los dos modelos tengan <b>los mismos ítems</b> (empresa + código). Si no cuadran, se detiene con error.",
      "Borra y vuelve a crear <code>core.ddmrp_llantas_consolidado</code> uniendo las dos tablas temporales por empresa + código y tomando cada columna del modelo que dice la lista <code>COLUMNAS</code> (abajo). Se crea de nuevo cada vez para que el orden de columnas sea siempre el de la lista.",
      "Todo va en una transacción: si algo falla, la tabla queda como estaba.",
  ]) + "</ol>")}
  {seccion("La única fórmula propia: VALIDADOR", pre(" ".join(validador.split()), "sql") +
           "<p>Donde el mensualizado pone un número (días de stock proyectado), el consolidado escribe <b>'PEDIR BAJO CALCULO'</b>. Los textos del mensualizado (<em>PEDIR MESES X CATEGORIA</em>, <em>INFINITO REVISAR FALTA DE VENTAS</em>, <em>REVISAR PARA INACTIVAR</em>) quedan igual.</p>")}
  {seccion("De dónde sale cada columna", buscador() + tabla(["Columna del consolidado", "Modelo", "Columna original", "Cómo se calcula (clic para ver la explicación completa)"], filas, "filtrable"),
           "Lista <code>COLUMNAS</code> de <code>ddmrp_consolidado.py</code>, en orden. <b>Mensualizado</b> = fórmula de la pestaña 2 · <b>Normal</b> = fórmula de la pestaña 1. Cada fila trae la fórmula del paso que la calcula en su modelo (clic para ver la explicación completa); el SQL está en la pestaña de ese modelo.")}
'''


# =============================================================================
# Pestaña 4: consolidado_v1
# =============================================================================
def pestana_v1():
    g = v1.cargar_grupo("llantas")                     # la pestaña LLANTAS (los demás grupos tienen su carpeta)
    lista_pasos = motor.leer_formulas(g.ARCHIVO_FORMULAS)
    n_formulas = sum(len(p["formulas"]) for p in lista_pasos)
    bloques = []
    k = 0
    for p in lista_pasos:
        tarjetas = []
        for f in p["formulas"]:
            k += 1
            formula = legible.a_formula(f["sql"])
            aux = ' <span class="b aux">auxiliar</span>' if f["columna"].startswith("_") else ""
            tarjetas.append(f'''
      <div class="paso" data-buscar="{e((f['columna'] + ' ' + f['descripcion'] + ' ' + (formula or '') + ' ' + f['sql']).upper())}">
        <div class="paso-cab"><span class="orden">{k}</span><span class="tit">{e(f["columna"])}</span>{aux}<span class="linea">grupos\\llantas\\formulas.sql · línea {f["linea"]}</span></div>
        {f'<p>{e(f["descripcion"])}</p>' if f["descripcion"] else ''}
        {resaltar_formula(formula) if formula else ''}
        <details><summary>Ver cómo está escrita en el .sql</summary>{pre(f["sql"] + chr(10) + '    AS "' + f["columna"] + '"', "sql")}</details>
      </div>''')
        desc = f'<p class="muted">{e(p["descripcion"])}</p>' if p.get("descripcion") else ""
        bloques.append(f'<div class="grupo-paso"><h4>Paso {e(p["titulo"])}</h4>{desc}{"".join(tarjetas)}</div>')

    filtros = tabla(["Filtro", "Condición en el código", "Descripción"],
                    [(e(f["tarjeta"]), f"<code>{e(f['sql'])}</code>", e(f["descripcion"])) for f in g.FILTROS_DDMRP])
    aviso = ""
    grupos = next((f for f in g.FILTROS_DDMRP if f["tarjeta"] == "GRUPOS"), None)
    if grupos and "LLANTAS" not in grupos["sql"]:
        aviso = (f'<div class="nota warn">Hoy el filtro de grupos en el código es <code>{e(grupos["sql"])}</code> '
                 f'(la tarjeta dice "{e(grupos["valor"])}"). Se cambió el 16/11/2026 para correr otro grupo.</div>')
    validacion = tabla(["Columna", "Fórmula de Excel (con el nombre de la columna)"],
                       [(f"<b>{e(c)}</b>", f"<code>{e(f)}</code>") for c, f in g.FORMULAS_EXCEL_VALIDACION.items()])
    vacios = ", ".join(f"<b>{e(c)}</b> → '{e(t)}'" for c, t in g.VACIO_COMO.items())
    return f'''
  {ficha([("Script", "<code>consolidado_v1\\ddmrp_consolidado_v1.py</code>"), ("Tabla", "ninguna (los cálculos son de solo lectura)"),
          ("Excel", "botón <b>Exportar a Excel</b><br><span class='muted'>Reporte de Pedidos Consolidado (final, revisado 12-11-2026)</span>"),
          ("Se corre", "<code>python consolidado_v1\\ddmrp_consolidado_v1.py</code>"),
          ("Fórmulas", f"{n_formulas} en {len(lista_pasos)} pasos")])}
  {seccion("En pocas palabras", lista([
      f"Es la <b>cuarta versión</b>: hace todos los cálculos del Excel <em>Reporte de Pedidos Consolidado (final, revisado 12-11-2026)</em> ({len(g.COLUMNAS_REPORTE)} columnas) y los muestra en una <b>ventana</b> con filtros, colores y grupos como el Excel.",
      "Es de <b>solo lectura</b>: lee las tablas resumen tal como están en el DWH (conviene correr antes el .bat, opción 4) y hace todo en <b>una sola consulta</b>. No crea ni cambia tablas.",
      "Tiene una <b>pestaña por grupo de producto</b> (LLANTAS, LUBRICANTES, HERRAMIENTAS, …). Cada grupo es una carpeta <code>consolidado_v1\\grupos\\&lt;grupo&gt;</code> con su <code>grupo.py</code> (ítems, columnas, colores, indicadores), su <code>consulta_principal.sql</code> (datos de origen) y su <code>formulas.sql</code>: un grupo puede tener columnas y fórmulas distintas sin duplicar los .py. Esta pestaña documenta <b>LLANTAS</b>.",
      "Las fórmulas están en <code>formulas.sql</code> del grupo, una por columna, en SQL fácil de leer y cambiar. La ventana las muestra como fórmulas de Excel (pestaña Cálculos).",
      "Botones: <b>⟳ Actualizar todo</b> corre las 7 tablas resumen (las mismas y en el mismo orden que <code>master_llantas.py</code>) y luego recalcula; <b>Solo recalcular</b> vuelve a leer los datos y las fórmulas sin tocar las tablas resumen; <b>⏱ Tiempos DLT</b> (arriba a la derecha) abre la tabla <code>core.ddmrp_proveedores_dlt</code> para agregar, quitar o cambiar los tiempos de cada proveedor y, al guardar, recalcula DLT MAX / MIN y las pestañas.",
      "Calcula con <b>todos los decimales</b> (solo redondea donde la fórmula lo dice).",
      "<b>MAX ADU</b> = MAX(ADU BASE ; ADU 90 DÍAS). Como en el Excel, la <b>zona roja y la amarilla usan el ADU BASE</b> y la <b>zona verde el ADU 90 DÍAS</b>.",
      "<b>Flujo neto</b> = STOCK TOTAL. Pedidos: <b>ESTANDAR</b>, <b>AJUSTADO</b> y <b>AJUSTADO JP</b> (al par), cada uno con su tope de 3 meses (MAX ADU × 90), y <b>PEDIDO SUGERIDO AJUSTADO A PISO</b> = REDONDEA.PAR(MESES X PEDIR PARA PISO × MAX ADU × 30).",
      f"Donde el Excel muestra \"E\" o #¡VALOR! la fórmula deja vacío, y la ventana lo muestra igual: {vacios}.",
  ]))}
  {seccion("Fórmulas principales", tabla(["Columna", "Fórmula"], [
      ("ADU BASE", "UN (#) - AÑO ÷ DIAS INV 1 AÑO"), ("ADU 90 DÍAS", "UN (#) - 90D ÷ DIAS INV 90D"),
      ("MAX ADU", "MAX(ADU BASE ; ADU 90 DÍAS)"), ("ZONA ROJA BASE", "DLT × ADU BASE × LTF"),
      ("ZONA ROJA (TOR)", "BASE + BASE × VF"), ("ZONA AMARILLA", "DLT × ADU BASE"),
      ("ZONA VERDE", "ADU 90 DÍAS × 30"), ("TAMAÑO BUFFER (TOG)", "VERDE + TOY"),
      ("FLUJO NETO (NFP)", "STOCK TOTAL"), ("PEDIDO ESTANDAR DDMRP", "REDONDEA.PAR(TOG − NFP) si NFP &lt; TOG"),
      ("FLUJO NETO (NFP) AJUSTADO", "MAX(NFP − DLT × MAX ADU ; 0)"),
      ("FLUJO NETO (NFP) AJUSTADO JP", "MAX(NFP − MAX ADU × DLT ÷ 3 ; 0)"),
      ("PEDIDO SUGERIDO AJUSTADO A PISO", "REDONDEA.PAR(MESES X PEDIR PARA PISO × MAX ADU × 30)"),
  ]))}
  {seccion("Datos de entrada", filtros + aviso + tabla_base(columnas_select(v1.sql_origen(g), TABLAS_V1)),
           "Filtros del DDMRP (el WHERE de <code>grupos\\llantas\\consulta_principal.sql</code>) y la consulta de datos de origen <code>grupos\\llantas\\consulta_principal.sql</code> (sin cálculos). Las columnas que empiezan con _ son auxiliares.")}
  {seccion("Todas las fórmulas, en el orden en que se calculan", buscador() + "".join(bloques),
           "De <code>grupos\\llantas\\formulas.sql</code>. Cada fórmula se muestra al estilo Excel (<span class='c'>[COLUMNA]</span> = valor de esa columna para el ítem; una celda vacía cuenta como 0). Debajo está cómo se escribe en el .sql, que es donde se cambia.")}
  {seccion("Excel de validación", validacion,
           "El botón <b>Excel de validación</b> arma el mismo Excel pero con estas 24 columnas como fórmulas de Excel (copiadas del Excel original) y la hoja VALIDACIÓN, que compara cada una con lo que calculó el programa. Prueba del 13/11/2026: 21 columnas iguales; las diferencias son de REDONDEA.PAR en Excel, que da 2 unidades más por su redondeo interno.")}
'''


# =============================================================================
# Página
# =============================================================================
ESTILO = """
:root { --bg:#f5f6f8; --sup:#fff; --sup2:#f0f2f5; --txt:#1b1f24; --mut:#5d6673; --borde:#e1e5ea;
  --acento:#2457c5; --acento-s:#e9effc; --code:#f2f4f7; --v1:#2457c5; --v2:#1f7a5a; --v3:#a3620a; --v4:#6b4fbb;
  --warn:#9a5b00; --warn-s:#fff3df; --c:#1f3864; --c-s:#e8f0fe; --f:#8e24aa; }
@media (prefers-color-scheme: dark) { :root:not([data-theme="light"]) {
  --bg:#121418; --sup:#1a1d23; --sup2:#22262d; --txt:#e8eaed; --mut:#9aa3ae; --borde:#2d323a; --acento:#7aa2ff;
  --acento-s:#1e2a44; --code:#22262d; --v1:#7aa2ff; --v2:#4fc39a; --v3:#e0a04a; --v4:#a98bf0; --warn:#f0b45a;
  --warn-s:#2e2616; --c:#c7d7ff; --c-s:#22304d; --f:#d58bf0; } }
:root[data-theme="dark"] { --bg:#121418; --sup:#1a1d23; --sup2:#22262d; --txt:#e8eaed; --mut:#9aa3ae; --borde:#2d323a;
  --acento:#7aa2ff; --acento-s:#1e2a44; --code:#22262d; --v1:#7aa2ff; --v2:#4fc39a; --v3:#e0a04a; --v4:#a98bf0;
  --warn:#f0b45a; --warn-s:#2e2616; --c:#c7d7ff; --c-s:#22304d; --f:#d58bf0; }
* { box-sizing: border-box; }
body { margin:0; background:var(--bg); color:var(--txt); font:15px/1.55 "Segoe UI", system-ui, -apple-system, Roboto, Arial, sans-serif; }
code, pre { font-family: ui-monospace, "Cascadia Code", Consolas, monospace; font-size: 12.5px; }
code { background:var(--code); padding:1px 5px; border-radius:4px; }
.top { background:linear-gradient(135deg,#1f3864,#2457c5); color:#fff; padding:28px 32px 20px; }
.top h1 { margin:0 0 6px; font-size:26px; }
.top p { margin:0; opacity:.9; max-width:1000px; }
.top .tema { float:right; background:rgba(255,255,255,.15); color:#fff; border:0; border-radius:6px; padding:6px 12px; cursor:pointer; font:inherit; font-size:13px; }
main { max-width:1280px; margin:0 auto; padding:20px 24px 60px; }
.comparar { background:var(--sup); border:1px solid var(--borde); border-radius:10px; padding:16px 18px; margin-bottom:18px; }
.comparar h2 { margin:0 0 10px; font-size:17px; }
.tabs { display:flex; gap:6px; flex-wrap:wrap; position:sticky; top:0; z-index:5; background:var(--bg); padding:10px 0; border-bottom:1px solid var(--borde); }
.tab { border:1px solid var(--borde); background:var(--sup); color:var(--txt); border-radius:8px 8px 0 0; padding:10px 16px; cursor:pointer; font:inherit; text-align:left; border-bottom:3px solid transparent; }
.tab small { display:block; color:var(--mut); font-size:12px; }
.tab b { font-size:14.5px; }
.tab[aria-selected="true"] { border-bottom-color:var(--color); background:var(--sup); box-shadow:0 2px 6px rgba(0,0,0,.06); }
.tab .num { display:inline-grid; place-items:center; width:22px; height:22px; border-radius:6px; background:var(--color); color:#fff; font-size:12px; font-weight:700; margin-right:6px; }
.panel { display:none; padding-top:16px; }
.panel.activo { display:block; }
.panel > h2 { margin:6px 0 12px; font-size:22px; color:var(--color); }
section { background:var(--sup); border:1px solid var(--borde); border-radius:10px; padding:16px 20px; margin:0 0 16px; }
section h3 { margin:0 0 6px; font-size:17px; }
.lead { color:var(--mut); margin:0 0 12px; }
.muted { color:var(--mut); }
.fichas { display:grid; grid-template-columns:repeat(auto-fit,minmax(200px,1fr)); gap:10px; margin-bottom:16px; }
.ficha { background:var(--sup); border:1px solid var(--borde); border-left:4px solid var(--color); border-radius:8px; padding:10px 14px; }
.ficha .k { font-size:11.5px; text-transform:uppercase; letter-spacing:.06em; color:var(--mut); font-weight:600; }
.ficha .v { font-size:14px; margin-top:2px; }
.tabla { overflow-x:auto; margin:8px 0; }
table { border-collapse:collapse; width:100%; font-size:13.5px; }
th { text-align:left; background:var(--sup2); color:var(--mut); font-weight:600; font-size:12.5px; }
th, td { padding:7px 10px; border-bottom:1px solid var(--borde); vertical-align:top; }
.paso { border:1px solid var(--borde); border-left:4px solid var(--color); border-radius:8px; padding:10px 14px; margin:10px 0; background:var(--sup); }
.paso-cab { display:flex; align-items:center; gap:8px; flex-wrap:wrap; margin-bottom:6px; }
.orden { display:inline-grid; place-items:center; min-width:26px; height:26px; border-radius:7px; background:var(--color); color:#fff; font-size:12px; font-weight:700; padding:0 4px; }
.tag { font-family:ui-monospace, Consolas, monospace; font-size:12.5px; color:var(--color); font-weight:700; }
.tit { font-weight:700; font-size:15px; }
.linea { margin-left:auto; color:var(--mut); font-size:12px; }
pre { margin:6px 0; padding:10px 12px; border-radius:6px; white-space:pre-wrap; word-break:break-word; }
pre.expl { background:var(--acento-s); color:var(--txt); }
pre.sql { background:var(--code); color:var(--txt); font-size:12px; }
pre.formula { background:var(--sup2); border:1px solid var(--borde); font-size:13.5px; }
pre.formula .c { color:var(--c); background:var(--c-s); border-radius:3px; }
pre.formula .f { color:var(--f); font-weight:700; }
.c { color:var(--c); background:var(--c-s); border-radius:3px; padding:0 2px; }
details summary { cursor:pointer; color:var(--acento); font-size:13px; margin-top:4px; }
.grupo-paso h4 { margin:18px 0 2px; color:var(--color); font-size:15px; }
.b { display:inline-block; font-size:11px; font-weight:700; padding:2px 8px; border-radius:999px; }
.b.mes { background:#e5f4ee; color:#1f7a5a; } .b.nor { background:#e9effc; color:#2457c5; }
.b.pro { background:#fdf1e1; color:#a3620a; } .b.aux { background:var(--sup2); color:var(--mut); }
.nota { border-radius:8px; padding:10px 14px; margin:10px 0; }
.nota.warn { background:var(--warn-s); color:var(--warn); }
.buscar { width:100%; padding:9px 12px; border:1px solid var(--borde); border-radius:8px; background:var(--sup); color:var(--txt); font:inherit; margin:4px 0 6px; }
ol.pasos-n li { margin:4px 0; }
.filtrable td:nth-child(4) { min-width:420px; }
.filtrable td:nth-child(1) { min-width:170px; }
.filtrable pre.expl { font-size:12px; }
footer { text-align:center; color:var(--mut); font-size:12.5px; padding:20px; }
@media (max-width: 700px) { main { padding:12px 16px 40px; } .top { padding:20px 16px; } .tab { flex:1 1 45%; } .linea { margin-left:0; } }
@media print { .tabs, .buscar, .tema { display:none !important; } .panel { display:block !important; page-break-before:always; }
  details > *:not(summary) { display:block; } section, .paso { break-inside:avoid; }
  * { -webkit-print-color-adjust:exact; print-color-adjust:exact; } }
"""

SCRIPT = """
(function () {
  const tabs = document.querySelectorAll('.tab'), panels = document.querySelectorAll('.panel');
  function abrir(id) {
    tabs.forEach(t => t.setAttribute('aria-selected', t.dataset.id === id));
    panels.forEach(p => p.classList.toggle('activo', p.id === id));
    try { history.replaceState(null, '', '#' + id); } catch (e) {}
  }
  tabs.forEach(t => t.addEventListener('click', () => abrir(t.dataset.id)));
  const inicio = (location.hash || '').slice(1);
  abrir([...panels].some(p => p.id === inicio) ? inicio : panels[0].id);
  document.querySelectorAll('.buscar').forEach(inp => inp.addEventListener('input', () => {
    const q = inp.value.trim().toUpperCase(), panel = inp.closest('section');
    panel.querySelectorAll('.paso').forEach(p => p.style.display = !q || p.dataset.buscar.includes(q) ? '' : 'none');
    panel.querySelectorAll('.grupo-paso').forEach(g => g.style.display = [...g.querySelectorAll('.paso')].some(p => p.style.display !== 'none') ? '' : 'none');
    panel.querySelectorAll('.filtrable tr').forEach((tr, i) => { if (i) tr.style.display = !q || tr.textContent.toUpperCase().includes(q) ? '' : 'none'; });
  }));
  window.addEventListener('beforeprint', () => document.querySelectorAll('details').forEach(d => d.open = true));
  const btn = document.getElementById('tema');
  btn.addEventListener('click', () => {
    const r = document.documentElement, oscuro = r.dataset.theme ? r.dataset.theme === 'dark'
      : matchMedia('(prefers-color-scheme: dark)').matches;
    r.dataset.theme = oscuro ? 'light' : 'dark';
  });
})();
"""


def pagina():
    versiones = [
        ("v1", "1", "DDMRP LLANTAS", "master_llantas.py", "--v1", pestana_master()),
        ("v2", "2", "MENSUALIZADO", "llantas_mes.py", "--v2", pestana_mes()),
        ("v3", "3", "CONSOLIDADO", "ddmrp_consolidado.py", "--v3", pestana_consolidado()),
        ("v4", "4", "CONSOLIDADO v1", "ddmrp_consolidado_v1.py", "--v4", pestana_v1()),
    ]
    comparar = tabla(["", "1 · Normal", "2 · Mensualizado", "3 · Consolidado", "4 · Consolidado v1"], [
        ("<b>Script</b>", "<code>master_llantas.py</code>", "<code>llantas_mes.py</code>", "<code>ddmrp_consolidado.py</code>", "<code>consolidado_v1\\ddmrp_consolidado_v1.py</code>"),
        ("<b>Resultado</b>", "<code>core.ddmrp_llantas</code>", "<code>core.ddmrp_llantas_mes</code>", "<code>core.ddmrp_llantas_consolidado</code>", "ventana + Excel (no guarda tabla)"),
        ("<b>Excel modelo</b>", "Manual Formato de Reporte de DDMRP", "DDMRP_GRUPOVI_LLANTAS_V16", "REORDENADO_UNIFICADO.xlsx", "Reporte de Pedidos Consolidado (final, revisado 12-11-2026)"),
        ("<b>ADU</b>", "ADU con picos (ventas_picos)", "MAX(ADU BASE ; ADU 90 DÍAS)", "de 1 y 2", "ADU BASE, ADU 90 DÍAS y MAX ADU"),
        ("<b>Zona verde</b>", "MAX(ADU × 30 ; roja base)", "ADU mayor × 30", "de 2", "ADU 90 DÍAS × 30"),
        ("<b>Flujo neto</b>", "STOCK TOTAL − ADU × DLT", "STOCK TOTAL", "de 2", "STOCK TOTAL"),
        ("<b>Pedido</b>", "NUEVO TAMAÑO PEDIDO · PEDIDO SUGERIDO JP", "ESTANDAR · AJUSTADO · SUGERIDO A PISO", "de 1 y 2", "ESTANDAR · AJUSTADO · AJUSTADO JP · SUGERIDO A PISO"),
        ("<b>Decimales</b>", "2 en cada paso", "todos; 2 al final", "los de 1 y 2", "todos"),
        ("<b>Fórmulas en</b>", "lista PASOS del .py", "lista PASOS del .py", "usa las de 1 y 2", "formulas.sql de cada grupo"),
    ])
    botones = "".join(
        f'<button class="tab" data-id="{i}" style="--color:var({c})" aria-selected="false">'
        f'<span class="num">{n}</span><b>{e(t)}</b><small>{e(s)}</small></button>'
        for i, n, t, s, c, _ in versiones)
    paneles = "".join(
        f'<div class="panel" id="{i}" style="--color:var({c})"><h2>{n} · {e(t)}</h2>{contenido}</div>'
        for i, n, t, s, c, contenido in versiones)
    hoy = dt.date.today().strftime("%d/%m/%Y")
    return f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>DDMRP por versiones</title>
<style>{ESTILO}</style>
</head>
<body>
<header class="top">
  <button class="tema" id="tema" type="button">◐ Claro / oscuro</button>
  <h1>DDMRP de llantas · las 4 versiones</h1>
  <p>Cada pestaña es una versión, en el orden en que se fueron haciendo, con todo lo que lleva: de dónde salen los datos y cada fórmula en el orden en que se calcula, con su explicación y el SQL exacto. Generado del código el {hoy}.</p>
</header>
<main>
  <div class="comparar"><h2>Cómo cambian las versiones</h2>{comparar}</div>
  <nav class="tabs" role="tablist">{botones}</nav>
  {paneles}
</main>
<footer>DDMRP · Grupo Vii · generado con documentacion/generar_documentacion_versiones.py el {hoy}</footer>
<script>{SCRIPT}</script>
</body>
</html>
"""


if __name__ == "__main__":
    SALIDA.write_text(pagina(), encoding="utf-8")
    print(f"Listo: {SALIDA}")
