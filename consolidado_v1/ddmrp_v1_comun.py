# Constantes comunes a la ventana de escritorio (Qt) y a la versión web (sin dependencia de Qt).
TITULO_VENTANA = "DDMRP Consolidado v1"
NOMBRE_EXCEL      = "Reporte de Pedidos Consolidado v1 ({grupo}) ({empresas}) ({fecha}).xlsx"
NOMBRE_VALIDACION = "Validacion formulas Excel vs programa - DDMRP Consolidado v1 ({grupo}) ({fecha}).xlsx"

# Ayuda de la pestaña Cálculos: si la fórmula tiene <patrón>, se explica qué significa (como en Excel).
AYUDA_SQL = [
    (r"\bCASE\b", "<b>CASE WHEN</b> condición <b>THEN</b> a <b>ELSE</b> b <b>END</b> = <b>SI</b>(condición; a; b) de Excel. "
                  "Con varios WHEN se revisan en orden y se usa el primero que se cumple."),
    (r"\bCOALESCE\s*\(", "<b>COALESCE</b>(x, 0) = si x está vacío usa 0 (como una celda vacía que cuenta como 0, "
                         "o SI.ERROR(x; 0))."),
    (r"\bNULLIF\s*\(", "<b>NULLIF</b>(b, 0) = si b es 0 lo deja vacío. Se usa al dividir: a / NULLIF(b, 0) no da error "
                       "cuando b es 0 (da vacío, y con COALESCE queda 0)."),
    (r"\bGREATEST\s*\(", "<b>GREATEST</b>(a, b) = <b>MAX</b>(a; b) de Excel: el mayor de los valores."),
    (r"\bLEAST\s*\(", "<b>LEAST</b>(a, b) = <b>MIN</b>(a; b) de Excel: el menor de los valores."),
    (r"\bPAR\s*\(", "<b>PAR</b>(x) = <b>REDONDEA.PAR</b>(x) de Excel: sube al número par siguiente (7.3 → 8, 8 → 8)."),
    (r"\bROUND\s*\(", "<b>ROUND</b>(x, n) = <b>REDONDEAR</b>(x; n) de Excel."),
    (r"\bCEIL\s*\(", "<b>CEIL</b>(x) = <b>REDONDEAR.MAS</b> al entero: 7.1 → 8."),
    (r"\bAVG\s*\(", "<b>AVG</b>(x) = <b>PROMEDIO</b> de Excel."),
    (r"\bFILTER\s*\(", "<b>MAX</b>(x) <b>FILTER (WHERE</b> condición<b>)</b> = el máximo de x, pero solo de las filas que "
                       "cumplen la condición (como MAX.SI.CONJUNTO)."),
    (r"\bOVER\s*\(", "<b>OVER (PARTITION BY</b> columna<b>)</b> = se calcula juntando las filas que tienen el mismo valor en "
                     "esa columna (por ejemplo el mismo ítem en las otras empresas), no solo la fila del ítem."),
    (r"ddmrp_parametros", "<b>(SELECT ddmrp_valor_num FROM core.ddmrp_parametros WHERE ddmrp_id = N)</b> = el parámetro "
                          "número N de la tabla de parámetros del DDMRP (se cambia en esa tabla, no aquí)."),
    (r"\bAND\b|\bOR\b", "<b>AND</b> / <b>OR</b> = <b>Y</b>(…) / <b>O</b>(…) de Excel."),
    (r"\bIS\s+(NOT\s+)?NULL\b", "<b>IS NULL</b> = está vacío;  <b>IS NOT NULL</b> = tiene valor."),
    (r"<>", "<b>&lt;&gt;</b> = distinto de."),
    (r"\bUPPER\s*\(|\bTRIM\s*\(", "<b>UPPER</b>(x) = MAYUSC(x);  <b>TRIM</b>(x) = quita los espacios de los extremos."),
    (r"\|\|", "<b>a || b</b> = une textos (como &amp; en Excel)."),
]

# Filtro "Empresa · Marca": cada ítem como "EMPRESA · MARCA" (no es columna del reporte ni cambia cálculos: solo
# filtra, en la ventana y en la web). Al abrir vienen marcadas las combinaciones de VISTAS de grupo.py (las reglas);
# el usuario puede marcar o quitar otras mientras usa el programa (no se guarda nada). El botón con el nombre de la
# vista (p. ej. "General LLANTAS"), dentro de la lista del filtro, vuelve a marcar las reglas.
COLUMNA_EMPRESA_MARCA = "EMPRESA · MARCA"
SIN_MARCA = "(SIN MARCA)"


def _texto(serie):
    return serie.fillna("").astype(str).str.strip().str.upper()


def columna_empresa_marca(df):
    """Valor del filtro de cada fila: "EMPRESA · MARCA"."""
    marca = _texto(df["MARCA"])
    return _texto(df["EMPRESA"]) + " · " + marca.where(marca != "", SIN_MARCA)


def combinaciones_vistas(vistas, existentes=None):
    """[(nombre de la vista, ["EMPRESA · MARCA", ...])] de VISTAS de grupo.py. existentes: solo las que hay en los datos."""
    resultado = []
    for nombre, por_empresa in (vistas or {}).items():
        valores = [f"{e.strip().upper()} · {m.strip().upper()}" for e, marcas in por_empresa.items() for m in marcas]
        if existentes is not None:
            valores = [v for v in valores if v in existentes]
        resultado.append((nombre, list(dict.fromkeys(valores))))
    return resultado
