# =============================================================================
# GRUPO DE PRODUCTO · HERRAMIENTAS   (una pestaña de la ventana del DDMRP consolidado v1)
#
# Columnas propias de herramientas (UNIDADES EMPAQUE ... PARTIDA ARANCELARIA, sin RIN, SERIE, ANCHO ni DISEÑO):
# van después de ANT. (fuera de la parte anclada), en el grupo abierto DATOS DE LA HERRAMIENTA. Las fórmulas
# por ahora son las mismas de LLANTAS (formulas.sql): ajustar ahí los cálculos propios de herramientas.
#
# Cada grupo de producto es una carpeta dentro de consolidado_v1\grupos con 3 archivos:
#   grupo.py                 (este)  qué ítems entran, columnas del reporte, grupos de columnas,
#                                    colores de fila, indicadores, filtros de la ventana y el Excel
#   consulta_principal.sql           la consulta de los datos de origen (sin cálculos)
#   formulas.sql                     TODAS las fórmulas del grupo, una por columna
# El programa, la ventana y el Excel son los mismos para todos los grupos (no se duplican .py).
# consulta_principal.sql es una consulta normal: se puede copiar y ejecutar tal cual en pgAdmin.
# Para agregar un grupo: copiar esta carpeta, cambiarle el nombre y agregarla a GRUPOS_PRODUCTO en
# consolidado_v1\ddmrp_consolidado_v1.py.
# =============================================================================
import pandas as pd

NOMBRE = "HERRAMIENTAS"             # nombre de la pestaña y del título de la ventana
NOMBRE_EXCEL = "HERRAMIENTAS"       # va en el nombre del Excel exportado: "... (HERRAMIENTAS) (TODAS) (fecha).xlsx"


# =============================================================================
# 1. FILTROS DEL DDMRP: QUÉ ÍTEMS ENTRAN ESTÁ EN EL WHERE DE consulta_principal.sql (ahí se cambia).
#    Cada condición del WHERE (unidas con AND) sale como una tarjeta de "Filtros fijos" en la ventana y
#    como un paso del embudo de la pestaña Filtros. Las condiciones deben ser sobre b (core.dim_item).
#    Aquí solo va el nombre y la explicación de la tarjeta según la columna (si no está, se usa la columna).
# =============================================================================
TARJETAS_FILTROS = {
    "dit_activo": ("ACTIVO",             "Ítem activo"),
    "dit_compra": ("ARTÍCULO DE COMPRA", "Ítem de compra"),
    "dit_grupo":  ("LÍNEA NEGOCIO",      "Líneas de negocio del DDMRP"),
}


# =============================================================================
# 2. REPORTE
# =============================================================================
# Columnas que se muestran, en el orden del Excel final (las que no están aquí no se muestran)
COLUMNAS_REPORTE = [
    "EMPRESA", "CODIGO_ITEM", "CODIGO PROVEEDOR", "COD. PROV1", "PROV1", "COD. PROV2", "PROV2",
    "DESCRIPCION", "GRUPO", "BARRAS", "PROPIEDAD", "MARCA", "ANT.",
    "UNIDADES EMPAQUE", "UNIDADES CAJA", "LARGO CAJA", "ANCHO CAJA", "ALTO CAJA", "VOLUMEN CARTON", "BARRAS CARTON",
    "CATEGORIA", "SUBGRUPO", "SUBGRUPO1", "TIPO", "CODIGO SAP", "PARTIDA ARANCELARIA",
    "TOP", "CLASIF. PARETO", "ACTIVO", "ARTICULO_COMPRA",
    "UN (#) - AÑO", "PICO ULT. AÑO X FACTURA", "DIF. MAX AÑO vs TOT. AÑO", "DIAS INV 1 AÑO", "DEMANDA MES - AÑO",
    "ADU BASE", "UN (#) - 90D", "DIAS INV 90D", "DEMANDA MES 90D", "ADU 90 DÍAS", "MAX ADU", "ADU SIN PICOS",
    "% VARIACIÓN DEMANDA", "UNIDADES MES ACTUAL",
    "EN STOCK", "# MESES EN STOCK CON MAX ADU", "MESES STOCK EN SEGÚN ADU",
    "TRANSITOS TOTAL", "TRANSITO 15D", "TRANSITO 30D", "TRANSITO 45D", "TRANSITO >45D", "# MESES EN TRANSITO",
    "PEDIDOS", "Pedidos15D", "Pedidos30D", "Pedidos45D", "Pedidos>45D", "# MESES EN PEDIDOS",
    "BACKORDERS", "Backorders_15D", "Backorders_30D", "Backorders>30D", "# MESES EN BACK ORDERS",
    "STOCK TOTAL", "# MESES EN STOCK TOTALSEGUN ADU", "# MES INV TOTAL SEGUN DEMANDA 90D",
    "# MESES EN STOCK TOTAL CON MAX ADU", "STOCK PROYECTADO DLT CON MAX ADU", "# MES DE STOCK PROYECT MAX ADU DLT",
    "VALIDADOR", "MESES EN PISO X CATEGORIA", "MESES EN PISO + DLT X CATEGORIA CON MAX ADU", "MESES X PEDIR TOTAL",
    "DLT", "LTF", "VF",
    "ZONA ROJA BASE", "ZONA ROJA SEGURIDAD", "ZONA ROJA (TOR)", "ZONA AMARILLA", "LIMITE ZONA AMARILLA (TOY)",
    "ZONA VERDE", "TAMAÑO BUFFER (TOG)", "FLUJO NETO (NFP)", "TAMAÑO 3 MESES SEGÚN MAX ADU",
    "PEDIDO ESTANDAR DDMRP", "PEDIDO ESTANDAR DDMRP AJUS TAMAÑO MAX 3 MESES",
    "FLUJO NETO (NFP) AJUSTADO", "PEDIDO AJUSTADO DDMRP", "PEDIDO AJUSTADO DDMRP AJUS TAMAÑO MAX 3 MESES",
    "FLUJO NETO (NFP) AJUSTADO JP", "PEDIDO AJUSTADO DDMRP JP",
    "PEDIDO SUGERIDO AJUSTADO A PISO", "# DE MESES DEL PEDIDO SEGÚN MAX ADU",
    "ULTIMO FOB", "ULTIMA COMPRA", "COSTO PROM", "ULT. COSTO", "P. LISTA", "P. LISTA VS ULT.COSTO",
    "ULTIMA VENTA", "OBSERVACIONES",
]

# Nombre que se MUESTRA en el encabezado (ventana y Excel) cuando es distinto del nombre interno.
# El nombre interno (el de consulta_principal.sql) es el que usan las fórmulas: no se cambia.
NOMBRES_ENCABEZADO = {
    "GRUPO": "LÍNEA NEGOCIO",           # en la base de datos es dit_grupo
}

# Columnas que en la fórmula son texto porque mezclan números y palabras ("INFINITO"):
# los números se muestran y exportan como número
COLUMNAS_TEXTO_CON_NUMEROS = ["# MES DE STOCK PROYECT MAX ADU DLT"]

# En estas columnas el vacío (NULL) de la fórmula se muestra como en Excel
VACIO_COMO = {
    "PEDIDO ESTANDAR DDMRP":           "E",
    "PEDIDO AJUSTADO DDMRP":           "E",
    "PEDIDO AJUSTADO DDMRP JP":        "E",
    "PEDIDO SUGERIDO AJUSTADO A PISO": "#¡VALOR!",
}

# Grupos de columnas, igual que en el Excel final (Datos > Agrupar). Arriba de los encabezados sale
# el botón [+] (grupo cerrado: clic para desplegar) o la línea del grupo con [-] (abierto: clic para cerrar).
# También se exportan así al Excel.
#   abierto: False = cerrado al abrir la ventana (como en el Excel), True = desplegado
#   Las columnas de un grupo deben estar seguidas en COLUMNAS_REPORTE.
GRUPOS_COLUMNAS = [
    # cerrados (ocultos en el Excel)
    {"nombre": "CÓDIGOS Y PROVEEDOR", "abierto": False,
     "columnas": ["CODIGO_ITEM", "CODIGO PROVEEDOR", "COD. PROV1", "PROV1", "COD. PROV2", "PROV2"]},
    {"nombre": "ACTIVO / COMPRA", "abierto": False, "columnas": ["ACTIVO", "ARTICULO_COMPRA"]},
    # abiertos (agrupados pero visibles en el Excel)
    {"nombre": "DATOS DE LA HERRAMIENTA", "abierto": True,
     "columnas": ["UNIDADES EMPAQUE", "UNIDADES CAJA", "LARGO CAJA", "ANCHO CAJA", "ALTO CAJA", "VOLUMEN CARTON",
                  "BARRAS CARTON", "CATEGORIA", "SUBGRUPO", "SUBGRUPO1", "TIPO", "CODIGO SAP",
                  "PARTIDA ARANCELARIA"]},
    {"nombre": "ADU SIN PICOS", "abierto": True, "columnas": ["ADU SIN PICOS"]},
    {"nombre": "MESES EN STOCK", "abierto": True,
     "columnas": ["# MESES EN STOCK CON MAX ADU", "MESES STOCK EN SEGÚN ADU"]},
    {"nombre": "DETALLE TRÁNSITOS", "abierto": True,
     "columnas": ["TRANSITO 15D", "TRANSITO 30D", "TRANSITO 45D", "TRANSITO >45D", "# MESES EN TRANSITO"]},
    {"nombre": "DETALLE PEDIDOS", "abierto": True,
     "columnas": ["Pedidos15D", "Pedidos30D", "Pedidos45D", "Pedidos>45D", "# MESES EN PEDIDOS"]},
    {"nombre": "DETALLE BACKORDERS", "abierto": True,
     "columnas": ["Backorders_15D", "Backorders_30D", "Backorders>30D", "# MESES EN BACK ORDERS"]},
    {"nombre": "MESES STOCK TOTAL", "abierto": True,
     "columnas": ["# MESES EN STOCK TOTALSEGUN ADU", "# MES INV TOTAL SEGUN DEMANDA 90D"]},
    {"nombre": "VALIDADOR", "abierto": True, "columnas": ["VALIDADOR"]},
    {"nombre": "LTF / VF", "abierto": True, "columnas": ["LTF", "VF"]},
    {"nombre": "ZONAS", "abierto": True,
     "columnas": ["ZONA ROJA BASE", "ZONA ROJA SEGURIDAD", "ZONA ROJA (TOR)", "ZONA AMARILLA",
                  "LIMITE ZONA AMARILLA (TOY)", "ZONA VERDE"]},
    {"nombre": "PEDIDO ESTANDAR", "abierto": True, "columnas": ["PEDIDO ESTANDAR DDMRP"]},
    {"nombre": "PEDIDO AJUSTADO", "abierto": True, "columnas": ["FLUJO NETO (NFP) AJUSTADO", "PEDIDO AJUSTADO DDMRP"]},
    {"nombre": "NFP AJUSTADO JP", "abierto": True, "columnas": ["FLUJO NETO (NFP) AJUSTADO JP"]},
]

# Columnas ancladas: desde EMPRESA hasta esta columna (inclusive) no se mueven al desplazarse a la
# derecha, en la ventana y en el Excel exportado (Inmovilizar paneles). None = sin anclar.
COLUMNA_ANCLA = "ANT."

# Columnas ocultas sin grupo (en el Excel: clic derecho > Ocultar). Se ven con "Mostrar columnas ocultas".
COLUMNAS_OCULTAS = ["DIF. MAX AÑO vs TOT. AÑO"]

# Color de las filas, igual que en el Excel (hoja EXPLICACIÓN COLORES). Se aplican en orden:
# si una fila cumple varias, queda el color de la ÚLTIMA (el verde va encima de todos).
#   (nombre, color, explicación, condición sobre la tabla d)
COLORES_FILA = [
    ("NARANJA", "#FFC000", "DIAS INV 90D menor a 68 días",
     lambda d: pd.to_numeric(d["DIAS INV 90D"], errors="coerce").fillna(0) < 68),
    ("ROJO",    "#F4A7A7", "DIAS INV 90D menor a 68 y DIAS INV 1 AÑO menor a 275 días",   # rojo suave (Excel: FF0000)
     lambda d: (pd.to_numeric(d["DIAS INV 90D"], errors="coerce").fillna(0) < 68)
             & (pd.to_numeric(d["DIAS INV 1 AÑO"], errors="coerce").fillna(0) < 275)),
    ("VERDE",   "#92D050", "DIF. MAX AÑO vs TOT. AÑO = SI (una factura pesa más del 40 % de las ventas del año)",
     lambda d: d["DIF. MAX AÑO vs TOT. AÑO"] == "SI"),
]

# Indicadores de arriba de la tabla (se recalculan con los filtros):
#   (título, columna, "items" = cuántos ítems tienen valor > 0 | "suma" = suma de la columna)
INDICADORES = [
    ("Ítems con pedido a piso",         "PEDIDO SUGERIDO AJUSTADO A PISO", "items"),
    ("Pedido ajustado DDMRP",           "PEDIDO AJUSTADO DDMRP",           "suma"),
    ("Pedido ajustado DDMRP JP",        "PEDIDO AJUSTADO DDMRP JP",        "suma"),
    ("Pedido sugerido ajustado a piso", "PEDIDO SUGERIDO AJUSTADO A PISO", "suma"),
]

# Filtros de la ventana: (etiqueta, columna). Lista desplegable donde también se puede escribir:
# si lo escrito es un valor de la lista filtra exacto, si no filtra "contiene".
# Filtro "Empresa · Marca" (el primero de FILTROS_VENTANA): reglas de qué marcas van con cada empresa. Al abrir
# la pestaña vienen MARCADAS; el usuario puede marcar otras combinaciones o quitarlas en la lista del filtro
# (no se guarda nada) y el botón con el nombre de la regla las vuelve a marcar. No es columna del reporte ni
# cambia cálculos: solo filtra. Los nombres deben ser iguales a la columna MARCA. AUTOMAX no va (18/12/2026).
VISTAS = {
    "General HERRAMIENTAS": {
        "IKONIX": ["UYUSTOOLS", "SATA", "DONG CHENG"],
    },
}

FILTROS_VENTANA = [
    ("Empresa · Marca", "EMPRESA · MARCA"),
    ("Empresa",     "EMPRESA"),
    ("Código ítem", "CODIGO_ITEM"),
    ("Línea negocio", "GRUPO"),
    ("Propiedad",   "PROPIEDAD"),
    ("Marca",       "MARCA"),
    ("Proveedor",   "PROV1"),
    ("Categoría",   "CATEGORIA"),
    ("Subgrupo",    "SUBGRUPO"),
    ("Subgrupo1",   "SUBGRUPO1"),
    ("Tipo",        "TIPO"),
    ("Antigüedad",  "ANT."),
    ("Clasificación", "CLASIF. PARETO"),
]

# Botón "Excel de validación": arma el Excel como el original ("Reporte de Pedidos Consolidado (final,
# revisado 12-11-2026)"): estas 24 columnas van como FÓRMULAS DE EXCEL (copiadas del Excel original) y, más
# abajo, las demás fórmulas de formulas.sql (traducidas a Excel); el resto de columnas, como valores. Excel las calcula al abrir y la hoja VALIDACIÓN compara cada una con el valor que
# calculó el programa (hoja VALORES PROGRAMA): "OK" si es igual, "DIF" si no.
# Se escriben con el NOMBRE de la columna entre corchetes: [ADU BASE] = la celda de ADU BASE de esa fila.
FORMULAS_EXCEL_VALIDACION = {
    "MAX ADU":                            '=MAX([ADU BASE],[ADU 90 DÍAS])',
    "MESES STOCK EN SEGÚN ADU":           '=IFERROR(([EN STOCK]/[ADU BASE])/30,0)',
    "# MESES EN STOCK TOTALSEGUN ADU":    '=IFERROR(([STOCK TOTAL]/[ADU BASE])/30,0)',
    "# MESES EN STOCK TOTAL CON MAX ADU": '=IFERROR([STOCK TOTAL]/[MAX ADU]/30,0)',
    "STOCK PROYECTADO DLT CON MAX ADU":   '=+[STOCK TOTAL]-([DLT]*[MAX ADU])',
    "ZONA ROJA BASE":                     '=[DLT]*[ADU BASE]*[LTF]',
    "ZONA ROJA SEGURIDAD":                '=[ZONA ROJA BASE]*[VF]',
    "ZONA ROJA (TOR)":                    '=[ZONA ROJA BASE]+[ZONA ROJA SEGURIDAD]',
    "ZONA AMARILLA":                      '=[DLT]*[ADU BASE]',
    "LIMITE ZONA AMARILLA (TOY)":         '=[ZONA AMARILLA]+[ZONA ROJA (TOR)]',
    "ZONA VERDE":                         '=[ADU 90 DÍAS]*30',
    "TAMAÑO BUFFER (TOG)":                '=[ZONA VERDE]+[LIMITE ZONA AMARILLA (TOY)]',
    "TAMAÑO 3 MESES SEGÚN MAX ADU":       '=[MAX ADU]*90',
    "PEDIDO ESTANDAR DDMRP": (
        '=IF(AND([TAMAÑO BUFFER (TOG)]=0,[FLUJO NETO (NFP)]=0),0,'
        'IF(AND([TAMAÑO BUFFER (TOG)]>=0,[FLUJO NETO (NFP)]>=0,[FLUJO NETO (NFP)]>[TAMAÑO BUFFER (TOG)]),0,'
        'IF(AND([TAMAÑO BUFFER (TOG)]>=0,[FLUJO NETO (NFP)]>=0,[FLUJO NETO (NFP)]<[TAMAÑO BUFFER (TOG)]),'
        'EVEN([TAMAÑO BUFFER (TOG)]-[FLUJO NETO (NFP)]),"E")))'),
    "PEDIDO ESTANDAR DDMRP AJUS TAMAÑO MAX 3 MESES": (
        '=IF(AND([PEDIDO ESTANDAR DDMRP]=0,[TAMAÑO 3 MESES SEGÚN MAX ADU]=0),0,'
        'IF(AND([PEDIDO ESTANDAR DDMRP]>[TAMAÑO 3 MESES SEGÚN MAX ADU]),[TAMAÑO 3 MESES SEGÚN MAX ADU],[PEDIDO ESTANDAR DDMRP]))'),
    "FLUJO NETO (NFP) AJUSTADO": (
        '=IF(([FLUJO NETO (NFP)]-([DLT]*[MAX ADU]))<0,0,[FLUJO NETO (NFP)]-([DLT]*[MAX ADU]))'),
    "PEDIDO AJUSTADO DDMRP": (
        '=IF(AND([TAMAÑO BUFFER (TOG)]=0,[FLUJO NETO (NFP) AJUSTADO]=0),0,'
        'IF(AND([TAMAÑO BUFFER (TOG)]>=0,[FLUJO NETO (NFP) AJUSTADO]>=0,[FLUJO NETO (NFP) AJUSTADO]>[TAMAÑO BUFFER (TOG)]),0,'
        'IF(AND([TAMAÑO BUFFER (TOG)]>=0,[FLUJO NETO (NFP) AJUSTADO]>=0,[FLUJO NETO (NFP) AJUSTADO]<[TAMAÑO BUFFER (TOG)]),'
        'EVEN([TAMAÑO BUFFER (TOG)]-[FLUJO NETO (NFP) AJUSTADO]),"E")))'),
    "PEDIDO AJUSTADO DDMRP AJUS TAMAÑO MAX 3 MESES": (
        '=IF(AND([PEDIDO AJUSTADO DDMRP]=0,[TAMAÑO 3 MESES SEGÚN MAX ADU]=0),0,'
        'IF(AND([PEDIDO AJUSTADO DDMRP]>[TAMAÑO 3 MESES SEGÚN MAX ADU]),[TAMAÑO 3 MESES SEGÚN MAX ADU],[PEDIDO AJUSTADO DDMRP]))'),
    "FLUJO NETO (NFP) AJUSTADO JP": (
        '=IF(([FLUJO NETO (NFP)]-(([MAX ADU]*[DLT])/3))<0,0,[FLUJO NETO (NFP)]-(([MAX ADU]*[DLT])/3))'),
    "PEDIDO AJUSTADO DDMRP JP": (
        '=IF(AND([TAMAÑO BUFFER (TOG)]=0,[FLUJO NETO (NFP) AJUSTADO JP]=0),0,'
        'IF(AND([TAMAÑO BUFFER (TOG)]>=0,[FLUJO NETO (NFP) AJUSTADO JP]>=0,[FLUJO NETO (NFP) AJUSTADO JP]>[TAMAÑO BUFFER (TOG)]),0,'
        'IF(AND([TAMAÑO BUFFER (TOG)]>=0,[FLUJO NETO (NFP) AJUSTADO JP]>=0,[FLUJO NETO (NFP) AJUSTADO JP]<[TAMAÑO BUFFER (TOG)]),'
        'EVEN([TAMAÑO BUFFER (TOG)]-[FLUJO NETO (NFP) AJUSTADO JP]),"E")))'),
    "PEDIDO SUGERIDO AJUSTADO A PISO":    '=EVEN([MESES X PEDIR TOTAL]*[MAX ADU]*30)',
    "# DE MESES DEL PEDIDO SEGÚN MAX ADU": '=IFERROR([PEDIDO SUGERIDO AJUSTADO A PISO]/[MAX ADU]/30,0)',
}

# Las DEMÁS fórmulas de formulas.sql que solo usan columnas del reporte, traducidas a Excel tal cual están en
# el .sql. Van como VALOR (no fórmula) las que usan datos que no están en el reporte: DIAS INV 1 AÑO,
# DIAS INV 90D, COSTO PROM, ULT. COSTO, P. LISTA y ULTIMO FOB (homologación con la otra empresa, ver
# LOGICA_EMPRESAS abajo), DLT (DLT del proveedor), ADU SIN PICOS, VF, LTF y OBSERVACIONES (ventas picos y
# parámetros del DDMRP).
# _MES DE STOCK del .sql (paso intermedio, no es columna del reporte) va dentro de las 2 fórmulas que lo usan.
_MES_DE_STOCK = (
    'IF([VALIDADOR]="REVISAR PARA INACTIVAR",0,IF([VALIDADOR]="PEDIR MESES X CATEGORIA",[MESES EN PISO X CATEGORIA],'
    'IF([VALIDADOR]="PEDIR BAJO CALCULO",[STOCK PROYECTADO DLT CON MAX ADU]/[MAX ADU]/30,IF([VALIDADOR]="FALSO",0,""))))')

FORMULAS_EXCEL_VALIDACION.update({
    # PASO 4 · STOCK, DEMANDA, ADU Y FACTORES
    "STOCK TOTAL":       '=[EN STOCK]+[TRANSITOS TOTAL]+[PEDIDOS]+[BACKORDERS]',
    "DEMANDA MES - AÑO": '=IFERROR([UN (#) - AÑO]*30/[DIAS INV 1 AÑO],0)',
    "DEMANDA MES 90D":   '=IFERROR([UN (#) - 90D]*30/[DIAS INV 90D],0)',
    "ADU BASE":          '=IFERROR([UN (#) - AÑO]/[DIAS INV 1 AÑO],0)',
    "ADU 90 DÍAS":       '=IFERROR([UN (#) - 90D]/[DIAS INV 90D],0)',
    "% VARIACIÓN DEMANDA": (
        '=IFERROR(IF([DIAS INV 1 AÑO]=0,0,([UN (#) - 90D]*[DIAS INV 1 AÑO]/([DIAS INV 90D]*[UN (#) - AÑO])-1)*100),0)'),
    "MESES EN PISO X CATEGORIA": '=IF(OR([CLASIF. PARETO]="A",[CLASIF. PARETO]="B"),3,2)',
    "P. LISTA VS ULT.COSTO": '=IFERROR(([P. LISTA]-[ULT. COSTO])*100/[P. LISTA],0)',
    # PASO 5 · MAX ADU Y NFP
    "FLUJO NETO (NFP)":  '=[STOCK TOTAL]',
    "# MES INV TOTAL SEGUN DEMANDA 90D": (
        '=IF(AND([UN (#) - AÑO]=0,[UN (#) - 90D]=0,[STOCK TOTAL]>0),9999,'
        'IFERROR([STOCK TOTAL]*[DIAS INV 90D]/([UN (#) - 90D]*30),0))'),
    "MESES EN PISO + DLT X CATEGORIA CON MAX ADU": '=[DLT]/30+[MESES EN PISO X CATEGORIA]',
    # PASO 6 · MESES QUE CUBRE CADA CANTIDAD Y VALIDADOR
    "# MESES EN STOCK CON MAX ADU": '=IFERROR([EN STOCK]/[MAX ADU]/30,0)',
    "# MESES EN TRANSITO":          '=IFERROR([TRANSITOS TOTAL]/[MAX ADU]/30,0)',
    "# MESES EN PEDIDOS":           '=IFERROR([PEDIDOS]/[MAX ADU]/30,0)',
    "# MESES EN BACK ORDERS":       '=IFERROR([BACKORDERS]/[MAX ADU]/30,0)',
    "VALIDADOR": (
        '=IF(AND([STOCK TOTAL]=0,[MAX ADU]=0),"REVISAR PARA INACTIVAR",'
        'IF(AND([STOCK TOTAL]=0,[MAX ADU]>0),"PEDIR MESES X CATEGORIA",'
        'IF(AND([STOCK TOTAL]>0,[MAX ADU]=0),"INFINITO REVISAR FALTA DE VENTAS",'
        'IF(AND([STOCK TOTAL]>0,[MAX ADU]>0),"PEDIR BAJO CALCULO","FALSO"))))'),
    # PASO 8 · MESES DE STOCK Y MESES A PEDIR
    "# MES DE STOCK PROYECT MAX ADU DLT": (
        '=IF([VALIDADOR]="INFINITO REVISAR FALTA DE VENTAS","INFINITO",' + _MES_DE_STOCK + ')'),
    "MESES X PEDIR TOTAL": (                     # fórmula del Excel
        '=IFERROR(IF(AND([# MES DE STOCK PROYECT MAX ADU DLT]>=0,[# MES DE STOCK PROYECT MAX ADU DLT]<=[MESES EN PISO X CATEGORIA]),[MESES EN PISO X CATEGORIA]-[# MES DE STOCK PROYECT MAX ADU DLT],'
        'IF(AND([# MES DE STOCK PROYECT MAX ADU DLT]>=0,[# MES DE STOCK PROYECT MAX ADU DLT]>[MESES EN PISO X CATEGORIA]),0,IF([# MES DE STOCK PROYECT MAX ADU DLT]<0,[MESES EN PISO X CATEGORIA],"e"))),0)'),
})

# Hoja LÓGICA EMPRESAS del Excel de validación: la homologación de formulas.sql (PASO 2), solo como explicación.
# Si cambia en formulas.sql, cambiarla también aquí.
LOGICA_EMPRESAS = {
    "titulo": ("LÓGICA DE EMPRESAS (homologación, formulas.sql PASO 2): el mismo ítem (mismo código de barras) está en dos "
               "empresas; una importa y la otra comercializa, y una toma los datos de la otra."),
    "encabezados": ["ÍTEMS", "IMPORTA", "COMERCIALIZA", "QUÉ SE TOMA DE LA OTRA EMPRESA"],
    "filas": [
        ["PROPIEDAD = ROADWING PESADO", "AUTOLLANTA", "STOX",
         "AUTOLLANTA toma de STOX: DIAS INV 1 AÑO, DIAS INV 90D, COSTO PROM, ULT. COSTO y P. LISTA"],
        ["MARCA = CST (LLANTAS MOTO)", "STOX", "MAXXIMUNDO",
         "STOX toma de MAXXIMUNDO: DIAS INV 1 AÑO, DIAS INV 90D, COSTO PROM, ULT. COSTO y P. LISTA"],
        ["MARCAS UYUSTOOLS, DONGCHENG y SATA", "MAXXIMUNDO", "IKONIX",
         "IKONIX toma de MAXXIMUNDO: ULTIMO FOB"],
    ],
    "anchos": [38, 16, 16, 90],
}
