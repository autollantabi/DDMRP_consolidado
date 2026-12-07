# =============================================================================
# Ventana "Tiempos DLT por proveedor" (botón de la ventana del DDMRP consolidado v1).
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
from PySide6.QtCore import QRegularExpression, Qt
from PySide6.QtGui import QBrush, QColor, QFont, QRegularExpressionValidator
from PySide6.QtWidgets import (QAbstractItemView, QComboBox, QDialog, QHBoxLayout, QHeaderView, QLineEdit, QMessageBox,
                               QPushButton, QStyledItemDelegate, QTableWidget, QTableWidgetItem, QVBoxLayout)

CARPETA_V1 = Path(__file__).resolve().parent                     # ...\consolidado_v1 (conection y tablas_resumen adentro)
for carpeta in (CARPETA_V1 / "conection", CARPETA_V1 / "tablas_resumen"):
    if str(carpeta) not in sys.path:
        sys.path.insert(0, str(carpeta))
from config import POSTGRES

import ddmrp_proveedores_dlt                      # SQL_DLT: la fórmula de DLT MAX y DLT MIN (una sola)
from ddmrp_v1_ventana import etiqueta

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


# =============================================================================
# Ventana
# =============================================================================
def a_numero(texto):
    """Texto de una celda de tiempo -> número (None si está vacía). Acepta coma o punto decimal."""
    texto = (texto or "").strip().replace(",", ".")
    return float(texto) if texto else None


def a_texto(valor):
    if valor is None:
        return ""
    return f"{valor:g}"


class Editor(QStyledItemDelegate):
    """Empresa: lista de empresas (se puede escribir otra). Tiempos: solo números >= 0."""

    def __init__(self, empresas, padre):
        super().__init__(padre)
        self.empresas = empresas

    def createEditor(self, padre, opcion, indice):
        if indice.column() == COL_EMPRESA:
            combo = QComboBox(padre)
            combo.setEditable(True)
            combo.addItems(self.empresas)
            return combo
        editor = QLineEdit(padre)
        if indice.column() >= PRIMER_TIEMPO:                # días: número >= 0, hasta 2 decimales (punto o coma)
            editor.setValidator(QRegularExpressionValidator(QRegularExpression(r"\d{0,4}([.,]\d{0,2})?"), editor))
        return editor

    def setEditorData(self, editor, indice):
        texto = indice.data() or ""
        if isinstance(editor, QComboBox):
            editor.setCurrentText(texto)
        else:
            editor.setText(texto)

    def setModelData(self, editor, modelo, indice):
        texto = editor.currentText() if isinstance(editor, QComboBox) else editor.text()
        texto = texto.strip()
        if indice.column() in (COL_EMPRESA, COL_CODIGO):
            texto = texto.upper()
        elif indice.column() >= PRIMER_TIEMPO and texto:
            texto = a_texto(a_numero(texto))                # 45,5 -> 45.5
        modelo.setData(indice, texto)


class VentanaDLT(QDialog):
    def __init__(self, padre=None):
        super().__init__(padre)
        self.setWindowTitle("Tiempos DLT por proveedor  ·  core.ddmrp_proveedores_dlt")
        self.resize(1320, 720)
        self.guardado = False
        self._pintando = False
        capa = QVBoxLayout(self)
        capa.setContentsMargins(14, 12, 14, 12)
        capa.setSpacing(8)

        titulo = etiqueta("TIEMPOS DLT POR PROVEEDOR (días)", "seccion")
        capa.addWidget(titulo)
        ayuda = etiqueta(
            "Esta tabla se llena a mano. Doble clic en una celda para cambiarla. "
            "DLT MAX = suma de todos los tiempos · DLT MIN = sin el backorder (un tiempo vacío cuenta como 0). "
            "Al guardar se recalculan DLT MAX y MIN y las pestañas del consolidado.", "gris")
        ayuda.setWordWrap(True)
        capa.addWidget(ayuda)

        barra = QHBoxLayout()
        self.buscar = QLineEdit()
        self.buscar.setPlaceholderText("Buscar empresa, código o nombre del proveedor...")
        self.buscar.setClearButtonEnabled(True)
        self.buscar.textChanged.connect(self._filtrar)
        barra.addWidget(self.buscar, 1)
        for texto, accion, nombre in (("+  Agregar fila", self._agregar, None),
                                      ("−  Quitar filas seleccionadas", self._quitar, None),
                                      ("Deshacer cambios", self._deshacer, None)):
            boton = QPushButton(texto)
            boton.clicked.connect(accion)
            barra.addWidget(boton)
        capa.addLayout(barra)

        self.tabla = QTableWidget(0, len(COLUMNAS))
        self.tabla.setHorizontalHeaderLabels([t for _, t in COLUMNAS])
        self.tabla.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tabla.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.tabla.setEditTriggers(QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed
                                   | QAbstractItemView.AnyKeyPressed)
        self.tabla.verticalHeader().setDefaultSectionSize(24)
        self.tabla.horizontalHeader().setFixedHeight(40)
        for i, ancho in enumerate(ANCHOS):
            self.tabla.setColumnWidth(i, ancho)
        self.tabla.horizontalHeader().setSectionResizeMode(COL_NOMBRE, QHeaderView.Stretch)   # el nombre usa lo que sobra
        self.tabla.itemChanged.connect(self._cambio)
        capa.addWidget(self.tabla, 1)

        pie = QHBoxLayout()
        for color, texto in ((COLOR_NUEVA, "fila nueva"), (COLOR_CAMBIADA, "celda cambiada"),
                             (COLOR_INCOMPLETO, "producción, tránsito o aduana en 0 (DLT incompleto)"),
                             (COLOR_REPETIDA, "empresa + proveedor repetidos")):
            cuadro = etiqueta("")
            cuadro.setFixedSize(14, 14)
            cuadro.setStyleSheet(f"background: {color}; border: 1px solid #A6A6A6;")
            pie.addWidget(cuadro)
            pie.addWidget(etiqueta(texto, "gris"))
            pie.addSpacing(10)
        pie.addStretch(1)
        self.estado = etiqueta("", "gris")
        pie.addWidget(self.estado)
        pie.addSpacing(10)
        cerrar = QPushButton("Cerrar")
        cerrar.clicked.connect(self.close)
        pie.addWidget(cerrar)
        self.boton_guardar = QPushButton("Guardar en el DWH")
        self.boton_guardar.setObjectName("exportar")
        self.boton_guardar.clicked.connect(self._guardar)
        pie.addWidget(self.boton_guardar)
        capa.addLayout(pie)

        self._cargar()

    # ------------------------------------------------------------------ datos
    def _cargar(self):
        self.filas, empresas, self.nombres_empresa, self.nombres_codigo = leer()
        for f in self.filas:                                   # textos sin espacios a los lados (como se muestran)
            for c in ("ddmrp_empresa", "ddmrp_codigo_proveedor"):
                f[c] = (f[c] or "").strip()
        self.originales = {f["id"]: f for f in self.filas}
        self.quitadas = set()
        self.tabla.setItemDelegate(Editor(empresas, self.tabla))
        self._pintando = True
        self.tabla.setRowCount(0)
        for f in self.filas:
            self._nueva_fila(f)
        self._pintando = False
        self._pintar_todas()
        self._filtrar()

    def _nueva_fila(self, valores):
        r = self.tabla.rowCount()
        self.tabla.insertRow(r)
        for c, (columna, _) in enumerate(COLUMNAS):
            if columna in ("ddmrp_empresa", "ddmrp_codigo_proveedor"):
                texto = valores.get(columna) or ""
            elif columna:
                texto = a_texto(valores.get(columna))
            else:
                texto = ""
            item = QTableWidgetItem(texto)
            if c >= PRIMER_TIEMPO:
                item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            if columna is None:
                item.setFlags(item.flags() & ~Qt.ItemIsEditable)
            self.tabla.setItem(r, c, item)
        self.tabla.item(r, COL_EMPRESA).setData(Qt.UserRole, valores.get("id"))   # None = fila nueva
        return r

    def _valores(self, r):
        """Lo que hay en la fila r: {columna de la tabla: valor}."""
        v = {"ddmrp_empresa": self.tabla.item(r, COL_EMPRESA).text().strip(),
             "ddmrp_codigo_proveedor": self.tabla.item(r, COL_CODIGO).text().strip()}
        for c, (columna, _) in enumerate(TIEMPOS, start=PRIMER_TIEMPO):
            v[columna] = a_numero(self.tabla.item(r, c).text())
        return v

    # ------------------------------------------------------------------ colores, nombre y DLT de la fila
    def _cambio(self, item):
        if self._pintando:
            return
        if item.column() in (COL_EMPRESA, COL_CODIGO):     # una repetida puede dejar de serlo en otra fila
            self._pintar_todas()
        else:
            self._pintar_fila(item.row())
        self._texto_estado()

    def _repetidas(self):
        vistas, repetidas = {}, set()
        for r in range(self.tabla.rowCount()):
            v = self._valores(r)
            clave = (v["ddmrp_empresa"], v["ddmrp_codigo_proveedor"])
            if all(clave):
                if clave in vistas:
                    repetidas.update({r, vistas[clave]})
                vistas.setdefault(clave, r)
        return repetidas

    def _pintar_todas(self):
        repetidas = self._repetidas()
        for r in range(self.tabla.rowCount()):
            self._pintar_fila(r, repetidas)

    def _pintar_fila(self, r, repetidas=None):
        self._pintando = True
        try:
            v = self._valores(r)
            id_fila = self.tabla.item(r, COL_EMPRESA).data(Qt.UserRole)
            original = self.originales.get(id_fila)
            repetida = r in (self._repetidas() if repetidas is None else repetidas)
            nombre = (self.nombres_empresa.get((v["ddmrp_empresa"], v["ddmrp_codigo_proveedor"]))
                      or self.nombres_codigo.get(v["ddmrp_codigo_proveedor"], ""))
            self.tabla.item(r, COL_NOMBRE).setText(nombre)
            dlt_max = sum(v[c] or 0 for c, _ in TIEMPOS)
            dlt_min = sum(v[c] or 0 for c in SIN_BACKORDER)
            self.tabla.item(r, COL_DLT_MAX).setText(a_texto(dlt_max))
            self.tabla.item(r, COL_DLT_MIN).setText(a_texto(dlt_min))
            negrita = QFont()
            negrita.setBold(True)
            for c, (columna, _) in enumerate(COLUMNAS):
                item = self.tabla.item(r, c)
                if repetida and c in (COL_EMPRESA, COL_CODIGO):
                    color = COLOR_REPETIDA
                elif columna in OBLIGATORIOS and not v[columna]:
                    color = COLOR_INCOMPLETO
                elif original is None:
                    color = COLOR_NUEVA
                elif columna and v[columna] != original.get(columna):
                    color = COLOR_CAMBIADA
                elif columna is None:
                    color = COLOR_SOLO_VER
                else:
                    color = None
                item.setBackground(QBrush(QColor(color)) if color else QBrush())
                if c in (COL_DLT_MAX, COL_DLT_MIN):
                    item.setFont(negrita)
        finally:
            self._pintando = False

    # ------------------------------------------------------------------ botones
    def _filtrar(self):
        texto = self.buscar.text().strip().upper()
        for r in range(self.tabla.rowCount()):
            fila = " ".join(self.tabla.item(r, c).text() for c in (COL_EMPRESA, COL_CODIGO, COL_NOMBRE)).upper()
            self.tabla.setRowHidden(r, bool(texto) and texto not in fila)
        self._texto_estado()

    def _agregar(self):
        self.buscar.clear()
        self._pintando = True
        r = self._nueva_fila({"id": None})
        self._pintando = False
        self._pintar_todas()
        self.tabla.scrollToBottom()
        self.tabla.setCurrentCell(r, COL_EMPRESA)
        self.tabla.editItem(self.tabla.item(r, COL_EMPRESA))
        self._texto_estado()

    def _quitar(self):
        filas = sorted({i.row() for i in self.tabla.selectedIndexes()}, reverse=True)
        if not filas:
            QMessageBox.information(self, "Quitar filas", "Selecciona primero las filas (clic en el número de la fila).")
            return
        detalle = "\n".join(f"  • {self.tabla.item(r, COL_EMPRESA).text()}  {self.tabla.item(r, COL_CODIGO).text()}  "
                            f"{self.tabla.item(r, COL_NOMBRE).text()}" for r in sorted(filas))
        if QMessageBox.question(self, "Quitar filas", f"¿Quitar estas {len(filas)} filas?\n\n{detalle}\n\n"
                                "(Se borran del DWH recién al presionar 'Guardar en el DWH'.)") != QMessageBox.Yes:
            return
        for r in filas:
            id_fila = self.tabla.item(r, COL_EMPRESA).data(Qt.UserRole)
            if id_fila is not None:
                self.quitadas.add(id_fila)
            self.tabla.removeRow(r)
        self._pintar_todas()
        self._texto_estado()

    def _deshacer(self):
        if self._cambios() == ([], [], set()):
            return
        if QMessageBox.question(self, "Deshacer cambios",
                                "¿Descartar los cambios sin guardar y volver a leer la tabla?") == QMessageBox.Yes:
            self._cargar()

    def _cambios(self):
        """(nuevas, cambiadas, quitadas) comparando la tabla con lo que se leyó del DWH."""
        nuevas, cambiadas = [], []
        for r in range(self.tabla.rowCount()):
            v = self._valores(r)
            id_fila = self.tabla.item(r, COL_EMPRESA).data(Qt.UserRole)
            if id_fila is None:
                nuevas.append(v)
            else:
                original = self.originales[id_fila]
                distintos = {c: x for c, x in v.items() if x != original.get(c)}
                if distintos:
                    cambiadas.append((id_fila, distintos))
        return nuevas, cambiadas, set(self.quitadas)

    def _texto_estado(self):
        nuevas, cambiadas, quitadas = self._cambios()
        visibles = sum(not self.tabla.isRowHidden(r) for r in range(self.tabla.rowCount()))
        texto = f"{visibles} de {self.tabla.rowCount()} proveedores"
        if nuevas or cambiadas or quitadas:
            texto += f"   ·   SIN GUARDAR: {len(nuevas)} nuevas, {len(cambiadas)} cambiadas, {len(quitadas)} quitadas"
        self.estado.setText(texto)

    def _guardar(self):
        nuevas, cambiadas, quitadas = self._cambios()
        if not (nuevas or cambiadas or quitadas):
            QMessageBox.information(self, "Guardar", "No hay cambios para guardar.")
            return
        errores = []
        for r in range(self.tabla.rowCount()):
            v = self._valores(r)
            if not v["ddmrp_empresa"] or not v["ddmrp_codigo_proveedor"]:
                errores.append(f"Fila {r + 1}: falta la empresa o el código del proveedor.")
        if self._repetidas():
            errores.append("Hay empresa + proveedor repetidos (en rojo): deja solo una fila de cada uno.")
        if errores:
            QMessageBox.warning(self, "Guardar", "No se guardó:\n\n" + "\n".join(errores))
            return
        lineas = []
        for v in nuevas:
            lineas.append(f"  + agregar  {v['ddmrp_empresa']}  {v['ddmrp_codigo_proveedor']}")
        for id_fila, distintos in cambiadas:
            o = self.originales[id_fila]
            cambios = ", ".join(f"{t.replace(chr(10), ' ').lower()} {a_texto(o.get(c))} → {a_texto(distintos[c])}"
                                for c, t in COLUMNAS[:2] + TIEMPOS if c in distintos)
            lineas.append(f"  ✎ cambiar  {o['ddmrp_empresa']}  {o['ddmrp_codigo_proveedor']}: {cambios}")
        for id_fila in quitadas:
            o = self.originales[id_fila]
            lineas.append(f"  − quitar   {o['ddmrp_empresa']}  {o['ddmrp_codigo_proveedor']}")
        if QMessageBox.question(
                self, "Guardar en el DWH",
                f"Se van a guardar estos cambios en {TABLA}:\n\n" + "\n".join(lineas) +
                "\n\nDespués se recalculan DLT MAX y DLT MIN y las pestañas del consolidado. ¿Continuar?"
        ) != QMessageBox.Yes:
            return
        try:
            guardar(nuevas, cambiadas, quitadas)
        except Exception as error:
            QMessageBox.critical(self, "Guardar", f"No se guardó nada (el DWH quedó como estaba):\n\n{error}")
            return
        self.guardado = True
        QMessageBox.information(self, "Guardar", "Guardado. Se van a recalcular las pestañas del consolidado.")
        self.accept()

    def closeEvent(self, evento):
        if self.result() != QDialog.Accepted and self._cambios() != ([], [], set()):
            if QMessageBox.question(self, "Cerrar", "Hay cambios sin guardar. ¿Cerrar sin guardar?") != QMessageBox.Yes:
                evento.ignore()
                return
        evento.accept()

    def reject(self):                                       # tecla Esc: igual que cerrar
        if self.close():
            super().reject()


def editar(padre=None):
    """Abre la ventana. Devuelve True si se guardaron cambios en el DWH."""
    ventana = VentanaDLT(padre)
    ventana.exec()
    return ventana.guardado
