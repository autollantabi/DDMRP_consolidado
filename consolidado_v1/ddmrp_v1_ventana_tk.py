# =============================================================================
# Ventana del DDMRP consolidado v1 (la usa ddmrp_consolidado_v1.py).
#
# Aquí solo está CÓMO SE MUESTRA. Los datos, filtros, columnas, grupos, colores de fila,
# indicadores y fórmulas se configuran en ddmrp_consolidado_v1.py y ddmrp_v1_formulas.py.
#
#   Barra de título   nombre del reporte, "DATOS AL" (fecha y hora en que se leyeron los datos), botón
#                     "Actualizar datos" (vuelve a leer datos y fórmulas) y filtros fijos del DDMRP (tarjetas)
#   Pestañas:
#     Datos del ítem  indicadores, filtros, botones Exportar a Excel y Excel de validación (las columnas
#                     con fórmula en el Excel original van como fórmulas de Excel y se comparan con el
#                     programa en la hoja VALIDACIÓN), leyenda de colores y la tabla
#                     (arriba de los encabezados, los grupos con botones + / - como en Excel; las
#                     columnas hasta la anclada no se mueven al desplazarse a la derecha;
#                     clic en un encabezado para ordenar)
#     Filtros         cuántos ítems deja cada filtro del DDMRP, filtros aplicados y la consulta SQL
#     Cálculos        todas las fórmulas (de formulas_ddmrp_v1.sql), en el orden en que se calculan
# =============================================================================
import datetime as dt
import os
import threading
import tkinter as tk
import streamlit as st # Revisar para front de python
import tkinter.font as tkfont
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import numpy as np
import pandas as pd

import ddmrp_v1_excel

# ----------------------------------------------------------------------------- diseño
TITULO_VENTANA = "DDMRP Consolidado v1"
TITULO         = "DDMRP CONSOLIDADO · LLANTAS"
AZUL_OSCURO    = "#1F3864"     # barra de título
AZUL           = "#2F5597"     # acentos (borde de indicadores, pestaña activa)
AZUL_CLARO     = "#DDEBF7"     # encabezado de la tabla
FONDO          = "#F3F5F9"     # fondo de la ventana
BLANCO         = "#FFFFFF"
GRIS_TEXTO     = "#595959"
FILA_PAR       = "#F7F9FC"     # filas sin color, alternadas
TARJETA_FONDO  = "#E2EFDA"     # tarjetas de filtros fijos
TARJETA_TEXTO  = "#375623"
LETRA          = "Segoe UI"
FUENTE         = (LETRA, 9)
FUENTE_NEGRITA = (LETRA, 9, "bold")
FUENTE_TITULO  = (LETRA, 11, "bold")
ANCHO_MAX_COL  = 380           # píxeles: ancho máximo de una columna (DESCRIPCION)
DECIMALES      = 2             # los números se muestran con 2 decimales (se ordena con el valor completo)
TODAS          = "(Todas)"
VACIO          = "(Vacío)"         # en los filtros: los ítems sin valor en esa columna
ALTO_BARRA_GRUPOS = 22         # franja de arriba de los encabezados con los botones + / - de los grupos
CARPETA_REPORTES  = Path(r"C:\Users\plituma\Documents\Scripts\DDMRP\REPORTES DDMRP")   # Exportar a Excel
NOMBRE_EXCEL      = "Reporte de Pedidos Consolidado v1 (NEUMATICOS) (TODAS) ({fecha}).xlsx"
NOMBRE_VALIDACION = "Validacion formulas Excel vs programa - DDMRP Consolidado v1 ({fecha}).xlsx"


OPCIONES_DECIMALES = ["2", "4", "Todos"]   # selector "Decimales" de la ventana


def a_texto(valor, decimales=DECIMALES):
    """Cómo se ve un valor en la tabla. decimales: 2, 4 o "Todos" (el valor completo, hasta 10 decimales)."""
    if valor is None or (isinstance(valor, float) and np.isnan(valor)) or valor is pd.NaT:
        return ""
    if isinstance(valor, (bool, np.bool_)):
        return "SI" if valor else "NO"
    if isinstance(valor, (int, float, np.integer, np.floating)):
        if str(decimales) == "Todos":
            return f"{valor:,.10f}".rstrip("0").rstrip(".")
        return f"{valor:,.{int(decimales)}f}"
    if isinstance(valor, (dt.date, dt.datetime, pd.Timestamp)):
        return valor.strftime("%Y-%m-%d")
    return str(valor).strip()


def tabla_con_barras(padre, columnas, alto=10):
    """Treeview con barras de desplazamiento vertical y horizontal."""
    marco = ttk.Frame(padre)
    tree = ttk.Treeview(marco, columns=columnas, show="headings", height=alto)
    barra_v = ttk.Scrollbar(marco, orient="vertical", command=tree.yview)
    barra_h = ttk.Scrollbar(marco, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=barra_v.set, xscrollcommand=barra_h.set)
    tree.grid(row=0, column=0, sticky="nsew")
    barra_v.grid(row=0, column=1, sticky="ns")
    barra_h.grid(row=1, column=0, sticky="ew")
    marco.rowconfigure(0, weight=1)
    marco.columnconfigure(0, weight=1)
    tree.tag_configure("par", background=FILA_PAR)
    return marco, tree


def tarjeta(padre, titulo, valor, fondo=BLANCO, color_texto="#000000", borde=AZUL):
    """Recuadro con un título chico y un valor grande. Devuelve la etiqueta del valor (para actualizarla)."""
    caja = tk.Frame(padre, background=borde)                          # borde izquierdo de color
    interior = tk.Frame(caja, background=fondo, padx=12, pady=6)
    interior.pack(side="left", fill="both", expand=True, padx=(4, 0))
    tk.Label(interior, text=titulo, background=fondo, foreground=GRIS_TEXTO, font=(LETRA, 8, "bold")).pack(anchor="w")
    etiqueta = tk.Label(interior, text=valor, background=fondo, foreground=color_texto, font=(LETRA, 14, "bold"))
    etiqueta.pack(anchor="w")
    return caja, etiqueta


class VentanaDDMRP:
    def __init__(self, df, embudo, filtros_ddmrp, sql, formulas, grupos_columnas, filtros_ventana,
                 columnas_ocultas=(), colores_fila=(), indicadores=(), columna_ancla=None, recargar=None,
                 formulas_excel=None):
        """recargar: función que vuelve a leer todo (datos del ítem y cálculos) y devuelve
        (df, embudo, sql, formulas). La usa el botón 'Actualizar datos'.
        formulas_excel: {columna: fórmula de Excel} para el botón 'Excel de validación'."""
        self.recargar = recargar
        self.formulas_excel = dict(formulas_excel or {})
        self.filtros_ddmrp = filtros_ddmrp
        self.colores_fila = list(colores_fila)
        self._cargar(df, embudo, sql, formulas, DECIMALES)
        self.filtros_ventana = [(e, c) for e, c in filtros_ventana if c in self.columnas]
        self.ocultas = [c for c in columnas_ocultas if c in self.columnas]
        self.indicadores = [i for i in indicadores if i[1] in self.columnas]
        self.grupos = []
        for g in grupos_columnas:
            cols = [c for c in g["columnas"] if c in self.columnas]
            posiciones = [self.columnas.index(c) for c in cols]
            if not cols or posiciones != list(range(posiciones[0], posiciones[0] + len(cols))):
                raise ValueError(f"Grupo '{g['nombre']}': sus columnas deben existir y estar seguidas")
            self.grupos.append({"nombre": g["nombre"], "columnas": cols, "abierto": g.get("abierto", False)})
        # columnas ancladas: desde la primera hasta columna_ancla (no se mueven con la barra horizontal)
        self.columna_ancla = columna_ancla if columna_ancla in self.columnas else None
        corte = self.columnas.index(self.columna_ancla) + 1 if self.columna_ancla else 0
        self.fijas, self.moviles = self.columnas[:corte], self.columnas[corte:]
        for g in self.grupos:
            if set(g["columnas"]) & set(self.fijas) and set(g["columnas"]) & set(self.moviles):
                raise ValueError(f"Grupo '{g['nombre']}': no puede quedar partido por la columna anclada")
        self.orden = {}                                          # columna -> True si está descendente
        self._pausa = False                                      # evita filtrar varias veces al limpiar

        self.root = tk.Tk()
        self.root.title(TITULO_VENTANA)
        self.root.geometry("1450x820")
        try:
            self.root.state("zoomed")                            # maximizada (Windows)
        except tk.TclError:
            pass
        self.root.configure(background=FONDO)
        self._estilos()
        self.fuente = tkfont.Font(family=LETRA, size=9)
        self.fuente_enc = tkfont.Font(family=LETRA, size=9, weight="bold")

        self._barra_titulo()
        pestanas = ttk.Notebook(self.root)
        pestanas.pack(fill="both", expand=True, padx=10, pady=(6, 10))
        self.tab_datos = ttk.Frame(pestanas, padding=(8, 8))
        self.tab_filtros = ttk.Frame(pestanas, padding=12)
        self.tab_calculos = ttk.Frame(pestanas, padding=12)
        pestanas.add(self.tab_datos, text="  Datos del ítem  ")
        pestanas.add(self.tab_filtros, text="  Filtros  ")
        pestanas.add(self.tab_calculos, text="  Cálculos  ")

        self._pestana_datos()
        self._pestana_filtros()
        self._pestana_calculos()
        self.filtrar()

    def _cargar(self, df, embudo, sql, formulas, decimales):
        """Guarda los datos en la ventana: valores, textos, columnas numéricas, color de cada fila y la hora."""
        self.datos = df.reset_index(drop=True)                  # valores originales (para ordenar y sumar)
        self.columnas = list(self.datos.columns)
        self.embudo, self.sql, self.formulas = embudo, sql, formulas
        self.fecha_datos = dt.datetime.now()                     # cuándo se leyeron los datos
        self._preparar_textos(decimales)                         # lo que se ve
        # columnas "numéricas": la mayoría de sus valores son números (a la derecha y se ordenan como número)
        self.numericas = [c for c in self.columnas
                          if pd.to_numeric(self.datos[c], errors="coerce").notna().mean() > 0.5
                          and not self.datos[c].map(lambda v: isinstance(v, (bool, np.bool_))).any()]
        # color de cada fila (el último que se cumple gana, como en el Excel)
        self.color_fila = pd.Series("", index=self.datos.index)
        for nombre, _, _, condicion in self.colores_fila:
            self.color_fila[condicion(self.datos).fillna(False).values] = nombre

    def _preparar_textos(self, decimales):
        """Texto de cada celda (con los decimales elegidos) y el texto para el buscador (columna por columna: rápido)."""
        textos = {}
        for col in self.datos.columns:
            serie = self.datos[col]
            if pd.api.types.is_float_dtype(serie) or pd.api.types.is_integer_dtype(serie):
                if str(decimales) == "Todos":
                    textos[col] = serie.map(lambda v: "" if v != v else f"{v:,.10f}".rstrip("0").rstrip("."))
                else:
                    formato = f"{{:,.{int(decimales)}f}}"
                    textos[col] = serie.map(lambda v: "" if v != v else formato.format(v))
            else:
                textos[col] = serie.map(lambda v: a_texto(v, decimales))
        self.textos = pd.DataFrame(textos, index=self.datos.index)
        busqueda = self.textos[self.columnas[0]]
        for col in self.columnas[1:]:
            busqueda = busqueda + " | " + self.textos[col]
        self.busqueda = busqueda.str.upper()

    def cambiar_decimales(self):
        """Selector 'Decimales': vuelve a escribir la tabla con 2, 4 o todos los decimales (no recalcula)."""
        self.root.config(cursor="watch")
        self.root.update()
        self._preparar_textos(self.decimales.get())
        self.root.config(cursor="")
        self.filtrar()

    def _estilos(self):
        estilo = ttk.Style(self.root)
        estilo.theme_use("clam")
        estilo.configure(".", background=FONDO, font=FUENTE)
        estilo.configure("TFrame", background=FONDO)
        estilo.configure("TLabel", background=FONDO)
        estilo.configure("Panel.TFrame", background=BLANCO)
        estilo.configure("Panel.TLabel", background=BLANCO, foreground=GRIS_TEXTO, font=(LETRA, 8, "bold"))
        estilo.configure("Panel.TCheckbutton", background=BLANCO)
        estilo.configure("Treeview", rowheight=22, font=FUENTE, background=BLANCO, fieldbackground=BLANCO)
        estilo.configure("Treeview.Heading", font=FUENTE_NEGRITA, background=AZUL_CLARO, foreground="#1F1F1F",
                         relief="flat", padding=(4, 4))
        estilo.map("Treeview.Heading", background=[("active", "#BDD7EE")])
        estilo.map("Treeview", background=[("selected", AZUL)], foreground=[("selected", BLANCO)])
        estilo.configure("TNotebook", background=FONDO, borderwidth=0)
        estilo.configure("TNotebook.Tab", font=FUENTE_NEGRITA, padding=(12, 6), background="#E4E8F0")
        estilo.map("TNotebook.Tab", background=[("selected", BLANCO)], foreground=[("selected", AZUL)])
        estilo.configure("Accion.TButton", font=FUENTE_NEGRITA, padding=(10, 4))
        estilo.configure("Exportar.TButton", font=FUENTE_NEGRITA, padding=(10, 4), background="#217346",
                         foreground=BLANCO)
        estilo.map("Exportar.TButton", background=[("active", "#185C37")])

    # =========================================================================
    # Barra de título
    # =========================================================================
    def _barra_titulo(self):
        barra = tk.Frame(self.root, background=AZUL_OSCURO, padx=16, pady=10)
        barra.pack(fill="x")
        izquierda = tk.Frame(barra, background=AZUL_OSCURO)
        izquierda.pack(side="left")
        tk.Label(izquierda, text=TITULO, background=AZUL_OSCURO, foreground=BLANCO,
                 font=(LETRA, 16, "bold")).pack(anchor="w")
        self.lbl_subtitulo = tk.Label(izquierda, background=AZUL_OSCURO, foreground="#BDD7EE", font=(LETRA, 9))
        self.lbl_subtitulo.pack(anchor="w")
        # fecha y hora de los datos + botón para volver a leerlos
        centro = tk.Frame(barra, background=AZUL_OSCURO)
        centro.pack(side="left", padx=(40, 0))
        caja = tk.Frame(centro, background="#2F5597", padx=12, pady=3)
        caja.pack(side="left")
        tk.Label(caja, text="DATOS AL", background="#2F5597", foreground="#BDD7EE",
                 font=(LETRA, 7, "bold")).pack(anchor="w")
        self.lbl_fecha = tk.Label(caja, background="#2F5597", foreground=BLANCO, font=(LETRA, 12, "bold"))
        self.lbl_fecha.pack(anchor="w")
        self.boton_actualizar = tk.Button(
            centro, text="⟳  Actualizar datos", command=self.actualizar, font=(LETRA, 10, "bold"),
            background="#FFC000", foreground="#1F1F1F", activebackground="#FFD966", relief="flat",
            padx=14, pady=6, cursor="hand2", state="normal" if self.recargar else "disabled")
        self.boton_actualizar.pack(side="left", padx=(10, 0))
        self._mostrar_fecha()
        # tarjetas con los filtros fijos del DDMRP (ya vienen filtrados desde la consulta)
        derecha = tk.Frame(barra, background=AZUL_OSCURO)
        derecha.pack(side="right")
        for f in reversed(self.filtros_ddmrp):
            caja = tk.Frame(derecha, background=TARJETA_FONDO, padx=10, pady=3)
            caja.pack(side="right", padx=(8, 0))
            tk.Label(caja, text="✔ " + f["tarjeta"], background=TARJETA_FONDO, foreground=TARJETA_TEXTO,
                     font=(LETRA, 7, "bold")).pack(anchor="w")
            tk.Label(caja, text=f["valor"], background=TARJETA_FONDO, foreground=TARJETA_TEXTO,
                     font=(LETRA, 10, "bold")).pack(anchor="w")
        tk.Label(derecha, text="Filtros fijos:", background=AZUL_OSCURO, foreground="#BDD7EE",
                 font=FUENTE_NEGRITA).pack(side="right", padx=(0, 4))

    def _mostrar_fecha(self):
        self.lbl_fecha.config(text=f"{self.fecha_datos:%d/%m/%Y  %H:%M:%S}")
        self.lbl_subtitulo.config(text=f"Solo lectura  ·  {len(self.datos):,} ítems  ·  {len(self.formulas)} fórmulas")

    # =========================================================================
    # Actualizar datos: vuelve a leer los datos del ítem y a hacer los cálculos
    # (también toma los cambios de formulas_ddmrp_v1.sql). Mantiene filtros, orden, grupos y decimales.
    # =========================================================================
    def actualizar(self):
        if not self.recargar or getattr(self, "_actualizando", False):
            return
        self._actualizando = True
        self.boton_actualizar.config(state="disabled", text="⟳  Actualizando...")
        self.root.config(cursor="watch")
        self.estado.config(text="Actualizando datos: leyendo el DWH y haciendo los cálculos...")
        resultado = {}

        def leer():                                              # en segundo plano: la ventana no se congela
            try:
                resultado["datos"] = self.recargar()
            except BaseException as error:                       # incluye sys.exit de errores de fórmulas
                resultado["error"] = error

        hilo = threading.Thread(target=leer, daemon=True)
        hilo.start()

        def esperar():
            if hilo.is_alive():
                self.root.after(200, esperar)
                return
            try:
                if "error" in resultado:
                    messagebox.showerror("Actualizar datos", f"No se pudo actualizar (los datos de antes siguen "
                                                             f"en pantalla):\n\n{resultado['error']}")
                    return
                df, embudo, sql, formulas = resultado["datos"]
                faltan = [c for c in self.columnas if c not in df.columns]
                if faltan:
                    messagebox.showerror("Actualizar datos", f"Faltan columnas del reporte: {faltan}")
                    return
                self.estado.config(text="Actualizando datos: preparando la tabla...")
                self.root.update()
                self._cargar(df[self.columnas], embudo, sql, formulas, self.decimales.get())
                for tab, crear in ((self.tab_filtros, self._pestana_filtros), (self.tab_calculos, self._pestana_calculos)):
                    for hijo in tab.winfo_children():
                        hijo.destroy()
                    crear()
                self._mostrar_fecha()
                self.filtrar()                                   # con los filtros y el orden que estaban
            finally:
                self._actualizando = False
                self.root.config(cursor="")
                self.boton_actualizar.config(state="normal", text="⟳  Actualizar datos")
                self._texto_estado()

        esperar()

    # =========================================================================
    # Pestaña 1: Datos del ítem
    # =========================================================================
    def _indicadores(self, padre):
        fila = ttk.Frame(padre)
        fila.pack(fill="x", pady=(0, 8))
        self.lbl_indicador = {}
        caja, self.lbl_mostrados = tarjeta(fila, "ÍTEMS MOSTRADOS", "")
        caja.pack(side="left", padx=(0, 10))
        for titulo, columna, tipo in self.indicadores:
            caja, etiqueta = tarjeta(fila, titulo.upper(), "")
            caja.pack(side="left", padx=(0, 10))
            self.lbl_indicador[(titulo, columna, tipo)] = etiqueta

    def _panel_filtros(self, padre):
        panel = tk.Frame(padre, background=BLANCO, highlightbackground="#D9DEE7", highlightthickness=1,
                         padx=12, pady=8)
        panel.pack(fill="x", pady=(0, 6))
        campos = ttk.Frame(panel, style="Panel.TFrame")
        campos.pack(side="left", fill="x")

        ttk.Label(campos, text="BUSCAR (EN TODO)", style="Panel.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 10))
        self.texto = tk.StringVar()
        self.texto.trace_add("write", lambda *_: self.filtrar())
        entrada = ttk.Entry(campos, textvariable=self.texto, width=26)
        entrada.grid(row=1, column=0, sticky="w", padx=(0, 10))
        entrada.focus()

        self.filtros = {}                                        # columna -> (StringVar, Combobox)
        for i, (etiqueta, columna) in enumerate(self.filtros_ventana, start=1):
            ttk.Label(campos, text=etiqueta.upper(), style="Panel.TLabel").grid(row=0, column=i, sticky="w", padx=(0, 10))
            variable = tk.StringVar(value=TODAS)
            ancho = max(10, min(20, max([0] + [len(v) for v in self.textos[columna]]) + 2))
            combo = ttk.Combobox(campos, textvariable=variable, width=ancho)
            combo.grid(row=1, column=i, sticky="w", padx=(0, 10))
            variable.trace_add("write", lambda *_: self.filtrar())
            self.filtros[columna] = (variable, combo)

        acciones = ttk.Frame(panel, style="Panel.TFrame")
        acciones.pack(side="right")
        botones = ttk.Frame(acciones, style="Panel.TFrame")
        botones.pack(anchor="e")
        ttk.Button(botones, text="Limpiar filtros", style="Accion.TButton", command=self.limpiar).pack(side="left")
        ttk.Button(botones, text="Exportar a Excel", style="Exportar.TButton", command=self.exportar).pack(
            side="left", padx=(8, 0))
        if self.formulas_excel:
            ttk.Button(botones, text="Excel de validación", style="Accion.TButton",
                       command=lambda: self.exportar(validacion=True)).pack(side="left", padx=(8, 0))
        opciones = ttk.Frame(acciones, style="Panel.TFrame")
        opciones.pack(anchor="e", pady=(4, 0))
        ttk.Label(opciones, text="DECIMALES", style="Panel.TLabel").pack(side="left", padx=(0, 4))
        self.decimales = tk.StringVar(value=str(DECIMALES))
        selector = ttk.Combobox(opciones, textvariable=self.decimales, values=OPCIONES_DECIMALES, width=6,
                                state="readonly")
        selector.pack(side="left", padx=(0, 12))
        selector.bind("<<ComboboxSelected>>", lambda _: self.cambiar_decimales())
        self.ver_ocultas = tk.BooleanVar(value=False)
        ttk.Checkbutton(opciones, text="Mostrar columnas ocultas", variable=self.ver_ocultas, style="Panel.TCheckbutton",
                        command=self.aplicar_columnas).pack(side="left")

    def _leyenda(self, padre):
        fila = ttk.Frame(padre)
        fila.pack(fill="x", pady=(0, 4))
        ttk.Label(fila, text="Color de fila:", font=FUENTE_NEGRITA).pack(side="left", padx=(0, 6))
        for nombre, color, explicacion, _ in self.colores_fila:
            tk.Label(fila, text="   ", background=color, relief="solid", borderwidth=1).pack(side="left")
            ttk.Label(fila, text=f" {nombre}: {explicacion}", foreground=GRIS_TEXTO).pack(side="left", padx=(0, 14))
        ttk.Label(fila, text="[+] abre un grupo de columnas · [-] lo cierra · clic en un encabezado para ordenar",
                  foreground=GRIS_TEXTO).pack(side="right")

    def _tabla_datos(self, padre):
        """Dos tablas lado a lado que se mueven juntas en vertical:
             izquierda = columnas ANCLADAS (no se mueven con la barra horizontal)
             derecha   = el resto (con barra horizontal)
           Arriba de cada una, la franja de grupos con los botones + / - como en Excel."""
        marco = ttk.Frame(padre)
        marco.pack(fill="both", expand=True)
        self.franja_izq = tk.Canvas(marco, height=ALTO_BARRA_GRUPOS, background=FONDO, highlightthickness=0, width=1)
        self.franja_der = tk.Canvas(marco, height=ALTO_BARRA_GRUPOS, background=FONDO, highlightthickness=0)
        self.tree_izq = ttk.Treeview(marco, columns=self.fijas, show="headings")
        self.tree_der = ttk.Treeview(marco, columns=self.moviles, show="headings")
        separador = tk.Frame(marco, width=3, background="#8EA9DB")          # línea del anclaje
        self.barra_v = ttk.Scrollbar(marco, orient="vertical", command=self._mover_vertical)
        self.barra_h = ttk.Scrollbar(marco, orient="horizontal", command=self.tree_der.xview)
        self.tree_izq.configure(yscrollcommand=lambda a, b: self._vertical_movido(self.tree_izq, a, b))
        self.tree_der.configure(yscrollcommand=lambda a, b: self._vertical_movido(self.tree_der, a, b),
                                xscrollcommand=self._desplazado)
        self.franja_izq.grid(row=0, column=0, sticky="ew")
        self.franja_der.grid(row=0, column=2, sticky="ew")
        self.tree_izq.grid(row=1, column=0, sticky="ns")
        separador.grid(row=1, column=1, sticky="ns")
        self.tree_der.grid(row=1, column=2, sticky="nsew")
        self.barra_v.grid(row=1, column=3, sticky="ns")
        self.barra_h.grid(row=2, column=2, sticky="ew")
        marco.rowconfigure(1, weight=1)
        marco.columnconfigure(2, weight=1)
        self.trees = [(self.tree_izq, self.fijas, self.franja_izq), (self.tree_der, self.moviles, self.franja_der)]
        for tree, _, _ in self.trees:
            tree.tag_configure("par", background=FILA_PAR)
            # la franja se vuelve a dibujar al cambiar el tamaño o al ensanchar una columna
            tree.bind("<Configure>", lambda _: self._dibujar_grupos())
            tree.bind("<B1-Motion>", lambda _: self._dibujar_grupos(), add="+")
            tree.bind("<ButtonRelease-1>", lambda _: self._dibujar_grupos(), add="+")
            tree.bind("<MouseWheel>", self._rueda)                             # las dos bajan juntas
            tree.bind("<<TreeviewSelect>>", lambda _, t=tree: self._seleccion(t))

    # --- las dos tablas se mueven y seleccionan juntas ---
    def _mover_vertical(self, *args):
        self.tree_izq.yview(*args)
        self.tree_der.yview(*args)

    def _vertical_movido(self, tree, primero, ultimo):
        self.barra_v.set(primero, ultimo)
        otro = self.tree_der if tree is self.tree_izq else self.tree_izq
        if abs(float(otro.yview()[0]) - float(primero)) > 1e-9:
            otro.yview_moveto(primero)

    def _rueda(self, evento):
        pasos = int(-evento.delta / 120) * 3
        self.tree_izq.yview_scroll(pasos, "units")
        self.tree_der.yview_scroll(pasos, "units")
        return "break"

    def _seleccion(self, tree):
        """Selecciona la misma fila en la otra tabla (solo si cambia: si no, se llamarían una a la otra sin fin)."""
        otro = self.tree_der if tree is self.tree_izq else self.tree_izq
        if tuple(otro.selection()) != tuple(tree.selection()):
            otro.selection_set(tree.selection())

    def _desplazado(self, primero, ultimo):
        self.barra_h.set(primero, ultimo)
        self._dibujar_grupos()

    def _tree_de(self, col):
        return self.tree_izq if col in self.fijas else self.tree_der

    def _dibujar_grupos(self):
        """Dibuja los grupos como en Excel, en la franja de su tabla: grupo abierto = línea sobre sus
        columnas que termina en un botón [-]; grupo cerrado = botón [+]. El botón va sobre la columna
        que sigue al grupo."""
        for tree, columnas_tabla, franja in self.trees:
            franja.delete("all")
            posicion, x = {}, 0
            for col in tree["displaycolumns"]:
                if col == "#all":
                    continue
                ancho = int(tree.column(col, "width"))
                posicion[col] = (x, x + ancho)
                x += ancho
            if tree is self.tree_izq and int(franja.cget("width")) != x:
                franja.configure(width=x)                                  # solo si cambia (evita redibujar sin fin)
            if not x:
                continue
            corrido = float(tree.xview()[0]) * x if tree is self.tree_der else 0   # cuánto se movió a la derecha
            y = ALTO_BARRA_GRUPOS // 2
            botones = []
            for i, g in enumerate(self.grupos):
                if g["columnas"][0] not in columnas_tabla:
                    continue
                ultima = self.columnas.index(g["columnas"][-1])
                siguiente = next((col for col in self.columnas[ultima + 1:] if col in posicion), None)
                propias = [col for col in g["columnas"] if col in posicion]
                if siguiente is not None:
                    xb = posicion[siguiente][0] + 10 - corrido
                elif propias:
                    xb = posicion[propias[-1]][1] - 10 - corrido
                else:
                    xb = x - 10 - corrido
                if g["abierto"] and propias:
                    x0 = posicion[propias[0]][0] + 3 - corrido
                    franja.create_line(x0, y, xb - 7, y, fill="#7F7F7F", width=1)
                    franja.create_line(x0, y, x0, y + 6, fill="#7F7F7F", width=1)
                botones.append((xb, "-" if g["abierto"] else "+", i, g["nombre"]))
            for xb, signo, i, nombre in botones:                          # botones encima de las líneas
                etiqueta = f"grupo{i}"
                franja.create_rectangle(xb - 7, y - 7, xb + 7, y + 7, fill=BLANCO, outline="#7F7F7F", tags=(etiqueta,))
                franja.create_text(xb, y, text=signo, font=(LETRA, 9, "bold"), fill="#404040", tags=(etiqueta,))
                franja.tag_bind(etiqueta, "<Button-1>", lambda _, g=self.grupos[i]: self.abrir_cerrar(g))
                franja.tag_bind(etiqueta, "<Enter>", lambda _, n=nombre: self.estado.config(
                    text=f"Grupo de columnas: {n}  (clic para abrir / cerrar)"))
                franja.tag_bind(etiqueta, "<Leave>", lambda _: self._texto_estado())

    def _pestana_datos(self):
        self._indicadores(self.tab_datos)
        self._panel_filtros(self.tab_datos)
        self._leyenda(self.tab_datos)

        self._tabla_datos(self.tab_datos)
        for tree, _, _ in self.trees:
            for nombre, color, _, _ in self.colores_fila:
                tree.tag_configure(nombre, background=color, foreground="#000000")
        for col in self.columnas:
            tree = self._tree_de(col)
            mas_largo = max([""] + list(self.textos[col]), key=len)
            ancho = max(self.fuente_enc.measure(col), self.fuente.measure(mas_largo)) + 24
            tree.heading(col, text=col, command=lambda c=col: self.ordenar(c))
            tree.column(col, width=min(ancho, ANCHO_MAX_COL), minwidth=40, stretch=False,
                        anchor="e" if col in self.numericas else "w")
        self.aplicar_columnas()

        self.estado = ttk.Label(self.tab_datos, padding=(2, 6, 2, 0), foreground=GRIS_TEXTO, anchor="w")
        self.estado.pack(fill="x")

    # =========================================================================
    # Pestaña 2: Filtros
    # =========================================================================
    def _pestana_filtros(self):
        t = self.tab_filtros

        ttk.Label(t, text="Filtros del DDMRP (en la consulta a core.dim_item)", font=FUENTE_TITULO).pack(anchor="w")
        ttk.Label(t, text="Se aplican uno tras otro, en este orden. 'Quedan' = ítems que siguen después del filtro.",
                  foreground=GRIS_TEXTO).pack(anchor="w", pady=(0, 4))
        cols = ("#", "FILTRO", "CONDICIÓN (SQL)", "DESCRIPCIÓN", "QUEDAN", "QUITA")
        marco, tree = tabla_con_barras(t, cols, alto=len(self.filtros_ddmrp) + 1)
        marco.pack(fill="x")
        for col, ancho, lado in zip(cols, (40, 170, 360, 260, 100, 100), ("center", "w", "w", "w", "e", "e")):
            tree.heading(col, text=col)
            tree.column(col, width=ancho, anchor=lado, stretch=False)
        tree.insert("", "end", values=("", "(sin filtro)", "core.dim_item completo", "", f"{self.embudo[0]:,}", ""))
        for i, (f, n) in enumerate(zip(self.filtros_ddmrp, self.embudo[1:]), start=1):
            tree.insert("", "end", values=(i, f["tarjeta"], f["sql"], f["descripcion"], f"{n:,}",
                                           f"{self.embudo[i - 1] - n:,}"), tags=("par",) if i % 2 else ())

        ttk.Label(t, text="Filtros aplicados en la pestaña 'Datos del ítem'", font=FUENTE_TITULO).pack(
            anchor="w", pady=(18, 4))
        cuadro = ttk.Frame(t)
        cuadro.pack(anchor="w")
        self.lbl_filtro = {}
        nombres = (["Buscar"] + [e for e, _ in self.filtros_ventana]
                   + ["Orden", "Grupos cerrados", "Columnas ocultas", "Ítems mostrados"])
        for fila, nombre in enumerate(nombres):
            ttk.Label(cuadro, text=nombre + ":", font=FUENTE_NEGRITA).grid(row=fila, column=0, sticky="w", padx=(0, 10))
            self.lbl_filtro[nombre] = ttk.Label(cuadro, text="", wraplength=1150, justify="left")
            self.lbl_filtro[nombre].grid(row=fila, column=1, sticky="w")

        titulo_sql = ttk.Frame(t)
        titulo_sql.pack(fill="x", pady=(18, 4))
        ttk.Label(titulo_sql, text="Consulta SQL que se ejecuta (datos de origen + todas las fórmulas; solo lectura)",
                  font=FUENTE_TITULO).pack(side="left")
        ttk.Button(titulo_sql, text="Copiar consulta (para pgAdmin)", style="Accion.TButton",
                   command=self.copiar_consulta).pack(side="right")
        marco_sql = ttk.Frame(t)
        marco_sql.pack(fill="both", expand=True)
        caja = tk.Text(marco_sql, height=14, font=("Consolas", 9), background=BLANCO, relief="solid",
                       borderwidth=1, wrap="none")
        barra = ttk.Scrollbar(marco_sql, orient="vertical", command=caja.yview)
        caja.configure(yscrollcommand=barra.set)
        caja.insert("1.0", self.sql)
        caja.configure(state="disabled")
        caja.pack(side="left", fill="both", expand=True)
        barra.pack(side="right", fill="y")

    # =========================================================================
    # Pestaña 3: Cálculos
    # =========================================================================
    def _pestana_calculos(self):
        t = self.tab_calculos
        ttk.Label(t, text="Fórmulas, en el orden en que se calculan  (se cambian en formulas_ddmrp_v1.sql)",
                  font=FUENTE_TITULO).pack(anchor="w")
        ttk.Label(t, text="Cada paso usa las columnas de los pasos anteriores   ·   Las columnas que empiezan con _ son "
                          "auxiliares (no se muestran)   ·   Selecciona una fila para ver la fórmula completa.",
                  foreground=GRIS_TEXTO).pack(anchor="w", pady=(0, 6))
        cols = ("#", "PASO", "COLUMNA", "FÓRMULA (SQL)", "DESCRIPCIÓN")
        marco, tree = tabla_con_barras(t, cols, alto=18)
        marco.pack(fill="both", expand=True)
        for col, ancho in zip(cols, (40, 260, 330, 620, 600)):
            tree.heading(col, text=col)
            tree.column(col, width=ancho, anchor="center" if col == "#" else "w", stretch=False)
        tree.tag_configure("auxiliar", foreground="#7F7F7F")
        for i, c in enumerate(self.formulas, start=1):
            una_linea = " ".join(c["sql"].split())
            etiquetas = ["auxiliar"] if c["columna"].startswith("_") else []
            if i % 2 == 0:
                etiquetas.append("par")
            tree.insert("", "end", iid=str(i - 1), values=(i, c["paso"], c["columna"], una_linea, c["descripcion"]),
                        tags=tuple(etiquetas))

        detalle = tk.Text(t, height=12, wrap="none", font=("Consolas", 9), background=BLANCO, relief="solid",
                          borderwidth=1)
        detalle.pack(fill="x", pady=(8, 0))

        def ver_detalle(_):
            sel = tree.selection()
            if not sel:
                return
            c = self.formulas[int(sel[0])]
            detalle.configure(state="normal")
            detalle.delete("1.0", "end")
            detalle.insert("end", f"-- PASO {c['paso']}   (formulas_ddmrp_v1.sql, línea {c['linea']})\n"
                                  f"-- {c['descripcion']}\n{c['sql']}\n    AS \"{c['columna']}\"")
            detalle.configure(state="disabled")

        tree.bind("<<TreeviewSelect>>", ver_detalle)

    def copiar_consulta(self):
        self.root.clipboard_clear()
        self.root.clipboard_append("SET jit = off;   -- más rápido (solo esta sesión)\n\n" + self.sql)
        messagebox.showinfo("Consulta SQL", "Consulta copiada. Pégala en pgAdmin para ejecutarla (solo lectura).")

    # =========================================================================
    # Acciones
    # =========================================================================
    def abrir_cerrar(self, grupo):
        """Clic en el encabezado ⊞ / ⊟ de un grupo: lo abre o lo cierra."""
        grupo["abierto"] = not grupo["abierto"]
        self.aplicar_columnas()

    def aplicar_columnas(self):
        """Columnas visibles: las de un grupo cerrado no se muestran; las ocultas solo con 'Mostrar columnas ocultas'."""
        cerradas = {c for g in self.grupos if not g["abierto"] for c in g["columnas"]}
        ocultas = set() if self.ver_ocultas.get() else set(self.ocultas)
        for tree, columnas_tabla, _ in self.trees:
            tree["displaycolumns"] = [c for c in columnas_tabla if c not in cerradas and c not in ocultas]
        self.tree_der.update_idletasks()
        self._dibujar_grupos()
        if hasattr(self, "lbl_filtro"):
            self._actualizar_resumen()

    def exportar(self, validacion=False, ruta=None):
        """Exporta a Excel lo que se ve (filas filtradas, en el mismo orden) con el formato del Excel final.
        validacion=True: Excel de validación (columnas con fórmulas de Excel + hojas VALIDACIÓN y VALORES PROGRAMA)."""
        titulo = "Excel de validación" if validacion else "Exportar a Excel"
        hoy = dt.date.today().strftime("%d-%m-%Y")
        carpeta = CARPETA_REPORTES / hoy
        if ruta is None:
            ruta = filedialog.asksaveasfilename(
                title=titulo, defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
                initialdir=str(carpeta if carpeta.exists() else CARPETA_REPORTES if CARPETA_REPORTES.exists() else Path.home()),
                initialfile=(NOMBRE_VALIDACION if validacion else NOMBRE_EXCEL).format(fecha=hoy))
        if not ruta:
            return
        self.root.config(cursor="watch")
        self.estado.config(text=f"Exportando {len(self.indices):,} ítems a Excel...")
        self.root.update()
        try:
            ddmrp_v1_excel.exportar(
                ruta, self.datos.loc[self.indices], self.color_fila.loc[self.indices].tolist(), self.colores_fila,
                self.grupos, [] if self.ver_ocultas.get() else self.ocultas, self.columna_ancla, self.fecha_datos,
                formulas_excel=self.formulas_excel if validacion else None)
        except PermissionError:
            messagebox.showerror(titulo, f"No se pudo guardar (¿está abierto en Excel?):\n{ruta}")
            return
        except Exception as error:
            messagebox.showerror(titulo, f"No se pudo exportar:\n{error}")
            return
        finally:
            self.root.config(cursor="")
            self._texto_estado()
        extra = ("\n\nEn la hoja VALIDACIÓN: 'OK' = la fórmula de Excel da lo mismo que el programa, "
                 "'DIF' (rojo) = diferente. La fila 1 dice cuántas diferencias hay por columna." if validacion else "")
        if messagebox.askyesno(titulo, f"Se exportaron {len(self.indices):,} ítems a:\n{ruta}{extra}\n\n¿Abrir el archivo?"):
            os.startfile(ruta)

    @staticmethod
    def coincide(serie, valor):
        """Exacto si lo escrito es un valor de la columna, si no 'contiene'. Vacío o (Todas) = sin filtro.
        (Vacío) = los ítems que no tienen valor en esa columna."""
        valor = valor.strip().upper()
        if not valor or valor == TODAS.upper():
            return pd.Series(True, index=serie.index)
        valores = serie.str.upper()
        if valor == VACIO.upper():
            return valores.str.strip() == ""
        if (valores == valor).any():
            return valores == valor
        return valores.str.contains(valor, regex=False)

    def filtrar(self):
        if self._pausa:
            return
        textos = self.textos
        mascaras = {col: self.coincide(textos[col], var.get()) for col, (var, _) in self.filtros.items()}
        buscado = self.texto.get().strip().upper()
        busqueda = (self.busqueda.str.contains(buscado, regex=False) if buscado
                    else pd.Series(True, index=textos.index))

        # cada lista desplegable muestra solo los valores que quedan con los DEMÁS filtros
        for col, (_, combo) in self.filtros.items():
            otros = busqueda.copy()
            for c, m in mascaras.items():
                if c != col:
                    otros &= m
            valores = sorted(textos.loc[otros, col].unique())
            combo["values"] = [TODAS] + [v for v in valores if v.strip()] + ([VACIO] if "" in valores else [])

        total = busqueda.copy()
        for m in mascaras.values():
            total &= m
        self.indices = list(textos.index[total])
        self.aplicar_orden()
        self.pintar()

    def aplicar_orden(self):
        """Ordena las filas visibles por la columna elegida (números como número, textos como texto)."""
        for col, descendente in self.orden.items():
            if col in self.numericas:
                valores = pd.to_numeric(self.datos.loc[self.indices, col], errors="coerce")
            else:
                valores = self.textos.loc[self.indices, col]
            self.indices = list(valores.sort_values(ascending=not descendente, kind="stable",
                                                    na_position="last").index)

    def ordenar(self, col):
        descendente = not self.orden.get(col, True)
        self.orden = {col: descendente}
        for c in self.columnas:
            flecha = (" ▼" if descendente else " ▲") if c == col else ""
            self._tree_de(c).heading(c, text=c + flecha)
        self.aplicar_orden()
        self.pintar()

    def pintar(self):
        colores = self.color_fila.loc[self.indices].tolist()
        for tree, columnas_tabla, _ in self.trees:
            tree.delete(*tree.get_children())
            filas = self.textos.loc[self.indices, columnas_tabla].values.tolist()
            for i, (idx, fila, color) in enumerate(zip(self.indices, filas, colores)):
                etiqueta = (color,) if color else (("par",) if i % 2 else ())
                tree.insert("", "end", iid=str(idx), values=fila, tags=etiqueta)   # mismo iid en las dos tablas
        # indicadores
        self.lbl_mostrados.config(text=f"{len(self.indices):,} de {len(self.textos):,}")
        for (titulo, columna, tipo), etiqueta in self.lbl_indicador.items():
            valores = pd.to_numeric(self.datos.loc[self.indices, columna], errors="coerce")
            etiqueta.config(text=f"{(valores > 0).sum():,}" if tipo == "items" else f"{valores.sum():,.0f}")
        self._texto_estado()
        self._actualizar_resumen()

    def _texto_estado(self):
        self.estado.config(text=f"Mostrando {len(self.indices):,} de {len(self.textos):,} ítems   ·   "
                                f"'Exportar a Excel' guarda lo que se ve, con los filtros y el orden actuales")

    def _actualizar_resumen(self):
        """Pestaña Filtros: lo que está aplicado en la pestaña Datos del ítem."""
        if not hasattr(self, "indices"):
            return
        buscado = self.texto.get().strip()
        self.lbl_filtro["Buscar"].config(text=f"'{buscado}'" if buscado else "(nada)")
        for etiqueta, columna in self.filtros_ventana:
            valor = self.filtros[columna][0].get().strip()
            self.lbl_filtro[etiqueta].config(text=valor if valor else TODAS)
        orden = ", ".join(f"{c} ({'mayor a menor' if d else 'menor a mayor'})" for c, d in self.orden.items())
        self.lbl_filtro["Orden"].config(text=orden or "EMPRESA, CODIGO_ITEM (por defecto)")
        cerrados = ", ".join(g["nombre"] for g in self.grupos if not g["abierto"])
        self.lbl_filtro["Grupos cerrados"].config(text=cerrados or "(ninguno)")
        ocultas = "se muestran" if self.ver_ocultas.get() else (", ".join(self.ocultas) or "(ninguna)")
        self.lbl_filtro["Columnas ocultas"].config(text=ocultas)
        self.lbl_filtro["Ítems mostrados"].config(text=f"{len(self.indices):,} de {len(self.textos):,}")

    def limpiar(self):
        self._pausa = True
        for variable, _ in self.filtros.values():
            variable.set(TODAS)
        self.texto.set("")
        self._pausa = False
        self.filtrar()

    def abrir(self):
        self.root.mainloop()
