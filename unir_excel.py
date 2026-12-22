#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Unir tablas Excel
=================
Aplicación de escritorio para cargar dos o más hojas Excel (o CSV), emparejar
sus columnas aunque tengan nombres distintos y generar un nuevo Excel con la
unión.

Dos formas de unir:
  * Apilar filas: pone las filas de todas las tablas una debajo de otra.
    Tú decides qué columna de cada tabla va a cada columna del resultado
    (la app propone un emparejamiento automático por nombre parecido).
  * Cruzar por columna clave: junta las tablas lado a lado usando una
    columna común (ID, DNI, código...), como un BUSCARV / JOIN.

Requisitos:  pip install pandas openpyxl      (y xlrd si usas .xls antiguos)
Ejecutar:    python unir_excel.py
"""

import os
import re
import subprocess
import sys
import unicodedata
from difflib import SequenceMatcher

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    import pandas as pd
except ImportError:  # pragma: no cover
    tk.Tk().withdraw()
    messagebox.showerror("Falta pandas", "Instala las dependencias con:\n\npip install pandas openpyxl")
    sys.exit(1)

NINGUNA = "(ninguna)"
MAX_FILAS_VISTA = 500

TIPOS_CRUCE = {
    "Solo filas cuya clave aparece en todas las tablas": "inner",
    "Todas las filas de la primera tabla (base)": "left",
    "Todas las filas de todas las tablas": "outer",
}


# ═════════════════════════════════════════════════════════════════════════════
#  LÓGICA (independiente de la interfaz)
# ═════════════════════════════════════════════════════════════════════════════

class Fuente:
    """Una tabla cargada: un archivo + una hoja."""

    def __init__(self, ruta, hoja, df, alias):
        self.ruta = ruta
        self.hoja = hoja
        self.df = df
        self.alias = alias


def normalizar(texto):
    """'Nº Cliente ' -> 'nocliente' (minúsculas, sin acentos ni símbolos)."""
    texto = unicodedata.normalize("NFKD", str(texto))
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return re.sub(r"[^a-z0-9]", "", texto.lower())


def similitud(a, b):
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    r = SequenceMatcher(None, a, b).ratio()
    # "cliente" dentro de "nombrecliente" también cuenta como parecido
    if min(len(a), len(b)) >= 4 and (a in b or b in a):
        r = max(r, 0.85)
    return r


def limpiar_tabla(df):
    """Quita filas/columnas vacías y deja nombres de columna como texto."""
    df = df.dropna(how="all").dropna(axis=1, how="all")
    filas_excel = [int(i) for i in df.index]
    nombres, vistos = [], {}
    for i, c in enumerate(df.columns):
        nombre = str(c).strip()
        if not nombre or nombre.lower() == "nan" or nombre.startswith("Unnamed:"):
            nombre = f"Columna {i + 1}"
        if nombre in vistos:  # nombres repetidos -> "Precio (2)"
            vistos[nombre] += 1
            nombre = f"{nombre} ({vistos[nombre]})"
        else:
            vistos[nombre] = 1
        nombres.append(nombre)
    df.columns = nombres
    df = df.reset_index(drop=True)
    df.attrs["filas_excel"] = filas_excel  # nº de fila en el archivo original
    return df


def leer_tabla(ruta, hoja, fila_encabezado=1):
    """Lee una hoja Excel (o un CSV) usando la fila indicada como encabezados."""
    cabecera = max(0, int(fila_encabezado) - 1)
    if ruta.lower().endswith(".csv"):
        df = None
        for codif in ("utf-8-sig", "latin-1"):
            try:
                df = pd.read_csv(ruta, header=cabecera, sep=None, engine="python", encoding=codif)
                break
            except UnicodeDecodeError:
                continue
        if df is None:
            raise ValueError("No se pudo leer el CSV (codificación desconocida).")
    else:
        # dtype=object respeta el valor tal cual está en Excel
        # (p. ej. un código "00123" escrito como texto no pierde los ceros)
        df = pd.read_excel(ruta, sheet_name=hoja, header=cabecera, dtype=object)
    # índice = nº de fila en el archivo (encabezado en la fila cabecera+1)
    df.index = range(cabecera + 2, cabecera + 2 + len(df))
    df = limpiar_tabla(df)
    filas = df.attrs["filas_excel"]
    df = df.infer_objects()
    df.attrs["filas_excel"] = filas
    return df


def nombres_hojas(ruta):
    if ruta.lower().endswith(".csv"):
        return [None]
    with pd.ExcelFile(ruta) as xls:
        return list(xls.sheet_names)


def sugerir_mapeo(fuentes, base=None, umbral=0.8):
    """
    Agrupa columnas de distintas tablas que parecen la misma.
    Devuelve [(nombre_destino, {alias: columna}), ...].
    Si se pasa `base` (un mapeo existente), lo conserva y solo encaja en él
    las tablas que aún no aparecen.
    """
    grupos = []
    for destino, cols in (base or []):
        grupos.append({
            "destino": destino,
            "cols": dict(cols),
            "norms": {normalizar(destino)} | {normalizar(c) for c in cols.values()},
        })
    ya_mapeadas = {a for g in grupos for a in g["cols"]}

    for f in fuentes:
        if f.alias in ya_mapeadas:
            continue
        pendientes = list(f.df.columns)

        # 1.ª pasada: coincidencias exactas (normalizadas)
        for col in list(pendientes):
            n = normalizar(col)
            for g in grupos:
                if f.alias not in g["cols"] and n in g["norms"]:
                    g["cols"][f.alias] = col
                    g["norms"].add(n)
                    pendientes.remove(col)
                    break

        # 2.ª pasada: nombres parecidos (la mejor pareja primero)
        candidatos = []
        for col in pendientes:
            n = normalizar(col)
            for gi, g in enumerate(grupos):
                if f.alias in g["cols"]:
                    continue
                r = max(similitud(n, gn) for gn in g["norms"])
                if r >= umbral:
                    candidatos.append((r, col, gi))
        candidatos.sort(key=lambda x: -x[0])
        usados_col, usados_grupo = set(), set()
        for r, col, gi in candidatos:
            if col in usados_col or gi in usados_grupo:
                continue
            grupos[gi]["cols"][f.alias] = col
            grupos[gi]["norms"].add(normalizar(col))
            usados_col.add(col)
            usados_grupo.add(gi)

        # El resto, columnas nuevas
        for col in pendientes:
            if col not in usados_col:
                grupos.append({"destino": col, "cols": {f.alias: col}, "norms": {normalizar(col)}})

    return [(g["destino"], g["cols"]) for g in grupos if g["cols"]]


def validar_mapeo(mapeo):
    vistos = set()
    for destino, cols in mapeo:
        if not destino.strip():
            raise ValueError("Hay una columna del resultado sin nombre.")
        clave = destino.strip().lower()
        if clave in vistos:
            raise ValueError(f"La columna «{destino}» aparece dos veces en el resultado.")
        vistos.add(clave)
    if not mapeo:
        raise ValueError("No hay ninguna columna para el resultado.")


def unir_apilando(fuentes, mapeo, con_origen=True):
    """Pone las filas de todas las tablas una debajo de otra."""
    mapeo = [(d.strip(), c) for d, c in mapeo if any(c.values())]
    validar_mapeo(mapeo)
    partes = []
    for f in fuentes:
        n = len(f.df)
        parte = pd.DataFrame(index=range(n))
        if con_origen:
            parte["Origen"] = f.alias
        for destino, cols in mapeo:
            col = cols.get(f.alias)
            if col and col in f.df.columns:
                parte[destino] = f.df[col].reset_index(drop=True).astype(object)
            else:
                parte[destino] = pd.Series([None] * n, dtype=object)
        partes.append(parte)
    resultado = pd.concat(partes, ignore_index=True)
    return resultado.infer_objects()


def _clave_como_texto(serie):
    def conv(v):
        if pd.isna(v):
            return None
        if isinstance(v, float) and v.is_integer():
            v = int(v)  # 123.0 -> "123"
        texto = str(v).strip()
        return texto if texto else None
    return serie.map(conv).astype(object)


def unir_por_clave(fuentes, claves, como="inner", clave_texto=True):
    """
    Cruza las tablas por una columna clave (la primera tabla es la base).
    `claves` = {alias: nombre_columna_clave}. Devuelve (df, avisos).
    """
    if len(fuentes) < 2:
        raise ValueError("Para cruzar hacen falta al menos dos tablas.")
    avisos = []
    nombre_clave = claves[fuentes[0].alias]
    K = "__clave__"
    resultado = None
    for f in fuentes:
        k = claves.get(f.alias)
        if not k or k not in f.df.columns:
            raise ValueError(f"Elige la columna clave de «{f.alias}».")
        df = f.df.rename(columns={k: K}).copy()
        if clave_texto:
            df[K] = _clave_como_texto(df[K])
        vacias = int(df[K].isna().sum())
        if vacias:
            avisos.append(f"«{f.alias}»: {vacias} fila(s) sin clave se han ignorado.")
            df = df[df[K].notna()]
        repetidas = int(df[K].duplicated().sum())
        if repetidas:
            avisos.append(f"«{f.alias}»: {repetidas} clave(s) repetida(s); esas filas se multiplicarán al cruzar.")
        if resultado is None:
            resultado = df
            continue
        renombres = {c: f"{c} ({f.alias})" for c in df.columns if c != K and c in resultado.columns}
        df = df.rename(columns=renombres)
        try:
            resultado = resultado.merge(df, on=K, how=como)
        except ValueError as e:
            raise ValueError(
                "Las columnas clave tienen tipos incompatibles. "
                "Activa «Comparar claves como texto».\n\n" + str(e))
    resultado = resultado.rename(columns={K: nombre_clave})
    columnas = [nombre_clave] + [c for c in resultado.columns if c != nombre_clave]
    return resultado[columnas].reset_index(drop=True), avisos


def exportar_excel(df, ruta, info=None, hoja="Unión"):
    """Guarda el resultado con formato: cabecera destacada, filtros y anchos."""
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    def formatear(ws, datos):
        cab_fuente = Font(bold=True, color="FFFFFF")
        cab_relleno = PatternFill("solid", fgColor="1F4E78")
        for celda in ws[1]:
            celda.font = cab_fuente
            celda.fill = cab_relleno
            celda.alignment = Alignment(vertical="center", wrap_text=True)
        ws.freeze_panes = "A2"
        if ws.max_row >= 1 and ws.max_column >= 1:
            ws.auto_filter.ref = ws.dimensions
        muestra = datos.head(500)
        for i, col in enumerate(datos.columns, start=1):
            largo = max([len(str(col))] + [len(str(v)) for v in muestra[col] if pd.notna(v)])
            ws.column_dimensions[get_column_letter(i)].width = min(max(10, largo + 2), 60)

    with pd.ExcelWriter(ruta, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name=hoja)
        formatear(w.sheets[hoja], df)
        if info is not None:
            info.to_excel(w, index=False, sheet_name="Tablas de origen")
            formatear(w.sheets["Tablas de origen"], info)


# ═════════════════════════════════════════════════════════════════════════════
#  INTERFAZ GRÁFICA
# ═════════════════════════════════════════════════════════════════════════════

def rellenar_tabla(tree, df, max_filas=MAX_FILAS_VISTA):
    """Muestra un DataFrame en un ttk.Treeview."""
    tree.delete(*tree.get_children())
    ids = [f"c{i}" for i in range(len(df.columns))]
    tree["columns"] = ids
    tree["show"] = "headings"
    vista = df.head(max_filas)
    for cid, nombre in zip(ids, df.columns):
        largo = max([len(str(nombre))] + [len(str(v)) for v in vista[nombre].head(50)])
        tree.heading(cid, text=str(nombre))
        tree.column(cid, width=min(max(70, largo * 8), 280), stretch=False, anchor="w")
    for fila in vista.itertuples(index=False):
        tree.insert("", "end", values=["" if pd.isna(v) else str(v) for v in fila])


def crear_tabla_con_barras(padre, altura=8):
    marco = ttk.Frame(padre)
    tree = ttk.Treeview(marco, show="headings", height=altura)
    vs = ttk.Scrollbar(marco, orient="vertical", command=tree.yview)
    hs = ttk.Scrollbar(marco, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
    tree.grid(row=0, column=0, sticky="nsew")
    vs.grid(row=0, column=1, sticky="ns")
    hs.grid(row=1, column=0, sticky="ew")
    marco.rowconfigure(0, weight=1)
    marco.columnconfigure(0, weight=1)
    return marco, tree


class MarcoDesplazable(ttk.Frame):
    """Frame con barras de desplazamiento (para la cuadrícula de columnas)."""

    def __init__(self, padre, **kw):
        super().__init__(padre, **kw)
        fondo = ttk.Style().lookup("TFrame", "background") or "#f0f0f0"
        self.canvas = tk.Canvas(self, highlightthickness=0, borderwidth=0, background=fondo)
        vs = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        hs = ttk.Scrollbar(self, orient="horizontal", command=self.canvas.xview)
        self.interior = ttk.Frame(self.canvas)
        self.interior.bind("<Configure>",
                           lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.create_window((0, 0), window=self.interior, anchor="nw")
        self.canvas.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        self.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)
        self.canvas.bind("<Enter>", lambda e: self._rueda(True))
        self.canvas.bind("<Leave>", lambda e: self._rueda(False))

    def _rueda(self, activar):
        if activar:
            self.canvas.bind_all("<MouseWheel>", self._mover)
            self.canvas.bind_all("<Button-4>", lambda e: self.canvas.yview_scroll(-1, "units"))
            self.canvas.bind_all("<Button-5>", lambda e: self.canvas.yview_scroll(1, "units"))
        else:
            for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
                self.canvas.unbind_all(ev)

    def _mover(self, e):
        paso = -1 if e.delta > 0 else 1
        self.canvas.yview_scroll(paso, "units")

    def limpiar(self):
        for w in self.interior.winfo_children():
            w.destroy()


class DialogoHojas(tk.Toplevel):
    """Pregunta qué hojas de un libro cargar."""

    def __init__(self, padre, ruta, hojas):
        super().__init__(padre)
        self.title("Elegir hojas")
        self.resizable(False, False)
        self.transient(padre)
        self.resultado = []
        ttk.Label(self, text=f"«{os.path.basename(ruta)}» tiene varias hojas.\n"
                             "Selecciona las que quieras cargar:",
                  padding=10).pack(anchor="w")
        self.lista = tk.Listbox(self, selectmode="multiple", height=min(12, len(hojas)),
                                exportselection=False, width=40)
        for h in hojas:
            self.lista.insert("end", h)
        self.lista.selection_set(0, "end")
        self.lista.pack(padx=10, fill="x")
        botones = ttk.Frame(self, padding=10)
        botones.pack(fill="x")
        ttk.Button(botones, text="Todas", command=lambda: self.lista.selection_set(0, "end")).pack(side="left")
        ttk.Button(botones, text="Ninguna", command=lambda: self.lista.selection_clear(0, "end")).pack(side="left", padx=4)
        ttk.Button(botones, text="Cancelar", command=self.destroy).pack(side="right")
        ttk.Button(botones, text="Aceptar", command=self._aceptar).pack(side="right", padx=4)
        self.hojas = hojas
        self.bind("<Return>", lambda e: self._aceptar())
        self.bind("<Escape>", lambda e: self.destroy())
        self.grab_set()
        self.wait_window()

    def _aceptar(self):
        self.resultado = [self.hojas[i] for i in self.lista.curselection()]
        self.destroy()


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Unir tablas Excel")
        self.geometry("1150x800")
        self.minsize(900, 600)
        estilo = ttk.Style(self)
        if "clam" in estilo.theme_names():
            estilo.theme_use("clam")
        estilo.configure("Titulo.TLabel", font=("TkDefaultFont", 9, "bold"))
        estilo.configure("Accion.TButton", font=("TkDefaultFont", 10, "bold"))

        self.fuentes = []
        self.filas_mapeo = []
        self.vars_clave = {}
        self.resultado = None

        self.fila_encabezado = tk.IntVar(value=1)
        self.con_origen = tk.BooleanVar(value=True)
        self.quitar_duplicados = tk.BooleanVar(value=False)
        self.clave_texto = tk.BooleanVar(value=True)
        self.tipo_cruce = tk.StringVar(value=list(TIPOS_CRUCE)[1])
        self.estado = tk.StringVar(value="Empieza añadiendo dos o más archivos Excel.")

        self._construir_ui()

    # ── construcción de la interfaz ─────────────────────────────────────────
    def _construir_ui(self):
        # 1. Tablas de origen
        m1 = ttk.LabelFrame(self, text=" 1. Tablas de origen ", padding=8)
        m1.pack(fill="x", padx=10, pady=(10, 5))
        barra = ttk.Frame(m1)
        barra.pack(fill="x", pady=(0, 6))
        ttk.Button(barra, text="➕ Añadir archivos…", command=self._añadir_archivos).pack(side="left")
        ttk.Button(barra, text="Quitar", command=self._quitar).pack(side="left", padx=(6, 0))
        ttk.Button(barra, text="▲", width=3, command=lambda: self._mover(-1)).pack(side="left", padx=(6, 0))
        ttk.Button(barra, text="▼", width=3, command=lambda: self._mover(1)).pack(side="left", padx=(2, 0))
        ttk.Button(barra, text="Ver datos", command=self._ver_datos).pack(side="left", padx=(6, 0))
        ttk.Spinbox(barra, from_=1, to=100, width=4, textvariable=self.fila_encabezado).pack(side="right")
        ttk.Label(barra, text="Fila de encabezados al cargar:").pack(side="right", padx=4)

        cols = ("alias", "archivo", "hoja", "filas", "columnas")
        marco_t = ttk.Frame(m1)
        marco_t.pack(fill="x")
        self.tree_fuentes = ttk.Treeview(marco_t, columns=cols, show="headings", height=4, selectmode="browse")
        for c, t, w in zip(cols, ("Tabla", "Archivo", "Hoja", "Filas", "Columnas"), (220, 380, 140, 70, 70)):
            self.tree_fuentes.heading(c, text=t)
            self.tree_fuentes.column(c, width=w, stretch=(c == "archivo"),
                                     anchor="e" if c in ("filas", "columnas") else "w")
        vs = ttk.Scrollbar(marco_t, orient="vertical", command=self.tree_fuentes.yview)
        self.tree_fuentes.configure(yscrollcommand=vs.set)
        self.tree_fuentes.pack(side="left", fill="x", expand=True)
        vs.pack(side="right", fill="y")
        self.tree_fuentes.bind("<Double-1>", lambda e: self._ver_datos())

        # Paneles 2 y 3 redimensionables
        panel = ttk.PanedWindow(self, orient="vertical")
        panel.pack(fill="both", expand=True, padx=10, pady=5)

        # 2. Cómo unir
        m2 = ttk.LabelFrame(panel, text=" 2. Cómo unir ", padding=8)
        panel.add(m2, weight=3)
        self.nb = ttk.Notebook(m2)
        self.nb.pack(fill="both", expand=True)

        tab_a = ttk.Frame(self.nb, padding=8)
        self.nb.add(tab_a, text="  Apilar filas (una tabla debajo de otra)  ")
        ttk.Label(tab_a, wraplength=1000, justify="left",
                  text="Cada fila de abajo es una columna del resultado. Elige qué columna de cada tabla "
                       "va en ella (o «(ninguna)»). Puedes renombrar las columnas del resultado.").pack(anchor="w")
        barra_a = ttk.Frame(tab_a)
        barra_a.pack(fill="x", pady=6)
        ttk.Button(barra_a, text="🪄 Sugerir emparejamiento", command=self._sugerir).pack(side="left")
        ttk.Button(barra_a, text="➕ Añadir columna", command=lambda: self._añadir_fila_mapeo()).pack(side="left", padx=6)
        ttk.Checkbutton(barra_a, text="Añadir columna «Origen» con el nombre de la tabla",
                        variable=self.con_origen).pack(side="left", padx=12)
        self.grid_mapeo = MarcoDesplazable(tab_a)
        self.grid_mapeo.pack(fill="both", expand=True)

        tab_c = ttk.Frame(self.nb, padding=8)
        self.nb.add(tab_c, text="  Cruzar por columna clave (como BUSCARV)  ")
        ttk.Label(tab_c, wraplength=1000, justify="left",
                  text="Junta las tablas lado a lado usando una columna que identifica cada fila "
                       "(ID, DNI, código…). La primera tabla de la lista es la base; usa ▲▼ para cambiarla.").pack(anchor="w")
        self.marco_claves = ttk.Frame(tab_c, padding=(0, 8))
        self.marco_claves.pack(fill="x")
        op = ttk.Frame(tab_c)
        op.pack(fill="x", pady=4)
        ttk.Label(op, text="¿Qué filas conservar?", style="Titulo.TLabel").pack(anchor="w")
        for texto in TIPOS_CRUCE:
            ttk.Radiobutton(op, text=texto, value=texto, variable=self.tipo_cruce).pack(anchor="w", padx=10)
        ttk.Checkbutton(tab_c, variable=self.clave_texto,
                        text="Comparar claves como texto (recomendado: «123», 123 y 123.0 se consideran iguales)"
                        ).pack(anchor="w", pady=(8, 0))

        # 3. Resultado
        m3 = ttk.LabelFrame(panel, text=" 3. Resultado ", padding=8)
        panel.add(m3, weight=2)
        barra_r = ttk.Frame(m3)
        barra_r.pack(fill="x", pady=(0, 6))
        ttk.Button(barra_r, text="👁 Vista previa", command=self._vista_previa).pack(side="left")
        ttk.Button(barra_r, text="💾 Exportar a Excel…", style="Accion.TButton",
                   command=self._exportar).pack(side="left", padx=6)
        ttk.Checkbutton(barra_r, text="Eliminar filas duplicadas",
                        variable=self.quitar_duplicados).pack(side="left", padx=12)
        marco_res, self.tree_res = crear_tabla_con_barras(m3, altura=8)
        marco_res.pack(fill="both", expand=True)

        ttk.Label(self, textvariable=self.estado, relief="sunken", anchor="w",
                  padding=(8, 3)).pack(fill="x", side="bottom")

        self._construir_grid_mapeo([])
        self._construir_claves()

    # ── gestión de tablas de origen ─────────────────────────────────────────
    def _alias_unico(self, base):
        existentes = {f.alias for f in self.fuentes}
        alias, n = base, 2
        while alias in existentes:
            alias = f"{base} ({n})"
            n += 1
        return alias

    def _añadir_archivos(self):
        rutas = filedialog.askopenfilenames(
            title="Elige uno o varios archivos",
            filetypes=[("Excel", "*.xlsx *.xlsm *.xls"), ("CSV", "*.csv"), ("Todos", "*.*")])
        if not rutas:
            return
        try:
            fila = int(self.fila_encabezado.get())
        except (tk.TclError, ValueError):
            fila = 1
        nuevas = []
        for ruta in rutas:
            try:
                hojas = nombres_hojas(ruta)
                if len(hojas) > 1:
                    hojas = DialogoHojas(self, ruta, hojas).resultado
                base = os.path.splitext(os.path.basename(ruta))[0]
                varias = len(hojas) > 1 or len(nombres_hojas(ruta)) > 1
                for h in hojas:
                    df = leer_tabla(ruta, h, fila)
                    if df.empty:
                        messagebox.showwarning("Hoja vacía", f"«{base}» / «{h}» no tiene datos; se omite.")
                        continue
                    alias = self._alias_unico(f"{base} · {h}" if varias and h else base)
                    f = Fuente(ruta, h, df, alias)
                    self.fuentes.append(f)
                    nuevas.append(f)
            except ImportError as e:
                messagebox.showerror("Falta una librería",
                                     f"No se pudo abrir «{os.path.basename(ruta)}».\n\n{e}\n\n"
                                     "Para archivos .xls instala: pip install xlrd")
            except Exception as e:
                messagebox.showerror("Error al leer", f"No se pudo leer «{os.path.basename(ruta)}»:\n\n{e}")
        if nuevas:
            self._fuentes_cambiadas()
            self.estado.set(f"{len(nuevas)} tabla(s) añadida(s). Total: {len(self.fuentes)}.")

    def _seleccion(self):
        sel = self.tree_fuentes.selection()
        if not sel:
            if len(self.fuentes) == 1:
                return 0
            messagebox.showinfo("Selecciona una tabla", "Selecciona primero una tabla de la lista.")
            return None
        return self.tree_fuentes.index(sel[0])

    def _quitar(self):
        i = self._seleccion()
        if i is None:
            return
        self.fuentes.pop(i)
        self._fuentes_cambiadas()

    def _mover(self, paso):
        i = self._seleccion()
        if i is None:
            return
        j = i + paso
        if 0 <= j < len(self.fuentes):
            self.fuentes[i], self.fuentes[j] = self.fuentes[j], self.fuentes[i]
            self._fuentes_cambiadas()
            self.tree_fuentes.selection_set(self.tree_fuentes.get_children()[j])

    def _ver_datos(self):
        i = self._seleccion()
        if i is None:
            return
        f = self.fuentes[i]
        v = tk.Toplevel(self)
        v.title(f"Datos de «{f.alias}»")
        v.geometry("900x450")
        ttk.Label(v, padding=6, text=f"{len(f.df)} filas × {len(f.df.columns)} columnas"
                  + (f"  (se muestran las primeras {MAX_FILAS_VISTA})" if len(f.df) > MAX_FILAS_VISTA else "")
                  ).pack(anchor="w")
        marco, tree = crear_tabla_con_barras(v, altura=15)
        marco.pack(fill="both", expand=True, padx=6, pady=(0, 6))
        rellenar_tabla(tree, f.df)

    def _fuentes_cambiadas(self):
        """Refresca la lista y conserva lo que el usuario ya había emparejado."""
        self.tree_fuentes.delete(*self.tree_fuentes.get_children())
        for f in self.fuentes:
            self.tree_fuentes.insert("", "end", values=(
                f.alias, f.ruta, f.hoja or "—", len(f.df), len(f.df.columns)))
        aliases = {f.alias for f in self.fuentes}
        base = []
        for destino, cols in self._mapeo_actual():
            cols = {a: c for a, c in cols.items() if a in aliases}
            if cols:
                base.append((destino, cols))
        self._construir_grid_mapeo(sugerir_mapeo(self.fuentes, base=base))
        self._construir_claves()
        self._limpiar_resultado()

    # ── pestaña «Apilar» ────────────────────────────────────────────────────
    def _construir_grid_mapeo(self, mapeo):
        self.grid_mapeo.limpiar()
        self.filas_mapeo = []
        self._sig_fila = 1
        interior = self.grid_mapeo.interior
        if not self.fuentes:
            ttk.Label(interior, text="Añade archivos para ver sus columnas aquí.",
                      foreground="gray").grid(row=0, column=0, padx=4, pady=10)
            return
        ttk.Label(interior, text="Columna del resultado", style="Titulo.TLabel").grid(
            row=0, column=0, sticky="w", padx=4, pady=(0, 4))
        for j, f in enumerate(self.fuentes):
            ttk.Label(interior, text=f.alias, style="Titulo.TLabel").grid(
                row=0, column=j + 1, sticky="w", padx=4, pady=(0, 4))
        for destino, cols in mapeo:
            self._añadir_fila_mapeo(destino, cols)

    def _añadir_fila_mapeo(self, destino="", cols=None):
        if not self.fuentes:
            return
        cols = cols or {}
        interior = self.grid_mapeo.interior
        r = self._sig_fila
        self._sig_fila += 1
        var_dest = tk.StringVar(value=destino)
        widgets = [ttk.Entry(interior, textvariable=var_dest, width=28)]
        widgets[0].grid(row=r, column=0, sticky="we", padx=4, pady=2)
        vars_cols = {}
        for j, f in enumerate(self.fuentes):
            var = tk.StringVar(value=cols.get(f.alias) or NINGUNA)
            cb = ttk.Combobox(interior, textvariable=var, state="readonly", width=24,
                              values=[NINGUNA] + list(f.df.columns))
            cb.grid(row=r, column=j + 1, sticky="we", padx=4, pady=2)
            vars_cols[f.alias] = var
            widgets.append(cb)
        fila = {"destino": var_dest, "cols": vars_cols, "widgets": widgets}
        btn = ttk.Button(interior, text="✕", width=3, command=lambda: self._quitar_fila_mapeo(fila))
        btn.grid(row=r, column=len(self.fuentes) + 1, padx=4)
        widgets.append(btn)
        self.filas_mapeo.append(fila)
        if not destino:
            widgets[0].focus_set()

    def _quitar_fila_mapeo(self, fila):
        for w in fila["widgets"]:
            w.destroy()
        self.filas_mapeo.remove(fila)

    def _mapeo_actual(self):
        mapeo = []
        for fila in self.filas_mapeo:
            cols = {a: v.get() for a, v in fila["cols"].items() if v.get() and v.get() != NINGUNA}
            mapeo.append((fila["destino"].get(), cols))
        return mapeo

    def _sugerir(self):
        if self.filas_mapeo and not messagebox.askyesno(
                "Sugerir emparejamiento", "Se descartarán los cambios hechos a mano en las columnas. ¿Continuar?"):
            return
        self._construir_grid_mapeo(sugerir_mapeo(self.fuentes))
        self.estado.set("Emparejamiento automático aplicado. Revísalo antes de exportar.")

    # ── pestaña «Cruzar» ────────────────────────────────────────────────────
    def _construir_claves(self):
        previas = {a: v.get() for a, v in self.vars_clave.items()}
        for w in self.marco_claves.winfo_children():
            w.destroy()
        self.vars_clave = {}
        if not self.fuentes:
            ttk.Label(self.marco_claves, text="Añade archivos para elegir la columna clave.",
                      foreground="gray").grid(row=0, column=0)
            return
        ttk.Label(self.marco_claves, text="Tabla", style="Titulo.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(self.marco_claves, text="Columna clave", style="Titulo.TLabel").grid(row=0, column=1, sticky="w", padx=8)

        # Columna clave sugerida: la que más tablas comparten (por nombre)
        conteo = {}
        for f in self.fuentes:
            for c in {normalizar(c) for c in f.df.columns}:
                conteo[c] = conteo.get(c, 0) + 1
        comunes = sorted((n for n, k in conteo.items() if k == len(self.fuentes)),
                         key=lambda n: (not any(t in n for t in ("id", "cod", "dni", "nif", "ref", "clave")), n))
        sugerida = comunes[0] if comunes else None

        for i, f in enumerate(self.fuentes, start=1):
            ttk.Label(self.marco_claves, text=f"{i}. {f.alias}" + ("   (base)" if i == 1 else "")).grid(
                row=i, column=0, sticky="w", pady=2)
            valores = list(f.df.columns)
            valor = previas.get(f.alias)
            if valor not in valores:
                valor = next((c for c in valores if normalizar(c) == sugerida), valores[0])
            var = tk.StringVar(value=valor)
            ttk.Combobox(self.marco_claves, textvariable=var, values=valores, state="readonly",
                         width=30).grid(row=i, column=1, sticky="w", padx=8, pady=2)
            self.vars_clave[f.alias] = var

    # ── resultado ───────────────────────────────────────────────────────────
    def _limpiar_resultado(self):
        self.resultado = None
        self.tree_res.delete(*self.tree_res.get_children())
        self.tree_res["columns"] = ()

    def _calcular(self):
        """Genera la unión según la pestaña activa. Devuelve el DataFrame o None."""
        if len(self.fuentes) < 2:
            messagebox.showinfo("Faltan tablas", "Añade al menos dos tablas para unirlas.")
            return None
        avisos = []
        try:
            if self.nb.index("current") == 0:
                df = unir_apilando(self.fuentes, self._mapeo_actual(), self.con_origen.get())
                modo = "Apilado"
            else:
                claves = {a: v.get() for a, v in self.vars_clave.items()}
                df, avisos = unir_por_clave(self.fuentes, claves, TIPOS_CRUCE[self.tipo_cruce.get()],
                                            self.clave_texto.get())
                modo = "Cruce por clave"
            quitadas = 0
            if self.quitar_duplicados.get():
                antes = len(df)
                df = df.drop_duplicates().reset_index(drop=True)
                quitadas = antes - len(df)
        except ValueError as e:
            messagebox.showerror("No se puede unir", str(e))
            return None
        except Exception as e:
            messagebox.showerror("Error inesperado", f"{type(e).__name__}: {e}")
            return None

        self.resultado = df
        rellenar_tabla(self.tree_res, df)
        texto = f"{modo}: {len(df)} filas × {len(df.columns)} columnas."
        if quitadas:
            texto += f" Se eliminaron {quitadas} filas duplicadas."
        if len(df) > MAX_FILAS_VISTA:
            texto += f" (Vista previa: primeras {MAX_FILAS_VISTA} filas.)"
        self.estado.set(texto)
        if avisos:
            messagebox.showwarning("Revisa estos avisos", "\n\n".join(avisos))
        return df

    def _vista_previa(self):
        self._calcular()

    def _exportar(self):
        df = self._calcular()
        if df is None:
            return
        ruta = filedialog.asksaveasfilename(
            title="Guardar resultado", defaultextension=".xlsx",
            initialfile="union.xlsx", filetypes=[("Libro de Excel", "*.xlsx")])
        if not ruta:
            return
        info = pd.DataFrame([{
            "Tabla": f.alias, "Archivo": f.ruta, "Hoja": f.hoja or "", "Filas": len(f.df),
            "Columnas": len(f.df.columns)} for f in self.fuentes])
        try:
            exportar_excel(df, ruta, info)
        except PermissionError:
            messagebox.showerror("No se pudo guardar",
                                 "El archivo está abierto en otro programa (¿Excel?). Ciérralo y vuelve a intentarlo.")
            return
        except Exception as e:
            messagebox.showerror("No se pudo guardar", str(e))
            return
        self.estado.set(f"Guardado: {ruta}  ({len(df)} filas)")
        if messagebox.askyesno("Listo", f"Se ha guardado el archivo:\n{ruta}\n\n¿Quieres abrirlo ahora?"):
            abrir_archivo(ruta)


def abrir_archivo(ruta):
    try:
        if sys.platform.startswith("win"):
            os.startfile(ruta)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", ruta])
        else:
            subprocess.Popen(["xdg-open", ruta])
    except Exception:
        pass



# Comparador de filas completas (sin columna clave)
#
# Regla de colores:
#   * Idéntica a una fila de la base           -> se omite.
#   * MODIFICADA (amarillo): pequeña modificación de una fila de la base:
#     al menos la mitad de sus campos coincide (un campo igual vale 1 punto,
#     uno casi igual vale 0,5) y como mínimo un campo es idéntico.
#   * NUEVA (verde): no se parece lo suficiente a ninguna fila de la base,
#     o es una copia repetida de una fila que ya existía.
UMBRAL_CASI_IGUAL = 0.85    # similitud de texto para "casi igual" ("Pérez" ~ "Peres")
UMBRAL_MODIFICADA = 0.5     # parte mínima de la fila que debe coincidir
MAX_CANDIDATAS = 50         # filas de la base que se puntúan por cada fila pendiente


def _texto_celda(v):
    if pd.isna(v):
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _puntuar(fila, anterior):
    """Devuelve (iguales, puntos, columnas_útiles) comparando dos filas."""
    iguales, puntos, utiles = 0, 0.0, 0
    for x, y in zip(fila, anterior):
        if not x and not y:
            continue  # dos celdas vacías no cuentan como coincidencia
        utiles += 1
        if x == y:
            iguales += 1
            puntos += 1
        elif x and y and SequenceMatcher(None, x.casefold(), y.casefold()).ratio() >= UMBRAL_CASI_IGUAL:
            puntos += 0.5
    return iguales, puntos, utiles


def _es_pequena_modificacion(fila, anterior):
    iguales, puntos, utiles = _puntuar(fila, anterior)
    if not utiles:
        return False, 0.0
    ok = puntos / utiles >= UMBRAL_MODIFICADA and (iguales >= 1 or utiles == 1)
    return ok, puntos / utiles


def comparar_filas(fuentes):
    from collections import Counter, defaultdict
    if len(fuentes) < 2:
        raise ValueError("Carga una tabla base y al menos una tabla adicional.")
    base = fuentes[0]
    bcols = {normalizar(c): c for c in base.df.columns}
    orden = list(bcols)
    antiguos = [tuple(map(_texto_celda, r)) for r in
                base.df[[bcols[c] for c in orden]].itertuples(index=False, name=None)]
    conjunto_antiguos = set(antiguos)

    # Índice (columna, valor) -> filas de la base, para no comparar todo con todo
    indice = defaultdict(list)
    for j, fila in enumerate(antiguos):
        for k, v in enumerate(fila):
            if v:
                indice[(k, v)].append(j)

    salida = []
    for f in fuentes[1:]:
        fcols = {normalizar(c): c for c in f.df.columns}
        if set(bcols) != set(fcols) or len(bcols) != len(base.df.columns) or len(fcols) != len(f.df.columns):
            raise ValueError(f"Las columnas de «{f.alias}» no coinciden con las de la base "
                             f"(«{base.alias}»). Deben llamarse igual, aunque estén en otro orden.")
        actuales = [tuple(map(_texto_celda, r)) for r in
                    f.df[[fcols[c] for c in orden]].itertuples(index=False, name=None)]
        filas_excel = f.df.attrs.get("filas_excel") or list(range(2, len(f.df) + 2))

        # 1) Filas idénticas: se consumen y no aparecen en el resultado
        libres = defaultdict(list)
        for j, fila in enumerate(antiguos):
            libres[fila].append(j)
        usadas = set()
        pendientes = []
        for numero, fila in zip(filas_excel, actuales):
            if libres[fila]:
                usadas.add(libres[fila].pop())
            else:
                pendientes.append((numero, fila))

        # 2) Para cada fila pendiente, filas parecidas de la base
        candidatos = []          # (puntuación, i_pendiente, j_base)
        mejor_de = {}            # i -> (puntuación, j) entre TODAS las filas de la base
        for i, (_, fila) in enumerate(pendientes):
            if fila in conjunto_antiguos:
                continue         # copia repetida de una fila existente -> NUEVA
            golpes = Counter(j for k, v in enumerate(fila) if v for j in indice.get((k, v), ()))
            if golpes:
                posibles = [j for j, _ in golpes.most_common(MAX_CANDIDATAS)]
            elif len(orden) == 1:
                posibles = range(len(antiguos))  # tabla de una sola columna
            else:
                posibles = []
            for j in posibles:
                ok, punt = _es_pequena_modificacion(fila, antiguos[j])
                if ok:
                    candidatos.append((punt, i, j))
                    if i not in mejor_de or punt > mejor_de[i][0]:
                        mejor_de[i] = (punt, j)

        # 3) Emparejar primero con filas de la base aún libres (la mejor pareja gana)
        candidatos.sort(reverse=True)
        parejas = {}
        for _, i, j in candidatos:
            if i not in parejas and j not in usadas:
                parejas[i] = j
                usadas.add(j)

        for i, (numero, fila) in enumerate(pendientes):
            j = parejas.get(i, mejor_de.get(i, (None, None))[1])
            if j is not None:
                anterior = antiguos[j]
                estado = "MODIFICADA"
                detalle = " | ".join(f"{bcols[c]}: {x or '(vacío)'} -> {y or '(vacío)'}"
                                     for c, x, y in zip(orden, anterior, fila) if x != y)
            elif fila in conjunto_antiguos:
                estado, detalle = "NUEVA", "Fila repetida: ya existe una idéntica en la base"
            else:
                estado, detalle = "NUEVA", "No se parece a ninguna fila de la base"
            registro = {"Estado": estado, "Archivo": f.alias, "Fila Excel": numero, "Detalle": detalle}
            registro.update({bcols[c]: v for c, v in zip(orden, fila)})
            salida.append(registro)
    return pd.DataFrame(salida, columns=["Estado", "Archivo", "Fila Excel", "Detalle"] + list(base.df.columns))

_original_ui = App._construir_ui
def _ui_comparar(self):
    _original_ui(self)
    tab = ttk.Frame(self.nb, padding=8)
    self.nb.add(tab, text="Comparar filas completas")
    ttk.Label(tab, text="La primera tabla es la base. Se compara cada fila completa, sin claves. "
              "Verde: fila nueva (no se parece a ninguna de la base). "
              "Amarillo: pequeña modificación (coincide al menos la mitad de sus campos). "
              "Las filas idénticas se omiten.",
              wraplength=900).pack(anchor="w", pady=10)
    ttk.Button(tab, text="Comparar filas", command=self._comparar_filas).pack(anchor="w", pady=5)
    ttk.Button(tab, text="Exportar comparación coloreada", command=self._exportar_filas).pack(anchor="w", pady=5)

def _comparar_filas(self):
    try:
        df = comparar_filas(self.fuentes)
    except Exception as e:
        messagebox.showerror("Error de comparación", str(e))
        return None
    self.comparacion = df
    rellenar_tabla(self.tree_res, df)
    for estado, color in (("NUEVA", "#C6EFCE"), ("MODIFICADA", "#FFF2CC")):
        self.tree_res.tag_configure(estado, background=color)
    for item, estado in zip(self.tree_res.get_children(), df["Estado"].head(MAX_FILAS_VISTA)):
        self.tree_res.item(item, tags=(estado,))
    self.estado.set(f"Comparación: {(df['Estado']=='NUEVA').sum()} nuevas, {(df['Estado']=='MODIFICADA').sum()} modificadas. Idénticas omitidas.")
    return df

def _exportar_filas(self):
    df = self._comparar_filas()
    if df is None: return
    ruta = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="comparacion_filas.xlsx", filetypes=[("Excel", "*.xlsx")])
    if not ruta: return
    try:
        from openpyxl import load_workbook
        from openpyxl.styles import PatternFill
        exportar_excel(df, ruta, hoja="Comparación")
        libro = load_workbook(ruta)
        hoja = libro["Comparación"]
        hoja.column_dimensions["D"].width = 85
        for fila in hoja.iter_rows(min_row=2):
            color = "C6EFCE" if fila[0].value == "NUEVA" else "FFF2CC"
            for celda in fila: celda.fill = PatternFill("solid", fgColor=color)
        libro.save(ruta)
        messagebox.showinfo("Guardado", ruta)
    except Exception as e:
        messagebox.showerror("Error", str(e))

App._construir_ui = _ui_comparar
App._comparar_filas = _comparar_filas
App._exportar_filas = _exportar_filas

if __name__ == "__main__":
    App().mainloop()
