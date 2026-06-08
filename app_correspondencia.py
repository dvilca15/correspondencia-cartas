"""
=============================================================
  SISTEMA DE CORRESPONDENCIA - Generador de Cartas en Word
  Versión 1.0  |  Requiere: openpyxl, python-docx
=============================================================
  Instalación de dependencias:
      pip install openpyxl python-docx

  Uso:
      python app_correspondencia.py
=============================================================
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import os
import re
import copy
from pathlib import Path
from datetime import datetime

import openpyxl
from docx import Document
from docx.oxml.ns import qn


# ─────────────────────────────────────────────────────────────
#  LÓGICA DE NEGOCIO
# ─────────────────────────────────────────────────────────────

def leer_excel(ruta_excel: str) -> tuple[list[str], list[dict]]:
    """Lee el Excel y devuelve (columnas, lista_de_filas_como_dict)."""
    wb = openpyxl.load_workbook(ruta_excel, data_only=True)
    ws = wb.active
    filas = list(ws.iter_rows(values_only=True))
    if not filas:
        raise ValueError("El Excel está vacío.")
    columnas = [str(c).strip().upper() if c else f"COL{i}" for i, c in enumerate(filas[0])]
    datos = []
    for fila in filas[1:]:
        if all(v is None for v in fila):
            continue
        datos.append({columnas[i]: (str(v).strip() if v is not None else "") for i, v in enumerate(fila)})
    return columnas, datos


def detectar_marcadores(ruta_plantilla: str) -> list[str]:
    """Extrae todos los marcadores {{CAMPO}} del documento Word."""
    doc = Document(ruta_plantilla)
    texto_completo = ""
    for para in doc.paragraphs:
        texto_completo += para.text + "\n"
    for tabla in doc.tables:
        for fila in tabla.rows:
            for celda in fila.cells:
                texto_completo += celda.text + "\n"
    return list(set(re.findall(r"\{\{(\w+)\}\}", texto_completo)))


def _reemplazar_en_parrafo(para, datos: dict):
    """Reemplaza marcadores {{CAMPO}} en un párrafo preservando formato."""
    # Reconstruimos el texto completo del párrafo para detectar marcadores
    # que pueden estar divididos entre varios runs
    texto_original = para.text
    if "{{" not in texto_original:
        return

    # Construir texto reemplazado
    texto_nuevo = texto_original
    for campo, valor in datos.items():
        texto_nuevo = texto_nuevo.replace(f"{{{{{campo}}}}}", valor)

    # Si el texto no cambió, salir
    if texto_nuevo == texto_original:
        return

    # Aplicar el texto reemplazado al primer run y limpiar el resto
    runs = para.runs
    if not runs:
        return

    # Estrategia: fusionar todos los runs en el primero y limpiar los demás
    primer_run = runs[0]
    primer_run.text = texto_nuevo
    for run in runs[1:]:
        run.text = ""


def generar_cartas(
    ruta_plantilla: str,
    ruta_excel: str,
    carpeta_salida: str,
    prefijo: str,
    un_solo_doc: bool,
    campo_nombre_archivo: str,
    callback_log=None,
    callback_progreso=None
):
    """Genera las cartas Word a partir de la plantilla y los datos."""

    def log(msg):
        if callback_log:
            callback_log(msg)

    _, datos = leer_excel(ruta_excel)
    total = len(datos)

    if total == 0:
        raise ValueError("No se encontraron filas de datos en el Excel.")

    os.makedirs(carpeta_salida, exist_ok=True)

    if un_solo_doc:
        # ── Modo: un solo documento con todas las cartas ──
        doc_base = Document(ruta_plantilla)
        doc_combined = Document()

        # Copiar estilos del doc_base al combinado
        doc_combined._body.clear_content()

        for idx, fila in enumerate(datos, 1):
            nombre_archivo = fila.get(campo_nombre_archivo, f"fila_{idx}") if campo_nombre_archivo else f"fila_{idx}"
            log(f"  Procesando {idx}/{total}: {nombre_archivo}")

            doc_temp = Document(ruta_plantilla)
            for para in doc_temp.paragraphs:
                _reemplazar_en_parrafo(para, fila)
            for tabla in doc_temp.tables:
                for row in tabla.rows:
                    for cell in row.cells:
                        for para in cell.paragraphs:
                            _reemplazar_en_parrafo(para, fila)

            # Agregar contenido al doc combinado
            from docx.oxml import OxmlElement
            for element in doc_temp.element.body:
                doc_combined.element.body.append(copy.deepcopy(element))

            # Salto de página entre cartas (excepto la última)
            if idx < total:
                p = OxmlElement('w:p')
                r = OxmlElement('w:r')
                br = OxmlElement('w:br')
                br.set(qn('w:type'), 'page')
                r.append(br)
                p.append(r)
                doc_combined.element.body.append(p)

            if callback_progreso:
                callback_progreso(idx, total)

        nombre_out = f"{prefijo}_TODAS_LAS_CARTAS_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
        ruta_out = os.path.join(carpeta_salida, nombre_out)
        doc_combined.save(ruta_out)
        log(f"\n✅ Documento combinado guardado: {nombre_out}")
        return [ruta_out]

    else:
        # ── Modo: un archivo por carta ──
        archivos_generados = []
        for idx, fila in enumerate(datos, 1):
            nombre_base = fila.get(campo_nombre_archivo, f"fila_{idx}") if campo_nombre_archivo else f"fila_{idx}"
            # Limpiar caracteres inválidos para nombre de archivo
            nombre_base = re.sub(r'[\\/*?:"<>|]', '_', nombre_base)
            nombre_archivo = f"{prefijo}_{idx:03d}_{nombre_base}.docx"
            ruta_out = os.path.join(carpeta_salida, nombre_archivo)

            doc = Document(ruta_plantilla)
            for para in doc.paragraphs:
                _reemplazar_en_parrafo(para, fila)
            for tabla in doc.tables:
                for row in tabla.rows:
                    for cell in row.cells:
                        for para in cell.paragraphs:
                            _reemplazar_en_parrafo(para, fila)

            doc.save(ruta_out)
            archivos_generados.append(ruta_out)
            log(f"  ✓ {nombre_archivo}")

            if callback_progreso:
                callback_progreso(idx, total)

        return archivos_generados


# ─────────────────────────────────────────────────────────────
#  INTERFAZ GRÁFICA
# ─────────────────────────────────────────────────────────────

AZUL_OSCURO  = "#1F4E79"
AZUL_MEDIO   = "#2E75B6"
AZUL_CLARO   = "#D6E4F0"
BLANCO       = "#FFFFFF"
GRIS_CLARO   = "#F5F5F5"
GRIS_TEXTO   = "#444444"
VERDE        = "#28A745"
ROJO         = "#DC3545"
NARANJA      = "#FD7E14"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Sistema de Correspondencia — Generador de Cartas Word")
        self.geometry("820x700")
        self.resizable(True, True)
        self.configure(bg=GRIS_CLARO)
        self.minsize(700, 580)

        # Variables
        self.var_excel     = tk.StringVar()
        self.var_plantilla = tk.StringVar()
        self.var_salida    = tk.StringVar(value=str(Path.home() / "Cartas_Generadas"))
        self.var_prefijo   = tk.StringVar(value="CARTA")
        self.var_un_doc    = tk.BooleanVar(value=False)
        self.var_campo_nom = tk.StringVar()

        self._columnas = []
        self._marcadores = []

        self._build_ui()

    # ── Construcción de UI ──────────────────────────────────

    def _build_ui(self):
        # Encabezado
        header = tk.Frame(self, bg=AZUL_OSCURO, height=64)
        header.pack(fill=tk.X)
        header.pack_propagate(False)
        tk.Label(header, text="📄  Sistema de Correspondencia", font=("Arial", 16, "bold"),
                 bg=AZUL_OSCURO, fg=BLANCO).pack(side=tk.LEFT, padx=20, pady=16)
        tk.Label(header, text="Generador masivo de cartas Word", font=("Arial", 10),
                 bg=AZUL_OSCURO, fg="#A8C8E8").pack(side=tk.LEFT, pady=16)

        # Contenido principal con scroll
        canvas = tk.Canvas(self, bg=GRIS_CLARO, highlightthickness=0)
        scrollbar = ttk.Scrollbar(self, orient="vertical", command=canvas.yview)
        self.frame_main = tk.Frame(canvas, bg=GRIS_CLARO)
        self.frame_main.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=self.frame_main, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        pad = {"padx": 24, "pady": 0}

        # ── Sección 1: Archivos ──
        self._seccion("1.  ARCHIVOS DE ENTRADA", self.frame_main)

        self._fila_archivo(self.frame_main,
            "Archivo Excel (datos):", self.var_excel,
            "📊", self._elegir_excel, "*.xlsx *.xls")

        self._fila_archivo(self.frame_main,
            "Plantilla Word (.docx):", self.var_plantilla,
            "📝", self._elegir_plantilla, "*.docx")

        # ── Sección 2: Salida ──
        self._seccion("2.  CONFIGURACIÓN DE SALIDA", self.frame_main)

        self._fila_archivo(self.frame_main,
            "Carpeta de destino:", self.var_salida,
            "📁", self._elegir_carpeta, None)

        fr_prefijo = tk.Frame(self.frame_main, bg=GRIS_CLARO)
        fr_prefijo.pack(fill=tk.X, **pad, pady=(4, 0))
        tk.Label(fr_prefijo, text="Prefijo del nombre de archivo:", width=30,
                 anchor="w", bg=GRIS_CLARO, fg=GRIS_TEXTO, font=("Arial", 10)).pack(side=tk.LEFT)
        tk.Entry(fr_prefijo, textvariable=self.var_prefijo, width=20,
                 font=("Arial", 10), relief=tk.SOLID, bd=1).pack(side=tk.LEFT, padx=(8, 0))

        fr_modo = tk.Frame(self.frame_main, bg=GRIS_CLARO)
        fr_modo.pack(fill=tk.X, **pad, pady=(8, 0))
        tk.Label(fr_modo, text="Modo de generación:", width=30,
                 anchor="w", bg=GRIS_CLARO, fg=GRIS_TEXTO, font=("Arial", 10)).pack(side=tk.LEFT)
        tk.Radiobutton(fr_modo, text="Un archivo por carta", variable=self.var_un_doc,
                       value=False, bg=GRIS_CLARO, font=("Arial", 10)).pack(side=tk.LEFT)
        tk.Radiobutton(fr_modo, text="Todo en un solo documento", variable=self.var_un_doc,
                       value=True, bg=GRIS_CLARO, font=("Arial", 10)).pack(side=tk.LEFT, padx=(16, 0))

        # ── Sección 3: Columnas y marcadores ──
        self._seccion("3.  COLUMNAS / MARCADORES DETECTADOS", self.frame_main)

        fr_info = tk.Frame(self.frame_main, bg=GRIS_CLARO)
        fr_info.pack(fill=tk.X, **pad, pady=(4, 0))

        # Panel columnas Excel
        tk.Label(fr_info, text="Columnas en Excel:", bg=GRIS_CLARO,
                 fg=AZUL_OSCURO, font=("Arial", 10, "bold")).grid(row=0, column=0, sticky="w", pady=(0, 4))
        self.lbl_columnas = tk.Label(fr_info, text="(carga el Excel para ver)",
                                     bg=BLANCO, fg=GRIS_TEXTO, font=("Arial", 9),
                                     relief=tk.SOLID, bd=1, wraplength=340,
                                     justify=tk.LEFT, anchor="nw", padx=8, pady=6)
        self.lbl_columnas.grid(row=1, column=0, sticky="nsew", padx=(0, 16))

        # Panel marcadores Word
        tk.Label(fr_info, text="Marcadores en plantilla {{...}}:", bg=GRIS_CLARO,
                 fg=AZUL_OSCURO, font=("Arial", 10, "bold")).grid(row=0, column=1, sticky="w", pady=(0, 4))
        self.lbl_marcadores = tk.Label(fr_info, text="(carga la plantilla para ver)",
                                        bg=BLANCO, fg=GRIS_TEXTO, font=("Arial", 9),
                                        relief=tk.SOLID, bd=1, wraplength=340,
                                        justify=tk.LEFT, anchor="nw", padx=8, pady=6)
        self.lbl_marcadores.grid(row=1, column=1, sticky="nsew")
        fr_info.columnconfigure(0, weight=1)
        fr_info.columnconfigure(1, weight=1)

        # Validación cruzada
        self.lbl_validacion = tk.Label(self.frame_main, text="",
                                        bg=GRIS_CLARO, font=("Arial", 9, "italic"))
        self.lbl_validacion.pack(fill=tk.X, **pad, pady=(6, 0))

        # Campo para nombre de archivo
        fr_campo = tk.Frame(self.frame_main, bg=GRIS_CLARO)
        fr_campo.pack(fill=tk.X, **pad, pady=(8, 0))
        tk.Label(fr_campo, text="Columna para nombrar archivos:", width=32,
                 anchor="w", bg=GRIS_CLARO, fg=GRIS_TEXTO, font=("Arial", 10)).pack(side=tk.LEFT)
        self.combo_campo = ttk.Combobox(fr_campo, textvariable=self.var_campo_nom,
                                         width=22, state="readonly", font=("Arial", 10))
        self.combo_campo.pack(side=tk.LEFT, padx=(8, 0))

        # ── Sección 4: Log y progreso ──
        self._seccion("4.  PROCESO", self.frame_main)

        self.progress = ttk.Progressbar(self.frame_main, orient="horizontal",
                                         mode="determinate", length=400)
        self.progress.pack(fill=tk.X, **pad, pady=(4, 8))

        self.lbl_estado = tk.Label(self.frame_main, text="Listo para generar cartas.",
                                    bg=GRIS_CLARO, fg=GRIS_TEXTO, font=("Arial", 9, "italic"))
        self.lbl_estado.pack(**pad, anchor="w")

        self.log_box = scrolledtext.ScrolledText(
            self.frame_main, height=8, font=("Consolas", 9),
            bg="#1E1E2E", fg="#A6E3A1", relief=tk.SOLID, bd=1,
            state=tk.DISABLED
        )
        self.log_box.pack(fill=tk.BOTH, expand=True, **pad, pady=(4, 12))

        # ── Botones ──
        fr_btn = tk.Frame(self.frame_main, bg=GRIS_CLARO)
        fr_btn.pack(fill=tk.X, **pad, pady=(0, 20))

        self.btn_generar = tk.Button(
            fr_btn, text="  🚀  GENERAR CARTAS",
            font=("Arial", 12, "bold"), bg=AZUL_MEDIO, fg=BLANCO,
            activebackground=AZUL_OSCURO, activeforeground=BLANCO,
            relief=tk.FLAT, padx=28, pady=10, cursor="hand2",
            command=self._iniciar_generacion
        )
        self.btn_generar.pack(side=tk.LEFT)

        self.btn_abrir = tk.Button(
            fr_btn, text="  📂  Abrir carpeta de salida",
            font=("Arial", 10), bg=GRIS_CLARO, fg=AZUL_MEDIO,
            activebackground=AZUL_CLARO, relief=tk.SOLID, bd=1,
            padx=16, pady=10, cursor="hand2",
            command=self._abrir_carpeta_salida
        )
        self.btn_abrir.pack(side=tk.LEFT, padx=(12, 0))

        self.btn_limpiar = tk.Button(
            fr_btn, text="🗑️ Limpiar log",
            font=("Arial", 9), bg=GRIS_CLARO, fg=GRIS_TEXTO,
            relief=tk.SOLID, bd=1, padx=10, pady=10, cursor="hand2",
            command=self._limpiar_log
        )
        self.btn_limpiar.pack(side=tk.RIGHT)

    def _seccion(self, titulo, parent):
        fr = tk.Frame(parent, bg=AZUL_CLARO, height=28)
        fr.pack(fill=tk.X, padx=24, pady=(14, 6))
        fr.pack_propagate(False)
        tk.Label(fr, text=titulo, bg=AZUL_CLARO, fg=AZUL_OSCURO,
                 font=("Arial", 10, "bold")).pack(side=tk.LEFT, padx=10, pady=4)

    def _fila_archivo(self, parent, label, var, icono, comando, tipos):
        fr = tk.Frame(parent, bg=GRIS_CLARO)
        fr.pack(fill=tk.X, padx=24, pady=(4, 0))
        tk.Label(fr, text=label, width=30, anchor="w",
                 bg=GRIS_CLARO, fg=GRIS_TEXTO, font=("Arial", 10)).pack(side=tk.LEFT)
        entry = tk.Entry(fr, textvariable=var, font=("Arial", 9),
                         relief=tk.SOLID, bd=1, fg="#333")
        entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(8, 8))
        tk.Button(fr, text=f"{icono} Buscar", font=("Arial", 9),
                  bg=AZUL_CLARO, fg=AZUL_OSCURO, relief=tk.FLAT, padx=8,
                  cursor="hand2", command=comando).pack(side=tk.LEFT)

    # ── Diálogos de archivos ────────────────────────────────

    def _elegir_excel(self):
        ruta = filedialog.askopenfilename(
            title="Seleccionar Excel de datos",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")]
        )
        if ruta:
            self.var_excel.set(ruta)
            self._cargar_columnas(ruta)

    def _elegir_plantilla(self):
        ruta = filedialog.askopenfilename(
            title="Seleccionar plantilla Word",
            filetypes=[("Word", "*.docx"), ("Todos", "*.*")]
        )
        if ruta:
            self.var_plantilla.set(ruta)
            self._cargar_marcadores(ruta)

    def _elegir_carpeta(self):
        ruta = filedialog.askdirectory(title="Carpeta de destino para las cartas")
        if ruta:
            self.var_salida.set(ruta)

    # ── Carga de metadatos ──────────────────────────────────

    def _cargar_columnas(self, ruta):
        try:
            cols, _ = leer_excel(ruta)
            self._columnas = cols
            self.lbl_columnas.config(
                text="\n".join(f"• {{{{  {c}  }}}}" for c in cols),
                fg="#1A5276"
            )
            self.combo_campo["values"] = cols
            if cols:
                self.combo_campo.set(cols[0])
            self._validar_cruzado()
        except Exception as e:
            messagebox.showerror("Error al leer Excel", str(e))

    def _cargar_marcadores(self, ruta):
        try:
            marcadores = detectar_marcadores(ruta)
            self._marcadores = marcadores
            if marcadores:
                self.lbl_marcadores.config(
                    text="\n".join(f"• {{{{{m}}}}}" for m in sorted(marcadores)),
                    fg="#145A32"
                )
            else:
                self.lbl_marcadores.config(
                    text="⚠️ No se encontraron marcadores {{...}}\nen la plantilla.",
                    fg=NARANJA
                )
            self._validar_cruzado()
        except Exception as e:
            messagebox.showerror("Error al leer plantilla", str(e))

    def _validar_cruzado(self):
        if not self._columnas or not self._marcadores:
            return
        sin_columna = [m for m in self._marcadores if m not in self._columnas]
        sin_marcador = [c for c in self._columnas if c not in self._marcadores]
        msgs = []
        if sin_columna:
            msgs.append(f"⚠️  Marcadores sin columna en Excel: {', '.join(sin_columna)}")
        if sin_marcador:
            msgs.append(f"ℹ️  Columnas no usadas en plantilla: {', '.join(sin_marcador)}")
        if not sin_columna and not sin_marcador:
            self.lbl_validacion.config(
                text="✅ Todos los marcadores tienen columna correspondiente.", fg=VERDE)
        else:
            self.lbl_validacion.config(text="\n".join(msgs), fg=NARANJA)

    # ── Generación ──────────────────────────────────────────

    def _iniciar_generacion(self):
        excel = self.var_excel.get().strip()
        plantilla = self.var_plantilla.get().strip()
        salida = self.var_salida.get().strip()
        prefijo = self.var_prefijo.get().strip() or "CARTA"

        if not excel or not os.path.exists(excel):
            messagebox.showwarning("Falta archivo", "Selecciona el archivo Excel con los datos.")
            return
        if not plantilla or not os.path.exists(plantilla):
            messagebox.showwarning("Falta archivo", "Selecciona la plantilla Word (.docx).")
            return
        if not salida:
            messagebox.showwarning("Falta carpeta", "Indica la carpeta de destino.")
            return

        self.btn_generar.config(state=tk.DISABLED, text="  ⏳  Generando...")
        self.progress["value"] = 0
        self._log_clear()
        self._log(f"{'─'*55}")
        self._log(f"  Inicio: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}")
        self._log(f"  Excel:     {os.path.basename(excel)}")
        self._log(f"  Plantilla: {os.path.basename(plantilla)}")
        self._log(f"  Salida:    {salida}")
        self._log(f"{'─'*55}\n")
        self._set_estado("Generando cartas...", AZUL_MEDIO)

        def tarea():
            try:
                archivos = generar_cartas(
                    ruta_plantilla=plantilla,
                    ruta_excel=excel,
                    carpeta_salida=salida,
                    prefijo=prefijo,
                    un_solo_doc=self.var_un_doc.get(),
                    campo_nombre_archivo=self.var_campo_nom.get() or None,
                    callback_log=lambda msg: self.after(0, self._log, msg),
                    callback_progreso=lambda idx, total: self.after(0, self._set_progreso, idx, total)
                )
                self.after(0, self._generacion_exitosa, len(archivos))
            except Exception as e:
                self.after(0, self._generacion_error, str(e))

        threading.Thread(target=tarea, daemon=True).start()

    def _generacion_exitosa(self, n):
        self._log(f"\n{'─'*55}")
        self._log(f"  ✅ ¡Proceso completado exitosamente!")
        self._log(f"  📄 {n} archivo(s) generado(s).")
        self._log(f"  📁 Carpeta: {self.var_salida.get()}")
        self._log(f"{'─'*55}")
        self._set_estado(f"✅ Completado — {n} carta(s) generada(s).", VERDE)
        self.btn_generar.config(state=tk.NORMAL, text="  🚀  GENERAR CARTAS")
        self.progress["value"] = 100
        messagebox.showinfo("¡Listo!", f"Se generaron {n} carta(s) correctamente.\n\nCarpeta: {self.var_salida.get()}")

    def _generacion_error(self, msg):
        self._log(f"\n❌ ERROR: {msg}")
        self._set_estado(f"❌ Error: {msg}", ROJO)
        self.btn_generar.config(state=tk.NORMAL, text="  🚀  GENERAR CARTAS")
        messagebox.showerror("Error", f"Ocurrió un error:\n\n{msg}")

    # ── Helpers UI ──────────────────────────────────────────

    def _log(self, msg):
        self.log_box.config(state=tk.NORMAL)
        self.log_box.insert(tk.END, msg + "\n")
        self.log_box.see(tk.END)
        self.log_box.config(state=tk.DISABLED)

    def _log_clear(self):
        self.log_box.config(state=tk.NORMAL)
        self.log_box.delete("1.0", tk.END)
        self.log_box.config(state=tk.DISABLED)

    def _limpiar_log(self):
        self._log_clear()

    def _set_estado(self, msg, color=GRIS_TEXTO):
        self.lbl_estado.config(text=msg, fg=color)

    def _set_progreso(self, idx, total):
        self.progress["value"] = (idx / total) * 100
        self._set_estado(f"Procesando carta {idx} de {total}...", AZUL_MEDIO)

    def _abrir_carpeta_salida(self):
        carpeta = self.var_salida.get().strip()
        if not carpeta or not os.path.exists(carpeta):
            messagebox.showinfo("Carpeta no encontrada", "La carpeta aún no existe o no se ha especificado.")
            return
        import subprocess, sys
        if sys.platform == "win32":
            os.startfile(carpeta)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", carpeta])
        else:
            subprocess.Popen(["xdg-open", carpeta])


# ─────────────────────────────────────────────────────────────
#  PUNTO DE ENTRADA
# ─────────────────────────────────────────────────────────────

if __name__ == "__main__":
    app = App()
    app.mainloop()
