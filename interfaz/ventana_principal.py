import shutil
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from config import EXCEL_DIR, FORMATOS_DIR, OUTPUT_DIR
from constancias import obtener_constancias
from servicios.exportador import Exportador
from interfaz.calendario import SelectorFecha
from interfaz.vista_previa import EditorVistaPrevia


class VentanaPrincipal(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Sistema de constancias")
        self.geometry("1260x820")
        self.minsize(1020, 700)
        self.configure(bg="#e9edf2")

        self.constancias = obtener_constancias(FORMATOS_DIR)
        self.constancia_actual = self.constancias[0] if self.constancias else None
        self.destinatarios = []
        self.check_vars = {}
        self.solo_marcados = tk.BooleanVar(value=False)
        self.param_widgets = {}
        self.detalle_filas = []
        self.detalles_editados = {}
        self._destinatario_detalle_actual = None

        self._construir()
        self._al_cambiar_tipo()

    def _construir(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TFrame", background="#f5f6f8")
        style.configure("TLabelframe", background="#f5f6f8")
        style.configure("TLabelframe.Label", background="#f5f6f8", font=("Segoe UI", 10, "bold"))
        style.configure("TLabel", background="#f5f6f8", font=("Segoe UI", 9))
        style.configure("TCheckbutton", background="#f5f6f8", font=("Segoe UI", 9))
        style.configure("TButton", font=("Segoe UI", 9), padding=5)
        style.configure("Accent.TButton", font=("Segoe UI", 10, "bold"), padding=8)

        root = ttk.Frame(self, padding=10)
        root.pack(fill="both", expand=True)
        root.columnconfigure(0, weight=0, minsize=400)
        root.columnconfigure(1, weight=1)
        root.rowconfigure(0, weight=1)

        left_outer = ttk.Frame(root, padding=(0, 0, 10, 0))
        left_outer.grid(row=0, column=0, sticky="nsew")
        right = ttk.Frame(root)
        right.grid(row=0, column=1, sticky="nsew")
        right.rowconfigure(1, weight=1)
        right.columnconfigure(0, weight=1)

        # Panel de descarga siempre fijo y visible abajo.
        self.carpeta_descarga = tk.StringVar(value=str(self._carpeta_descargas()))
        acciones = ttk.LabelFrame(left_outer, text="Descarga / Generación", padding=8)
        acciones.pack(side="bottom", fill="x", pady=(6, 0))

        dir_row = ttk.Frame(acciones)
        dir_row.pack(fill="x", pady=(0, 6))
        ttk.Entry(dir_row, textvariable=self.carpeta_descarga).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(dir_row, text="Elegir carpeta…", command=self._elegir_carpeta).pack(side="right")

        ttk.Button(
            acciones,
            text="Generar todo en carpeta elegida",
            style="Accent.TButton",
            command=self._generar,
        ).pack(fill="x", pady=(0, 5))

        dl_row = ttk.Frame(acciones)
        dl_row.pack(fill="x")
        ttk.Button(
            dl_row,
            text="Descargar Word (.docx)…",
            command=self._descargar_word,
        ).pack(side="left", fill="x", expand=True, padx=(0, 3))
        ttk.Button(
            dl_row,
            text="Descargar ZIP (.zip)…",
            command=self._descargar_zip,
        ).pack(side="left", fill="x", expand=True, padx=(3, 0))

        # Área superior con scroll para que ningún control empuje los botones fuera de pantalla.
        left_scroll_wrap = ttk.Frame(left_outer)
        left_scroll_wrap.pack(side="top", fill="both", expand=True)
        left_canvas = tk.Canvas(left_scroll_wrap, bg="#f5f6f8", highlightthickness=0, width=385)
        left_sb = ttk.Scrollbar(left_scroll_wrap, orient="vertical", command=left_canvas.yview)
        left = ttk.Frame(left_canvas)
        left_win = left_canvas.create_window((0, 0), window=left, anchor="nw")
        left.bind("<Configure>", lambda e: left_canvas.configure(scrollregion=left_canvas.bbox("all")))
        left_canvas.bind("<Configure>", lambda e: left_canvas.itemconfigure(left_win, width=e.width))
        left_canvas.configure(yscrollcommand=left_sb.set)
        left_canvas.pack(side="left", fill="both", expand=True)
        left_sb.pack(side="right", fill="y")

        ttk.Label(left, text="Tipo de constancia", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(0, 4))
        self.tipo = ttk.Combobox(
            left,
            values=[c.nombre for c in self.constancias],
            state="readonly",
        )
        if self.constancias:
            self.tipo.current(0)
        self.tipo.pack(fill="x", pady=(0, 8))
        self.tipo.bind("<<ComboboxSelected>>", lambda *_: self._al_cambiar_tipo())

        self.params_box = ttk.LabelFrame(left, text="Parámetros", padding=9)
        self.params_box.pack(fill="x", pady=(0, 8))

        dest_head = ttk.Frame(self.params_box)
        dest_head.pack(fill="x")
        self.lbl_dest = ttk.Label(dest_head, text="Buscar destinatario")
        self.lbl_dest.pack(side="left")
        self.lbl_contador = ttk.Label(
            dest_head,
            text="Seleccionados: 0",
            font=("Segoe UI", 9, "bold"),
            foreground="#1d4ed8",
        )
        self.lbl_contador.pack(side="right")

        self.busqueda = tk.StringVar()
        ttk.Entry(self.params_box, textvariable=self.busqueda).pack(fill="x", pady=(2, 4))

        row = ttk.Frame(self.params_box)
        row.pack(fill="x", pady=(0, 4))
        ttk.Button(row, text="Marcar visibles", command=self._todos).pack(side="left")
        ttk.Button(row, text="Limpiar", command=self._limpiar).pack(side="left", padx=5)
        ttk.Checkbutton(
            row,
            text="Solo marcados",
            variable=self.solo_marcados,
            command=self._filtrar,
        ).pack(side="right")

        list_wrap = ttk.Frame(self.params_box)
        list_wrap.pack(fill="x")
        self.dest_canvas = tk.Canvas(
            list_wrap,
            height=130,
            bg="white",
            highlightthickness=1,
            highlightbackground="#b8bec6",
        )
        dest_sb = ttk.Scrollbar(list_wrap, orient="vertical", command=self.dest_canvas.yview)
        self.dest_inner = tk.Frame(self.dest_canvas, bg="white")
        self.dest_inner.bind(
            "<Configure>",
            lambda e: self.dest_canvas.configure(scrollregion=self.dest_canvas.bbox("all")),
        )
        self.dest_canvas.create_window((0, 0), window=self.dest_inner, anchor="nw")
        self.dest_canvas.configure(yscrollcommand=dest_sb.set)
        self.dest_canvas.pack(side="left", fill="both", expand=True)
        dest_sb.pack(side="right", fill="y")
        self.dest_canvas.bind(
            "<MouseWheel>",
            lambda e: self.dest_canvas.yview_scroll(int(-1 * (e.delta / 120)), "units"),
        )
        self.busqueda.trace_add("write", lambda *_: self._filtrar())

        self.extra_params_frame = ttk.Frame(self.params_box)
        self.extra_params_frame.pack(fill="x")

        self.units_box = ttk.LabelFrame(left, text="Detalle / Unidades (editable por persona)", padding=8)
        self.units_box.pack(fill="both", expand=True, pady=(0, 8))
        self.units_canvas = tk.Canvas(self.units_box, height=130, bg="#f5f6f8", highlightthickness=0)
        sb = ttk.Scrollbar(self.units_box, orient="vertical", command=self.units_canvas.yview)
        self.units_inner = ttk.Frame(self.units_canvas)
        self.units_inner.bind(
            "<Configure>",
            lambda e: self.units_canvas.configure(scrollregion=self.units_canvas.bbox("all")),
        )
        self.units_canvas.create_window((0, 0), window=self.units_inner, anchor="nw")
        self.units_canvas.configure(yscrollcommand=sb.set)
        self.units_canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        imgbox = ttk.LabelFrame(left, text="Imagen de fondo (JPG / PNG)", padding=8)
        imgbox.pack(fill="x", pady=(0, 8))
        controls = ttk.Frame(imgbox)
        controls.pack(fill="x")
        ttk.Button(controls, text="Cargar imagen…", command=self._imagen).pack(side="left")
        ttk.Button(controls, text="Ancho completo", command=self._ancho_completo).pack(side="left", padx=4)
        ttk.Button(controls, text="Centrar", command=lambda: self.vista.centrar()).pack(side="left")
        ttk.Button(controls, text="Quitar", command=self._quitar).pack(side="left", padx=(4, 0))

        size_row = ttk.Frame(imgbox)
        size_row.pack(fill="x", pady=(6, 0))
        ttk.Label(size_row, text="Tamaño (% del ancho del documento):").pack(side="left")
        self.lbl_scale = ttk.Label(size_row, text="100%", font=("Segoe UI", 9, "bold"))
        self.lbl_scale.pack(side="right")

        self.scale = tk.DoubleVar(value=100)
        ttk.Scale(
            imgbox,
            from_=10,
            to=100,
            variable=self.scale,
            command=self._cambiar_tamano,
        ).pack(fill="x", pady=(2, 0))

        ttk.Label(
            imgbox,
            text="Ajusta el tamaño y arrastra la imagen sobre la hoja. Queda detrás del texto.",
            wraplength=360,
        ).pack(anchor="w", pady=(3, 0))

        head = ttk.Frame(right)
        head.grid(row=0, column=0, sticky="ew", pady=(0, 7))
        ttk.Label(head, text="Vista previa del documento", font=("Segoe UI", 12, "bold")).pack(side="left")
        ttk.Label(
            head,
            text="  ·  Marca uno o varios destinatarios sin perder tu selección al buscar",
            foreground="#555",
        ).pack(side="left")

        self.vista = EditorVistaPrevia(right)
        self.vista.grid(row=1, column=0, sticky="nsew")

    def _seleccion_actual(self) -> list[str]:
        return [n for n in self.destinatarios if self.check_vars.get(n) and self.check_vars[n].get()]

    def _actualizar_contador(self):
        n = len(self._seleccion_actual())
        self.lbl_contador.configure(text=f"Seleccionados: {n}")

    def _al_cambiar_tipo(self):
        idx = self.tipo.current()
        if idx < 0 or idx >= len(self.constancias):
            return
        self.constancia_actual = self.constancias[idx]
        self.lbl_dest.configure(text=f"Buscar {self.constancia_actual.titulo_destinatarios.lower()}")

        self.destinatarios = self.constancia_actual.cargar_destinatarios(EXCEL_DIR)
        self.check_vars = {n: tk.BooleanVar(value=False) for n in self.destinatarios}
        self.solo_marcados.set(False)
        self.busqueda.set("")
        self._filtrar()
        self._actualizar_contador()

        self._construir_parametros_dinamicos()
        self._cargar_vista_detalle_mensaje("Marca una persona para ver o editar su detalle.")

        plantilla = self.constancia_actual.ruta_plantilla(FORMATOS_DIR)
        self.vista.cargar_plantilla(plantilla)

    def _construir_parametros_dinamicos(self):
        for w in self.extra_params_frame.winfo_children():
            w.destroy()
        self.param_widgets = {}

        if not self.constancia_actual:
            return
        for campo in self.constancia_actual.campos_parametros(EXCEL_DIR):
            ttk.Label(self.extra_params_frame, text=campo.etiqueta).pack(anchor="w", pady=(6, 0))
            if campo.tipo == "profesor_combo":
                busca_var = tk.StringVar()
                val_var = tk.StringVar(value=campo.valor_defecto)
                ttk.Entry(self.extra_params_frame, textvariable=busca_var).pack(fill="x", pady=2)
                cb = ttk.Combobox(
                    self.extra_params_frame,
                    values=campo.opciones,
                    textvariable=val_var,
                    state="readonly",
                )
                cb.pack(fill="x")
                if campo.valor_defecto in campo.opciones:
                    cb.set(campo.valor_defecto)
                elif campo.opciones:
                    cb.current(0)

                def _filtrar_combo(*_, bv=busca_var, combo=cb, opts=campo.opciones):
                    t = bv.get().casefold()
                    vals = [o for o in opts if t in o.casefold()]
                    combo["values"] = vals
                    if vals and combo.get() not in vals:
                        combo.set(vals[0])

                busca_var.trace_add("write", _filtrar_combo)
                val_var.trace_add("write", lambda *_: self._actualizar_vista_previa())
                self.param_widgets[campo.clave] = val_var
            elif campo.tipo == "combo":
                val_var = tk.StringVar(value=campo.valor_defecto)
                cb = ttk.Combobox(
                    self.extra_params_frame,
                    values=campo.opciones,
                    textvariable=val_var,
                    state="readonly",
                )
                cb.pack(fill="x", pady=2)
                val_var.trace_add("write", lambda *_: self._actualizar_vista_previa())
                self.param_widgets[campo.clave] = val_var
            elif campo.tipo == "fecha":
                val_var = tk.StringVar(value=campo.valor_defecto)
                f_row = ttk.Frame(self.extra_params_frame)
                f_row.pack(fill="x", pady=2)
                ttk.Entry(f_row, textvariable=val_var).pack(side="left", fill="x", expand=True, padx=(0, 4))
                btn_cal = ttk.Button(f_row, text="Calendario…")
                btn_cal.configure(command=lambda v=val_var, b=btn_cal: SelectorFecha(self, v, b))
                btn_cal.pack(side="right")
                val_var.trace_add("write", lambda *_: self._actualizar_vista_previa())
                self.param_widgets[campo.clave] = val_var
            else:
                val_var = tk.StringVar(value=campo.valor_defecto)
                ttk.Entry(self.extra_params_frame, textvariable=val_var).pack(fill="x", pady=2)
                val_var.trace_add("write", lambda *_: self._actualizar_vista_previa())
                self.param_widgets[campo.clave] = val_var

    def _leer_params(self) -> dict:
        return {k: v.get().strip() for k, v in self.param_widgets.items()}

    def _guardar_detalle_actual(self):
        if not self.constancia_actual or not self._destinatario_detalle_actual or not self.detalle_filas:
            return
        clave = (self.constancia_actual.id, self._destinatario_detalle_actual)
        self.detalles_editados[clave] = [
            {col: var.get() for col, var in fila_vars.items()}
            for fila_vars in self.detalle_filas
        ]

    def _cargar_vista_detalle_mensaje(self, texto):
        self._guardar_detalle_actual()
        self._destinatario_detalle_actual = None
        self.detalle_filas = []
        for w in self.units_inner.winfo_children():
            w.destroy()
        ttk.Label(self.units_inner, text=texto, wraplength=340, foreground="#555").pack(anchor="w", pady=4)

    def _actualizar_vista_previa(self, persona_objetivo=None):
        if not self.constancia_actual:
            return
        seleccion = self._seleccion_actual()
        persona = persona_objetivo or (seleccion[-1] if seleccion else None)
        plantilla = self.constancia_actual.ruta_plantilla(FORMATOS_DIR)
        if not persona or not plantilla.exists():
            self.vista.cargar_plantilla(plantilla)
            return
        self._guardar_detalle_actual()
        detalle = self.detalles_editados.get((self.constancia_actual.id, persona))
        try:
            doc = self.constancia_actual.construir_documento(
                plantilla=plantilla,
                destinatario=persona,
                params=self._leer_params(),
                detalle_editado=detalle,
                excel_dir=EXCEL_DIR,
            )
            self.vista.mostrar_documento(doc)
        except Exception:
            self.vista.cargar_plantilla(plantilla)

    def _cargar_detalle_persona(self, persona):
        if not self.constancia_actual:
            return
        cols = self.constancia_actual.columnas_detalle()
        if not cols:
            self._cargar_vista_detalle_mensaje("Este tipo de constancia no requiere tabla de detalle editable.")
            self._actualizar_vista_previa(persona)
            return

        self._guardar_detalle_actual()
        self._destinatario_detalle_actual = persona
        self.detalle_filas = []
        for w in self.units_inner.winfo_children():
            w.destroy()

        ttk.Label(
            self.units_inner,
            text=f"Editando: {persona}",
            font=("Segoe UI", 8, "bold"),
            foreground="#1d4ed8",
            wraplength=340,
        ).pack(anchor="w", pady=(0, 3))

        clave = (self.constancia_actual.id, persona)
        if clave in self.detalles_editados:
            filas = self.detalles_editados[clave]
        else:
            try:
                filas = self.constancia_actual.cargar_detalle(persona, self._leer_params(), EXCEL_DIR)
            except Exception as e:
                ttk.Label(self.units_inner, text=f"No se pudo cargar detalle: {e}", wraplength=340).pack(anchor="w")
                self._actualizar_vista_previa(persona)
                return

        if not filas:
            ttk.Label(self.units_inner, text="Sin registros asignados en Excel.", wraplength=340).pack(anchor="w")
            self._actualizar_vista_previa(persona)
            return

        for fila in filas:
            card = ttk.Frame(self.units_inner)
            card.pack(fill="x", pady=3)
            titulo = " · ".join(str(fila.get(c.clave, "")) for c in cols if not c.editable)
            if titulo:
                ttk.Label(card, text=titulo, font=("Segoe UI", 8, "bold"), wraplength=340).pack(anchor="w")
            row = ttk.Frame(card)
            row.pack(fill="x")
            fila_vars = {}
            for c in cols:
                v = tk.StringVar(value=str(fila.get(c.clave, "")))
                fila_vars[c.clave] = v
                if c.editable:
                    sub = ttk.Frame(row)
                    sub.pack(side="left", fill="x", expand=True, padx=(0, 4))
                    ttk.Label(sub, text=c.etiqueta, font=("Segoe UI", 8)).pack(anchor="w")
                    ttk.Entry(sub, textvariable=v, width=c.ancho).pack(fill="x")
                    v.trace_add("write", lambda *_, p=persona: self._actualizar_vista_previa(p))
            self.detalle_filas.append(fila_vars)

        self._actualizar_vista_previa(persona)

    def _al_marcar(self, persona):
        self._actualizar_contador()
        if self.check_vars[persona].get():
            self._cargar_detalle_persona(persona)
        else:
            sel = self._seleccion_actual()
            if sel:
                self._cargar_detalle_persona(sel[-1])
            else:
                self._cargar_vista_detalle_mensaje("Marca una persona para ver o editar su detalle.")
                self._actualizar_vista_previa(None)
        if self.solo_marcados.get():
            self._filtrar()

    def _visibles(self) -> list[str]:
        term = self.busqueda.get().casefold()
        solo = self.solo_marcados.get()
        return [
            n
            for n in self.destinatarios
            if term in n.casefold() and (not solo or self.check_vars[n].get())
        ]

    def _filtrar(self):
        for w in self.dest_inner.winfo_children():
            w.destroy()
        for n in self._visibles():
            fila = tk.Frame(self.dest_inner, bg="white")
            fila.pack(fill="x", anchor="w")
            cb = tk.Checkbutton(
                fila,
                text=n,
                variable=self.check_vars[n],
                command=lambda p=n: self._al_marcar(p),
                bg="white",
                activebackground="#eef2ff",
                anchor="w",
                font=("Segoe UI", 9),
                padx=4,
            )
            cb.pack(side="left", fill="x", expand=True)
            btn = tk.Button(
                fila,
                text="Ver",
                command=lambda p=n: self._cargar_detalle_persona(p),
                font=("Segoe UI", 8),
                relief="flat",
                bg="#eef2ff",
                fg="#1e40af",
                cursor="hand2",
                padx=6,
            )
            btn.pack(side="right", padx=2, pady=1)

    def _todos(self):
        vis = self._visibles()
        for n in vis:
            self.check_vars[n].set(True)
        self._actualizar_contador()
        if vis:
            self._cargar_detalle_persona(vis[-1])

    def _limpiar(self):
        for var in self.check_vars.values():
            var.set(False)
        self._actualizar_contador()
        self._cargar_vista_detalle_mensaje("Marca una persona para ver o editar su detalle.")
        self._actualizar_vista_previa(None)
        if self.solo_marcados.get():
            self._filtrar()

    def _imagen(self):
        ruta = filedialog.askopenfilename(filetypes=[("Imágenes", "*.png *.jpg *.jpeg *.bmp *.webp")])
        if ruta:
            self.vista.cargar_ruta(ruta)

    def _ancho_completo(self):
        self.scale.set(100)
        self.lbl_scale.configure(text="100%")
        self.vista.alinear_ancho_completo()

    def _quitar(self):
        self.vista.quitar_imagen()

    def _cambiar_tamano(self, *_):
        val = int(round(self.scale.get()))
        self.lbl_scale.configure(text=f"{val}%")
        self.vista.cambiar_escala(val)

    def _destino_actual(self) -> Path:
        ruta = self.carpeta_descarga.get().strip()
        return Path(ruta) if ruta else self._carpeta_descargas()

    def _elegir_carpeta(self):
        carpeta = filedialog.askdirectory(
            title="Elegir carpeta de descarga",
            initialdir=str(self._destino_actual()),
        )
        if carpeta:
            self.carpeta_descarga.set(carpeta)

    def _ejecutar_generacion(self, carpeta_salida: Path | None = None):
        if not self.constancia_actual:
            return None
        self._guardar_detalle_actual()
        seleccion = self._seleccion_actual()
        params = self._leer_params()
        if not seleccion:
            messagebox.showwarning("Faltan datos", "Marca al menos un destinatario.")
            return None

        plantilla = self.constancia_actual.ruta_plantilla(FORMATOS_DIR)
        if not plantilla.exists():
            messagebox.showerror("No se encuentra la plantilla", f"Se esperaba el archivo:\n{plantilla}")
            return None

        detalles_sel = {
            dest: self.detalles_editados[(self.constancia_actual.id, dest)]
            for dest in seleccion
            if (self.constancia_actual.id, dest) in self.detalles_editados
        }

        destino = Path(carpeta_salida) if carpeta_salida else self._destino_actual()
        exportador = Exportador(plantilla, destino)
        word, zip_path = exportador.generar(
            constancia=self.constancia_actual,
            destinatarios=seleccion,
            params=params,
            detalles_por_destinatario=detalles_sel,
            imagen_cfg=self.vista.obtener_imagen_config(),
            excel_dir=EXCEL_DIR,
        )
        return seleccion, word, zip_path, destino

    def _generar(self):
        try:
            res = self._ejecutar_generacion()
            if not res:
                return
            seleccion, word, zip_path, destino = res
            messagebox.showinfo(
                "Generación terminada",
                f"Constancias generadas ({len(seleccion)}) en:\n{destino}\n\nWord combinado:\n{word.name}\n\nZIP individual:\n{zip_path.name}",
            )
        except Exception as e:
            messagebox.showerror("Error al generar", str(e))

    def _carpeta_descargas(self) -> Path:
        descargas = Path.home() / "Downloads"
        return descargas if descargas.is_dir() else OUTPUT_DIR

    def _descargar_word(self):
        try:
            res = self._ejecutar_generacion(OUTPUT_DIR)
            if not res:
                return
            seleccion, word_combinado, _, carpeta_tmp = res
            if len(seleccion) == 1:
                nombre_ind = Exportador._nombre(seleccion[0]) + ".docx"
                origen = carpeta_tmp / nombre_ind
                if not origen.exists():
                    origen = word_combinado
            else:
                origen = word_combinado

            destino = filedialog.asksaveasfilename(
                title="Descargar documento Word",
                initialdir=str(self._destino_actual()),
                initialfile=origen.name,
                defaultextension=".docx",
                filetypes=[("Documento Word", "*.docx")],
            )
            if destino:
                shutil.copy2(origen, destino)
                messagebox.showinfo("Descarga lista", f"Documento guardado en:\n{destino}")
        except Exception as e:
            messagebox.showerror("Error al descargar", str(e))

    def _descargar_zip(self):
        try:
            res = self._ejecutar_generacion(OUTPUT_DIR)
            if not res:
                return
            _, _, zip_path, _ = res
            destino = filedialog.asksaveasfilename(
                title="Descargar constancias en ZIP",
                initialdir=str(self._destino_actual()),
                initialfile=zip_path.name,
                defaultextension=".zip",
                filetypes=[("Archivo ZIP", "*.zip")],
            )
            if destino:
                shutil.copy2(zip_path, destino)
                messagebox.showinfo("Descarga lista", f"ZIP guardado en:\n{destino}")
        except Exception as e:
            messagebox.showerror("Error al descargar", str(e))
