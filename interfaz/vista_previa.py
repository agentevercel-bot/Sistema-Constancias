import math
import tkinter as tk
from pathlib import Path
from PIL import Image, ImageTk
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH


class EditorVistaPrevia(tk.Frame):
    """Vista previa viva de la constancia con imagen redimensionable y arrastrable."""

    def __init__(self, master, plantilla=None, **kwargs):
        super().__init__(master, bg="#8b929b", **kwargs)
        self.canvas = tk.Canvas(self, bg="#8b929b", highlightthickness=0)
        self.canvas.pack(fill="both", expand=True)

        self.ruta_imagen = None
        self._pil = None
        self._tk = None
        self._img_id = None
        self._guide_id = None
        self._img_w_px = 0
        self._img_h_px = 0
        self._width_ratio = 1.0
        self._x_ratio = 0.0
        self._y_ratio = 0.0
        self._drag_offset = None
        self._page = None

        self._aspecto = 8.5 / 11.0
        self._margenes = (0.14, 0.14, 0.09, 0.09)
        self._bloques = []

        self.canvas.bind("<Configure>", self._dibujar_pagina)
        self.canvas.bind("<ButtonPress-1>", self._inicio)
        self.canvas.bind("<B1-Motion>", self._mover)
        self.canvas.bind("<ButtonRelease-1>", self._fin)

        if plantilla:
            self.cargar_plantilla(plantilla)
        else:
            self._dibujar_pagina()

    def cargar_plantilla(self, ruta_docx):
        ruta = Path(ruta_docx) if ruta_docx else None
        if ruta and ruta.is_file():
            try:
                self.mostrar_documento(Document(ruta))
                return
            except Exception:
                pass
        self._bloques = []
        self._dibujar_pagina()

    def mostrar_documento(self, doc):
        """Renderiza en la vista previa un objeto Document (plantilla o ya modificado)."""
        self._bloques = []
        try:
            sec = doc.sections[0]
            pw = float(sec.page_width)
            ph = float(sec.page_height)
            if pw > 0 and ph > 0:
                self._aspecto = pw / ph
                self._margenes = (
                    float(sec.left_margin) / pw,
                    float(sec.right_margin) / pw,
                    float(sec.top_margin) / ph,
                    float(sec.bottom_margin) / ph,
                )

            p_idx = 0
            t_idx = 0
            for child in doc.element.body:
                tag = child.tag.split("}")[-1]
                if tag == "p" and p_idx < len(doc.paragraphs):
                    p = doc.paragraphs[p_idx]
                    p_idx += 1
                    txt = p.text.strip()
                    bold = any(r.bold for r in p.runs if r.text.strip())
                    align = "left"
                    if p.alignment == WD_ALIGN_PARAGRAPH.CENTER:
                        align = "center"
                    elif p.alignment == WD_ALIGN_PARAGRAPH.RIGHT:
                        align = "right"
                    elif p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
                        align = "justify"
                    self._bloques.append(("p", txt, align, bold))
                elif tag == "tbl" and t_idx < len(doc.tables):
                    t = doc.tables[t_idx]
                    t_idx += 1
                    anchos = [float(col.width) for col in t.columns]
                    total_w = sum(anchos) or 1.0
                    pesos = [w / total_w for w in anchos]
                    filas = [
                        [c.text.strip() for c in row.cells]
                        for row in t.rows[:8]
                    ]
                    self._bloques.append(("tbl", filas, pesos))
        except Exception:
            self._bloques = []
        self._dibujar_pagina()

    def _dibujar_pagina(self, *_):
        c = self.canvas
        c.delete("page")
        w = max(c.winfo_width(), 480)
        h = max(c.winfo_height(), 520)

        avail_w = max(300, w - 60)
        avail_h = max(380, h - 40)
        if avail_w / avail_h > self._aspecto:
            ph = avail_h
            pw = int(round(ph * self._aspecto))
        else:
            pw = avail_w
            ph = int(round(pw / self._aspecto))

        x = (w - pw) // 2
        y = (h - ph) // 2
        self._page = (x, y, pw, ph)

        c.create_rectangle(x + 5, y + 5, x + pw + 5, y + ph + 5, fill="#707780", outline="", tags="page")
        c.create_rectangle(x, y, x + pw, y + ph, fill="white", outline="#d0d0d0", tags="page")

        ml, mr, mt, mb = self._margenes
        cx0 = x + pw * ml
        cx1 = x + pw * (1 - mr)
        cw = max(100, cx1 - cx0)
        cy = y + ph * mt
        max_y = y + ph * (1 - mb)

        # Escala vertical proporcional al alto imprimible real (~36 líneas equivalentes en carta).
        paso = (max_y - cy) / 36.0
        font_sz = max(7, min(10, int(round(paso * 0.62))))

        for bloque in self._bloques:
            if cy > max_y:
                break
            if bloque[0] == "p":
                _, txt, align, bold = bloque
                if not txt:
                    cy += paso
                    continue
                font = ("Times New Roman", font_sz, "bold" if bold else "normal")
                if align == "center":
                    px, anchor, just = (cx0 + cx1) / 2, "n", "center"
                elif align == "right":
                    px, anchor, just = cx1, "ne", "right"
                else:
                    px, anchor, just = cx0, "nw", "left"
                tid = c.create_text(
                    px,
                    cy,
                    text=txt,
                    fill="#222222",
                    font=font,
                    anchor=anchor,
                    justify=just,
                    width=cw,
                    tags=("page", "doc_text"),
                )
                bbox = c.bbox(tid)
                alto = (bbox[3] - bbox[1]) if bbox else paso
                cy += max(paso, alto + 2)
            elif bloque[0] == "tbl":
                _, filas, pesos = bloque
                if not filas:
                    continue
                ncols = max(1, len(filas[0]))
                if len(pesos) != ncols:
                    pesos = [1.0 / ncols] * ncols
                col_widths = [cw * p for p in pesos]

                for r_i, fila in enumerate(filas):
                    lineas_celdas = []
                    for c_i, val in enumerate(fila):
                        chars_est = max(6, int(col_widths[c_i] / max(4.2, font_sz * 0.55)))
                        n_lin = sum(
                            max(1, math.ceil(len(part) / chars_est))
                            for part in (val.splitlines() or [""])
                        )
                        lineas_celdas.append(n_lin)
                    row_h = max(paso * 1.15, max(lineas_celdas) * (font_sz + 3.5) + 4)
                    if cy + row_h > max_y:
                        break
                    rx = cx0
                    for c_i, val in enumerate(fila):
                        cw_i = col_widths[c_i]
                        c.create_rectangle(
                            rx,
                            cy,
                            rx + cw_i,
                            cy + row_h,
                            outline="#999999",
                            fill="" if r_i > 0 else "#f3f4f6",
                            tags=("page", "doc_text"),
                        )
                        c.create_text(
                            rx + cw_i / 2,
                            cy + row_h / 2,
                            text=val,
                            fill="#222222",
                            font=("Times New Roman", max(6, font_sz - 1), "bold" if r_i == 0 else "normal"),
                            width=max(16, cw_i - 6),
                            justify="center",
                            tags=("page", "doc_text"),
                        )
                        rx += cw_i
                    cy += row_h

        if self._pil is not None:
            self._render_img()

    def cargar_ruta(self, ruta):
        self.ruta_imagen = str(ruta)
        self._pil = Image.open(ruta).convert("RGBA")
        self._x_ratio = max(0.0, (1.0 - self._width_ratio) / 2.0)
        self._y_ratio = 0.0
        self._render_img()

    def _render_img(self):
        if self._pil is None or not self._page:
            return
        x, y, pw, ph = self._page
        orig_w, orig_h = self._pil.size
        target_w = max(1, int(round(pw * self._width_ratio)))
        target_h = max(1, int(round(target_w * orig_h / max(1, orig_w))))
        self._img_w_px = target_w
        self._img_h_px = target_h

        im = self._pil.resize((target_w, target_h), Image.Resampling.LANCZOS)
        self._tk = ImageTk.PhotoImage(im)

        max_x_ratio = max(0.0, 1.0 - (target_w / max(1, pw)))
        max_y_ratio = max(0.0, 1.0 - (target_h / max(1, ph)))
        self._x_ratio = max(0.0, min(self._x_ratio, max_x_ratio))
        self._y_ratio = max(0.0, min(self._y_ratio, max_y_ratio))

        left_x = x + self._x_ratio * pw
        top_y = y + self._y_ratio * ph

        if self._img_id:
            self.canvas.delete(self._img_id)
        if self._guide_id:
            self.canvas.delete(self._guide_id)

        self._img_id = self.canvas.create_image(
            left_x + target_w / 2,
            top_y + target_h / 2,
            image=self._tk,
            tags=("watermark",),
        )
        self._guide_id = self.canvas.create_rectangle(
            left_x,
            top_y,
            left_x + target_w,
            top_y + target_h,
            outline="#2b6cb0",
            dash=(4, 3),
            width=1,
            tags=("watermark_guide",),
        )
        self.canvas.tag_lower(self._img_id, "doc_text")
        self.canvas.tag_lower(self._guide_id, "doc_text")

    def cambiar_escala(self, porcentaje):
        self._width_ratio = max(0.10, min(float(porcentaje) / 100.0, 1.0))
        if self._pil is not None:
            self._render_img()

    def alinear_ancho_completo(self):
        self._width_ratio = 1.0
        self._x_ratio = 0.0
        if self._pil is not None:
            self._render_img()

    def centrar(self):
        if self._pil is None or not self._page:
            return
        _, _, pw, ph = self._page
        self._x_ratio = max(0.0, (1.0 - (self._img_w_px / max(1, pw))) / 2.0)
        self._y_ratio = max(0.0, (1.0 - (self._img_h_px / max(1, ph))) / 2.0)
        self._render_img()

    def quitar_imagen(self):
        self.ruta_imagen = None
        self._pil = None
        self._tk = None
        self._x_ratio = 0.0
        self._y_ratio = 0.0
        if self._img_id:
            self.canvas.delete(self._img_id)
            self._img_id = None
        if self._guide_id:
            self.canvas.delete(self._guide_id)
            self._guide_id = None

    def obtener_imagen_config(self):
        if not self.ruta_imagen:
            return None
        return {
            "ruta": self.ruta_imagen,
            "width_ratio": self._width_ratio,
            "x_ratio": self._x_ratio,
            "y_ratio": self._y_ratio,
        }

    def _inicio(self, event):
        if not self._img_id or not self._page:
            self._drag_offset = None
            return
        x, y, pw, ph = self._page
        left_x = x + self._x_ratio * pw
        top_y = y + self._y_ratio * ph
        if (
            left_x <= event.x <= left_x + self._img_w_px
            and top_y <= event.y <= top_y + self._img_h_px
        ):
            self._drag_offset = (event.x - left_x, event.y - top_y)
        else:
            self._drag_offset = None

    def _mover(self, event):
        if self._img_id is None or self._drag_offset is None or not self._page:
            return
        x, y, pw, ph = self._page
        new_left_x = event.x - self._drag_offset[0]
        new_top_y = event.y - self._drag_offset[1]

        max_left_x = max(x, x + pw - self._img_w_px)
        max_top_y = max(y, y + ph - self._img_h_px)
        new_left_x = max(x, min(new_left_x, max_left_x))
        new_top_y = max(y, min(new_top_y, max_top_y))

        self._x_ratio = (new_left_x - x) / max(1, pw)
        self._y_ratio = (new_top_y - y) / max(1, ph)

        self.canvas.coords(
            self._img_id,
            new_left_x + self._img_w_px / 2,
            new_top_y + self._img_h_px / 2,
        )
        if self._guide_id:
            self.canvas.coords(
                self._guide_id,
                new_left_x,
                new_top_y,
                new_left_x + self._img_w_px,
                new_top_y + self._img_h_px,
            )

    def _fin(self, _event):
        self._drag_offset = None
