import calendar
import re
from datetime import date
import tkinter as tk
from tkinter import ttk

MESES_ES = [
    "enero",
    "febrero",
    "marzo",
    "abril",
    "mayo",
    "junio",
    "julio",
    "agosto",
    "septiembre",
    "octubre",
    "noviembre",
    "diciembre",
]


def formatear_fecha_es(fecha: date) -> str:
    return f"{fecha.day} de {MESES_ES[fecha.month - 1]} de {fecha.year}"


def parsear_fecha_es(texto: str) -> date:
    s = (texto or "").strip().lower()
    m = re.match(r"^(\d{1,2})\s+de\s+([a-záéíóú]+)\s+de\s+(\d{4})$", s)
    if m:
        dia, mes_txt, anio = int(m.group(1)), m.group(2), int(m.group(3))
        if mes_txt in MESES_ES:
            try:
                return date(anio, MESES_ES.index(mes_txt) + 1, dia)
            except ValueError:
                pass
    m_iso = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})$", s)
    if m_iso:
        try:
            return date(int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3)))
        except ValueError:
            pass
    return date.today()


class SelectorFecha(tk.Toplevel):
    """Calendario emergente en español que escribe la fecha como '11 de agosto de 2026'."""

    def __init__(self, master, var_destino: tk.StringVar, anchor_widget=None):
        super().__init__(master)
        self.var_destino = var_destino
        self.seleccionada = parsear_fecha_es(var_destino.get())
        self.anio = self.seleccionada.year
        self.mes = self.seleccionada.month

        self.title("Seleccionar fecha")
        self.resizable(False, False)
        self.transient(master)
        self.grab_set()
        self.configure(bg="#f5f6f8")

        self._construir()
        self._dibujar_mes()

        self.update_idletasks()
        if anchor_widget is not None:
            x = anchor_widget.winfo_rootx()
            y = anchor_widget.winfo_rooty() + anchor_widget.winfo_height() + 2
            self.geometry(f"+{x}+{y}")

    def _construir(self):
        cont = ttk.Frame(self, padding=10)
        cont.pack(fill="both", expand=True)

        head = ttk.Frame(cont)
        head.pack(fill="x", pady=(0, 6))
        ttk.Button(head, text="◀", width=3, command=lambda: self._cambiar_mes(-1)).pack(side="left")
        self.lbl_mes = ttk.Label(head, text="", font=("Segoe UI", 10, "bold"), anchor="center")
        self.lbl_mes.pack(side="left", fill="x", expand=True)
        ttk.Button(head, text="▶", width=3, command=lambda: self._cambiar_mes(1)).pack(side="right")

        dias_sem = ttk.Frame(cont)
        dias_sem.pack(fill="x")
        for i, nombre in enumerate(("Lu", "Ma", "Mi", "Ju", "Vi", "Sa", "Do")):
            lbl = ttk.Label(dias_sem, text=nombre, width=4, anchor="center", font=("Segoe UI", 8, "bold"))
            lbl.grid(row=0, column=i, padx=1, pady=1)

        self.grid_dias = ttk.Frame(cont)
        self.grid_dias.pack(pady=(2, 6))

        foot = ttk.Frame(cont)
        foot.pack(fill="x")
        ttk.Button(foot, text="Hoy", command=self._elegir_hoy).pack(side="left")
        ttk.Button(foot, text="Cerrar", command=self.destroy).pack(side="right")

    def _cambiar_mes(self, delta: int):
        m = self.mes + delta
        if m < 1:
            self.mes = 12
            self.anio -= 1
        elif m > 12:
            self.mes = 1
            self.anio += 1
        else:
            self.mes = m
        self._dibujar_mes()

    def _dibujar_mes(self):
        for w in self.grid_dias.winfo_children():
            w.destroy()

        self.lbl_mes.configure(text=f"{MESES_ES[self.mes - 1].capitalize()} {self.anio}")
        hoy = date.today()
        cal = calendar.Calendar(firstweekday=0)

        for r, semana in enumerate(cal.monthdatescalendar(self.anio, self.mes)):
            for c, d in enumerate(semana):
                en_mes = d.month == self.mes
                es_sel = d == self.seleccionada
                es_hoy = d == hoy

                bg = "#2563eb" if es_sel else ("#dbeafe" if es_hoy else ("white" if en_mes else "#eceff3"))
                fg = "white" if es_sel else ("#111827" if en_mes else "#9ca3af")
                font = ("Segoe UI", 9, "bold" if (es_sel or es_hoy) else "normal")

                btn = tk.Button(
                    self.grid_dias,
                    text=str(d.day),
                    width=3,
                    relief="flat",
                    bg=bg,
                    fg=fg,
                    activebackground="#bfdbfe",
                    font=font,
                    cursor="hand2",
                    command=lambda fecha=d: self._elegir(fecha),
                )
                btn.grid(row=r, column=c, padx=1, pady=1)

    def _elegir(self, fecha: date):
        self.var_destino.set(formatear_fecha_es(fecha))
        self.destroy()

    def _elegir_hoy(self):
        self._elegir(date.today())
