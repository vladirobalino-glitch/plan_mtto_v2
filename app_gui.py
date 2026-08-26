# -*- coding: utf-8 -*-
"""
Dashboard Mantenimiento - interfaz grafica.

No requiere instalar NADA (ni pandas, ni openpyxl, ni pip install de ningun
tipo): usa solo la libreria estandar de Python, incluyendo tkinter, que viene
incluida en cualquier instalacion normal de Python en Windows.

Para usarlo: doble clic en 'Iniciar_Dashboard.bat' (Windows), o
    python app_gui.py
desde esta misma carpeta.
"""
import os
import sys
import threading
import traceback
import webbrowser
from tkinter import (
    Tk, Frame, Label, Button, Entry, StringVar, BooleanVar, Checkbutton, Text, END, DISABLED, NORMAL,
    filedialog, messagebox, BOTH, X, LEFT, RIGHT, W, E,
)

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from core import run_pipeline, aggregate_detallado, load_capacidad, validar_capacidad
from report import build_html
from excel_report import build_workbook
from enviar_correo import load_config_correo, enviar_reporte_por_correo

NAVY = "#1B3A5C"
GOLD = "#BB8617"
BG = "#F2F5F7"

ESPECIALIDADES = [
    ("MEC", "Mecanica"), ("ELE", "Electrica"), ("CNF", "Confiabilidad"),
    ("LIF", "Izaje"), ("LUB", "Lubricacion"), ("EXT", "Externos"),
]


class App:
    def __init__(self, root):
        self.root = root
        root.title("Dashboard Mantenimiento - desde IW37N")
        root.geometry("680x760")
        root.configure(bg=BG)

        self.archivos_iw37n = []
        self.archivo_capacidad = StringVar(value="")
        self.cap_entries = {}  # esp -> (entry_hh_dia, entry_dias)

        Label(root, text="Dashboard Mantenimiento", font=("Segoe UI", 16, "bold"),
              bg=BG, fg=NAVY).pack(pady=(16, 0))
        Label(root, text="Genera el reporte automaticamente desde tu export de IW37N",
              font=("Segoe UI", 10), bg=BG, fg="#5A6B78").pack(pady=(0, 16))

        # --- Paso 1: archivos IW37N ---
        f1 = Frame(root, bg=BG)
        f1.pack(fill=X, padx=20, pady=6)
        Label(f1, text="1) Archivo(s) IW37N (.xlsx o .csv):", bg=BG, fg=NAVY,
              font=("Segoe UI", 10, "bold")).pack(anchor=W)
        row1 = Frame(f1, bg=BG)
        row1.pack(fill=X, pady=4)
        self.lbl_archivos = Label(row1, text="(ninguno seleccionado)", bg="white",
                                   fg="#333", anchor=W, relief="solid", bd=1, padx=6, pady=4)
        self.lbl_archivos.pack(side=LEFT, fill=X, expand=True)
        Button(row1, text="Elegir...", command=self.elegir_iw37n).pack(side=RIGHT, padx=(6, 0))

        # --- Paso 2: semanas a trabajar (opcional) ---
        f2 = Frame(root, bg=BG)
        f2.pack(fill=X, padx=20, pady=6)
        Label(f2, text="2) Semana(s) a trabajar (opcional, ej: 2026WK37, 2026WK38):",
              bg=BG, fg=NAVY, font=("Segoe UI", 10, "bold")).pack(anchor=W)
        Label(f2, text="Dejar vacio = usar todas las semanas que traiga el archivo.",
              bg=BG, fg="#5A6B78", font=("Segoe UI", 8)).pack(anchor=W)
        self.txt_semanas = Entry(f2)
        self.txt_semanas.pack(fill=X, pady=4)

        # --- Paso 3: capacidad por especialidad (HH/dia x dias) ---
        f3 = Frame(root, bg=BG)
        f3.pack(fill=X, padx=20, pady=6)
        Label(f3, text="3) Capacidad disponible por especialidad (opcional):",
              bg=BG, fg=NAVY, font=("Segoe UI", 10, "bold")).pack(anchor=W)
        Label(f3, text="HH por dia (dotacion x horas) y dias trabajados esa semana. Total = HH/dia x Dias.",
              bg=BG, fg="#5A6B78", font=("Segoe UI", 8)).pack(anchor=W)

        grid = Frame(f3, bg=BG)
        grid.pack(fill=X, pady=6)
        Label(grid, text="Especialidad", bg=BG, fg=NAVY, font=("Segoe UI", 9, "bold"), width=16, anchor=W).grid(row=0, column=0, padx=2)
        Label(grid, text="HH/dia", bg=BG, fg=NAVY, font=("Segoe UI", 9, "bold"), width=10).grid(row=0, column=1, padx=2)
        Label(grid, text="Dias", bg=BG, fg=NAVY, font=("Segoe UI", 9, "bold"), width=8).grid(row=0, column=2, padx=2)
        Label(grid, text="Total semana", bg=BG, fg=NAVY, font=("Segoe UI", 9, "bold"), width=12).grid(row=0, column=3, padx=2)

        for i, (esp, nombre) in enumerate(ESPECIALIDADES, start=1):
            Label(grid, text=f"{esp} - {nombre}", bg=BG, fg="#333", width=16, anchor=W).grid(row=i, column=0, padx=2, pady=1)
            e_hh = Entry(grid, width=10, justify="center")
            e_hh.insert(0, "0")
            e_hh.grid(row=i, column=1, padx=2)
            e_dias = Entry(grid, width=8, justify="center")
            e_dias.insert(0, "5")
            e_dias.grid(row=i, column=2, padx=2)
            lbl_total = Label(grid, text="0", bg=BG, fg=GOLD, width=12, font=("Segoe UI", 9, "bold"))
            lbl_total.grid(row=i, column=3, padx=2)
            self.cap_entries[esp] = (e_hh, e_dias, lbl_total)
            e_hh.bind("<KeyRelease>", lambda ev, esp=esp: self._actualizar_total(esp))
            e_dias.bind("<KeyRelease>", lambda ev, esp=esp: self._actualizar_total(esp))

        Label(f3, text="O, si ya tienes un archivo .json de capacidad guardado:",
              bg=BG, fg="#5A6B78", font=("Segoe UI", 8)).pack(anchor=W, pady=(8, 0))
        row3 = Frame(f3, bg=BG)
        row3.pack(fill=X, pady=4)
        self.lbl_capacidad = Label(row3, text="(sin archivo de capacidad)", bg="white",
                                    fg="#333", anchor=W, relief="solid", bd=1, padx=6, pady=4)
        self.lbl_capacidad.pack(side=LEFT, fill=X, expand=True)
        Button(row3, text="Elegir...", command=self.elegir_capacidad).pack(side=RIGHT, padx=(6, 0))
        Button(row3, text="Quitar", command=self.quitar_capacidad).pack(side=RIGHT, padx=(6, 0))

        # --- Paso 4: enviar por correo (opcional) ---
        f4 = Frame(root, bg=BG)
        f4.pack(fill=X, padx=20, pady=6)
        Label(f4, text="4) Enviar por correo automaticamente (opcional):",
              bg=BG, fg=NAVY, font=("Segoe UI", 10, "bold")).pack(anchor=W)
        self.enviar_correo_var = BooleanVar(value=False)
        Checkbutton(f4, text="Enviar el reporte por correo al terminar", variable=self.enviar_correo_var,
                    bg=BG, command=self._toggle_correo).pack(anchor=W)
        row4 = Frame(f4, bg=BG)
        row4.pack(fill=X, pady=4)
        self.archivo_correo = StringVar(value="")
        self.lbl_correo = Label(row4, text="(elige tu config_correo.json)", bg="white",
                                 fg="#333", anchor=W, relief="solid", bd=1, padx=6, pady=4, state=DISABLED)
        self.lbl_correo.pack(side=LEFT, fill=X, expand=True)
        self.btn_correo = Button(row4, text="Elegir...", command=self.elegir_correo, state=DISABLED)
        self.btn_correo.pack(side=RIGHT, padx=(6, 0))

        # --- Boton generar ---
        self.btn_generar = Button(
            root, text="GENERAR DASHBOARD", command=self.generar,
            bg=GOLD, fg="white", font=("Segoe UI", 12, "bold"), pady=8,
        )
        self.btn_generar.pack(fill=X, padx=20, pady=16)

        # --- Log ---
        Label(root, text="Registro:", bg=BG, fg=NAVY, font=("Segoe UI", 9, "bold")).pack(anchor=W, padx=20)
        self.log = Text(root, height=8, bg="white", fg="#333", font=("Consolas", 9))
        self.log.pack(fill=BOTH, expand=True, padx=20, pady=(4, 16))
        self.log.config(state=DISABLED)

    def _actualizar_total(self, esp):
        e_hh, e_dias, lbl_total = self.cap_entries[esp]
        try:
            hh = float(e_hh.get().replace(",", "."))
        except ValueError:
            hh = 0
        try:
            dias = float(e_dias.get().replace(",", "."))
        except ValueError:
            dias = 0
        lbl_total.config(text=f"{hh*dias:,.0f}")

    def _capacidad_manual(self):
        """Arma {especialidad: HH_semana} a partir de los campos HH/dia x Dias
        que el usuario lleno en el punto 3. Vacio si todo quedo en cero."""
        cap = {}
        for esp, (e_hh, e_dias, _lbl) in self.cap_entries.items():
            try:
                hh = float(e_hh.get().replace(",", "."))
            except ValueError:
                hh = 0
            try:
                dias = float(e_dias.get().replace(",", "."))
            except ValueError:
                dias = 0
            total = hh * dias
            if total > 0:
                cap[esp] = total
        return cap

    def _log(self, msg):
        self.log.config(state=NORMAL)
        self.log.insert(END, msg + "\n")
        self.log.see(END)
        self.log.config(state=DISABLED)
        self.root.update_idletasks()

    def elegir_iw37n(self):
        archivos = filedialog.askopenfilenames(
            title="Selecciona el/los archivo(s) IW37N",
            filetypes=[("Excel o CSV", "*.xlsx *.csv"), ("Todos los archivos", "*.*")],
        )
        if archivos:
            self.archivos_iw37n = list(archivos)
            nombres = ", ".join(os.path.basename(a) for a in archivos)
            self.lbl_archivos.config(text=nombres)

    def elegir_capacidad(self):
        archivo = filedialog.askopenfilename(
            title="Selecciona el archivo de capacidad (JSON)",
            filetypes=[("JSON", "*.json"), ("Todos los archivos", "*.*")],
        )
        if archivo:
            self.archivo_capacidad.set(archivo)
            self.lbl_capacidad.config(text=os.path.basename(archivo))

    def quitar_capacidad(self):
        self.archivo_capacidad.set("")
        self.lbl_capacidad.config(text="(sin archivo de capacidad)")

    def _toggle_correo(self):
        if self.enviar_correo_var.get():
            self.btn_correo.config(state=NORMAL)
            self.lbl_correo.config(state=NORMAL)
        else:
            self.btn_correo.config(state=DISABLED)
            self.lbl_correo.config(state=DISABLED)

    def elegir_correo(self):
        archivo = filedialog.askopenfilename(
            title="Selecciona tu config_correo.json",
            filetypes=[("JSON", "*.json"), ("Todos los archivos", "*.*")],
        )
        if archivo:
            self.archivo_correo.set(archivo)
            self.lbl_correo.config(text=os.path.basename(archivo))

    def generar(self):
        if not self.archivos_iw37n:
            messagebox.showwarning("Falta archivo", "Primero elige al menos un archivo IW37N.")
            return
        self.btn_generar.config(state=DISABLED, text="Generando...")
        threading.Thread(target=self._generar_en_hilo, daemon=True).start()

    def _generar_en_hilo(self):
        try:
            self._log("Procesando %d archivo(s)..." % len(self.archivos_iw37n))
            semanas_txt = self.txt_semanas.get().strip()
            semanas_filtro = [s.strip() for s in semanas_txt.split(",") if s.strip()] or None

            wwk, agg = run_pipeline(self.archivos_iw37n, semanas_filtro=semanas_filtro)
            agg = aggregate_detallado(wwk)
            self._log(f"  Filas validas: {agg['n_filas']}")
            self._log(f"  Semanas trabajadas: {', '.join(agg['semanas'])}")
            self._log(f"  Total HH: {agg['suma_total']:,.1f}")

            # Prioridad: campos manuales del punto 3 si tienen algo cargado;
            # si no, el archivo .json elegido (si hay); si no, sin capacidad.
            capacidad = None
            cap_manual = self._capacidad_manual()
            if cap_manual:
                capacidad = {sem: cap_manual for sem in agg["semanas"]}
                self._log("  Capacidad ingresada manualmente: " + ", ".join(f"{k}={v:,.0f}" for k, v in cap_manual.items()))
            else:
                cap_path = self.archivo_capacidad.get()
                if cap_path:
                    capacidad = load_capacidad(cap_path)
                    self._log("  Capacidad cargada desde: " + os.path.basename(cap_path))
            validacion = validar_capacidad(agg, capacidad)

            titulo = "Dashboard Mantenimiento"
            html_out = build_html(agg, wwk, titulo=titulo, validacion=validacion)

            carpeta = os.path.dirname(os.path.abspath(self.archivos_iw37n[0]))
            salida_html = os.path.join(carpeta, "dashboard.html")
            with open(salida_html, "w", encoding="utf-8") as f:
                f.write(html_out)
            self._log(f"Dashboard HTML generado: {salida_html}")

            salida_xlsx = os.path.join(carpeta, "reporte_mantenimiento.xlsx")
            build_workbook(agg, validacion, capacidad, salida_xlsx)
            self._log(f"Reporte Excel generado: {salida_xlsx}")
            self._log("  (Hojas: KPI, DASHBOARD, VALIDACION, TABLA_AREAS, GRAFICOS, LIBRO)")

            self._log("Abriendo el dashboard HTML en el navegador...")
            webbrowser.open("file://" + salida_html)
            self._log("Abriendo el Excel...")
            try:
                os.startfile(salida_xlsx)  # Windows
            except AttributeError:
                pass  # en Windows os.startfile existe; en otros SO se omite

            if self.enviar_correo_var.get():
                cfg_path = self.archivo_correo.get()
                if not cfg_path:
                    self._log("AVISO: marcaste 'enviar por correo' pero no elegiste el archivo de configuracion. No se envio nada.")
                else:
                    self._log("Enviando por correo...")
                    try:
                        config = load_config_correo(cfg_path)
                        asunto = f"Dashboard Mantenimiento -- {', '.join(agg['semanas'])}"
                        cuerpo = (
                            f"Reporte generado automaticamente.\n\n"
                            f"Semanas: {', '.join(agg['semanas'])}\n"
                            f"Total HH: {agg['suma_total']:,.1f}\n"
                            f"Filas procesadas: {agg['n_filas']}\n\n"
                            f"Se adjunta el dashboard (HTML) y el reporte Excel."
                        )
                        enviar_reporte_por_correo(config, asunto, cuerpo, [salida_html, salida_xlsx])
                        self._log("Correo enviado a: " + ", ".join(config["destinatarios"]))
                    except Exception as e:
                        self._log("ERROR al enviar el correo: " + str(e))
                        messagebox.showerror("Error al enviar correo", str(e))
        except Exception as e:
            self._log("ERROR: " + str(e))
            self._log(traceback.format_exc())
            messagebox.showerror("Error", str(e))
        finally:
            self.btn_generar.config(state=NORMAL, text="GENERAR DASHBOARD")


def main():
    root = Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()

