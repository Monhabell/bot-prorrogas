"""
Ventana para usar el bot de prórrogas sin recordar comandos.
Se abre con doble clic en  INICIAR_BOT.bat

Cada acción abre una consola aparte donde corre el bot (ahí se presiona Enter
para confirmar cada Guardar, igual que antes).
"""

import configparser
import os
import re
import subprocess
import sys
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

AQUI = Path(__file__).resolve().parent
CONFIG = AQUI / "config.ini"
BOT = AQUI / "bot_prorrogas.py"
MESES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO",
         "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]


TIPOS = ["Prórroga del mes (anexo + fecha)", "Contrato inicial", "Otro tipo de anexo"]
TIPO_ARG = dict(zip(TIPOS, ["prorroga", "contrato", "otro"]))
ESTADO = AQUI / "interfaz_estado.json"


def leer_estado():
    """Últimas opciones usadas en la ventana (carpeta, tipo, etc.)."""
    import json
    try:
        return json.loads(ESTADO.read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001
        return {}


def guardar_estado(datos):
    import json
    ESTADO.write_text(json.dumps(datos, ensure_ascii=False, indent=1), encoding="utf-8")


def python_consola():
    """python.exe (no pythonw.exe) para que la consola del bot muestre todo."""
    exe = Path(sys.executable)
    if exe.name.lower() == "pythonw.exe":
        exe = exe.with_name("python.exe")
    return str(exe)


# ----------------------------------------------------------------------------- config.ini

def leer_config():
    cfg = configparser.ConfigParser()
    cfg.read(CONFIG, encoding="utf-8")
    return cfg


def guardar_config(ruta, hoja, anio, mes):
    """Cambia solo esas líneas de config.ini, conservando comentarios y el resto."""
    texto = CONFIG.read_text(encoding="utf-8")
    cambios = {"ruta": ruta, "hoja": hoja, "anio": str(anio), "mes": str(mes), "mes_anexo": str(mes)}
    for clave, valor in cambios.items():
        texto, n = re.subn(rf"(?m)^{clave}\s*=.*$", lambda _m: f"{clave} = {valor}", texto, count=1)
        if n == 0:
            raise RuntimeError(f"No encontré la línea '{clave} =' en config.ini")
    CONFIG.write_text(texto, encoding="utf-8")


def hojas_del_excel(ruta):
    import openpyxl
    wb = openpyxl.load_workbook(ruta, read_only=True)
    try:
        return wb.sheetnames
    finally:
        wb.close()


# ----------------------------------------------------------------------------- ventana

def version_actual():
    try:
        import version
        return version.VERSION
    except Exception:  # noqa: BLE001
        return "?"


def asegurar_config():
    """Primera vez en un computador nuevo: crea config.ini a partir de config.ejemplo.ini."""
    if not CONFIG.exists():
        import shutil
        shutil.copy(AQUI / "config.ejemplo.ini", CONFIG)
        return True
    return False


class App(tk.Tk):
    def __init__(self, revisar_actualizaciones=True):
        super().__init__()
        self.title(f"Bot de prórrogas — Talento Humano GESI  (versión {version_actual()})")
        self.resizable(False, False)
        config_nueva = asegurar_config()
        cfg = leer_config()

        self.var_ruta = tk.StringVar(value=cfg.get("excel", "ruta", fallback=""))
        self.var_hoja = tk.StringVar(value=cfg.get("excel", "hoja", fallback=""))
        self.var_anio = tk.StringVar(value=cfg.get("proceso", "anio", fallback="2026"))
        mes = cfg.getint("proceso", "mes", fallback=12)
        self.var_mes = tk.StringVar(value=MESES[mes - 1])
        self.var_doc = tk.StringVar()
        self.var_verif = tk.StringVar()
        self.var_confirmar = tk.BooleanVar(value=False)

        pad = {"padx": 10, "pady": 4}
        raiz = ttk.Frame(self, padding=12)
        raiz.grid()

        # --- 1. Mes y Excel
        f1 = ttk.LabelFrame(raiz, text=" 1. ¿Qué mes vas a subir? ", padding=8)
        f1.grid(sticky="ew", **pad)
        ttk.Label(f1, text="Excel:").grid(row=0, column=0, sticky="w")
        ttk.Entry(f1, textvariable=self.var_ruta, width=62).grid(row=0, column=1, columnspan=3, sticky="w")
        ttk.Button(f1, text="Buscar…", command=self.buscar_excel).grid(row=0, column=4, padx=4)
        ttk.Label(f1, text="Hoja:").grid(row=1, column=0, sticky="w", pady=4)
        self.combo_hoja = ttk.Combobox(f1, textvariable=self.var_hoja, width=24)
        self.combo_hoja.grid(row=1, column=1, sticky="w")
        ttk.Label(f1, text="Mes prórroga:").grid(row=1, column=2, sticky="e")
        ttk.Combobox(f1, textvariable=self.var_mes, values=MESES, width=12, state="readonly").grid(row=1, column=3, sticky="w")
        ttk.Label(f1, text="Año:").grid(row=2, column=0, sticky="w")
        ttk.Spinbox(f1, textvariable=self.var_anio, from_=2025, to=2035, width=8).grid(row=2, column=1, sticky="w")
        ttk.Button(f1, text="Guardar mes", command=self.guardar).grid(row=2, column=3, sticky="w", pady=4)
        ttk.Label(f1, foreground="#2F5597", justify="left",
                  text="La hoja necesita estas columnas (en cualquier orden, encabezado en una de las primeras filas):\n"
                       "   CEDULA   ·   NOMBRE   ·   CONTRATO   ·   FECHA FINAL (opcional: la fecha se toma de la prórroga)").grid(
            row=3, column=0, columnspan=5, sticky="w", pady=(6, 2))
        fb = ttk.Frame(f1)
        fb.grid(row=4, column=0, columnspan=5, sticky="w")
        ttk.Button(fb, text="Comprobar Excel", command=self.comprobar_excel).pack(side="left")
        ttk.Button(fb, text="Crear plantilla de Excel", command=self.crear_plantilla).pack(side="left", padx=6)
        self.after(100, self.cargar_hojas)

        # --- 1b. Origen de los documentos
        est = leer_estado()
        self.var_origen = tk.StringVar(value=est.get("origen", "trakio"))
        self.var_carpeta = tk.StringVar(value=est.get("carpeta", ""))
        self.var_por = tk.StringVar(value=est.get("por", "documento"))
        self.var_tipo = tk.StringVar(value=est.get("tipo", TIPOS[0]))
        self.var_tipo_nombre = tk.StringVar(value=est.get("tipo_nombre", ""))
        self.var_obs = tk.StringVar(value=est.get("observacion", ""))

        fo = ttk.LabelFrame(raiz, text=" ¿De dónde salen los PDF y qué se sube? ", padding=8)
        fo.grid(sticky="ew", **pad)
        ttk.Radiobutton(fo, text="Trakio (solo prórrogas)", value="trakio", variable=self.var_origen,
                        command=self.refrescar_origen).grid(row=0, column=0, sticky="w")
        ttk.Radiobutton(fo, text="Una carpeta:", value="carpeta", variable=self.var_origen,
                        command=self.refrescar_origen).grid(row=1, column=0, sticky="w")
        self.ent_carpeta = ttk.Entry(fo, textvariable=self.var_carpeta, width=52)
        self.ent_carpeta.grid(row=1, column=1, columnspan=3, sticky="w")
        self.btn_carpeta = ttk.Button(fo, text="Buscar…", command=self.buscar_carpeta)
        self.btn_carpeta.grid(row=1, column=4, padx=4)

        ttk.Label(fo, text="El nombre del archivo trae:").grid(row=2, column=0, sticky="e", pady=4)
        self.rb_doc = ttk.Radiobutton(fo, text="N° de documento (65781935.pdf)", value="documento", variable=self.var_por)
        self.rb_doc.grid(row=2, column=1, sticky="w")
        self.rb_con = ttk.Radiobutton(fo, text="N° de contrato (4342-2026.pdf)", value="contrato", variable=self.var_por)
        self.rb_con.grid(row=2, column=2, columnspan=2, sticky="w")

        ttk.Label(fo, text="Tipo de documento:").grid(row=3, column=0, sticky="e")
        self.combo_tipo = ttk.Combobox(fo, textvariable=self.var_tipo, values=TIPOS, width=34, state="readonly")
        self.combo_tipo.grid(row=3, column=1, columnspan=2, sticky="w")
        self.combo_tipo.bind("<<ComboboxSelected>>", lambda _e: self.refrescar_origen())

        ttk.Label(fo, text="Tipo de anexo (Otro):").grid(row=4, column=0, sticky="e", pady=4)
        self.ent_tipo_nombre = ttk.Entry(fo, textvariable=self.var_tipo_nombre, width=24)
        self.ent_tipo_nombre.grid(row=4, column=1, sticky="w")
        self.btn_tipos = ttk.Button(fo, text="Ver tipos del aplicativo", command=self.listar_tipos)
        self.btn_tipos.grid(row=4, column=2, sticky="w")
        ttk.Label(fo, text="Observación empieza con:").grid(row=5, column=0, sticky="e")
        self.ent_obs = ttk.Entry(fo, textvariable=self.var_obs, width=24)
        self.ent_obs.grid(row=5, column=1, sticky="w")
        ttk.Label(fo, foreground="#555", text="(vacío = el tipo; se agrega _CPS_<contrato>)").grid(
            row=5, column=2, columnspan=3, sticky="w")
        self.refrescar_origen()

        # --- 2. Chrome
        f2 = ttk.LabelFrame(raiz, text=" 2. Abrir Chrome e iniciar sesión ", padding=8)
        f2.grid(sticky="ew", **pad)
        ttk.Button(f2, text="Abrir Chrome del bot", command=self.abrir_chrome, width=26).grid(row=0, column=0)
        ttk.Label(f2, text="Inicia sesión en Talento Humano (usuario, clave y código)\n"
                           "y deja esa ventana abierta.").grid(row=0, column=1, sticky="w", padx=10)

        # --- 3. Ejecutar
        f3 = ttk.LabelFrame(raiz, text=" 3. Ejecutar (siempre en este orden) ", padding=8)
        f3.grid(sticky="ew", **pad)
        ttk.Label(f3, text="PDF escaneados ya revisados a mano (documentos separados por coma):").grid(
            row=0, column=0, columnspan=3, sticky="w")
        ttk.Entry(f3, textvariable=self.var_verif, width=70).grid(row=1, column=0, columnspan=3, sticky="w", pady=(0, 8))

        ttk.Button(f3, text="A. Revisar (no guarda nada)", width=30, command=self.revisar).grid(row=2, column=0, sticky="w")
        ttk.Label(f3, text="Mira el reporte y verifica que todo tenga sentido.").grid(row=2, column=1, columnspan=2, sticky="w")

        ttk.Button(f3, text="B. Probar con UNA persona", width=30, command=self.una).grid(row=3, column=0, sticky="w", pady=4)
        ttk.Label(f3, text="Documento:").grid(row=3, column=1, sticky="e")
        ttk.Entry(f3, textvariable=self.var_doc, width=16).grid(row=3, column=2, sticky="w")

        ttk.Button(f3, text="C. Aplicar a TODOS", width=30, command=self.todos).grid(row=4, column=0, sticky="w")
        ttk.Checkbutton(f3, text="Preguntar (Enter) antes de cada Guardar, para ir paso a paso",
                        variable=self.var_confirmar).grid(row=4, column=1, columnspan=2, sticky="w")

        # --- Verificar documentos completos
        fv = ttk.LabelFrame(raiz, text=" Verificar documentos completos (no guarda nada) ", padding=8)
        fv.grid(sticky="ew", **pad)
        self.var_exigir_prorroga = tk.BooleanVar(value=True)
        ttk.Button(fv, text="D. Verificar a TODOS", width=30, command=self.verificar_documentos).grid(row=0, column=0, sticky="w")
        ttk.Label(fv, text="Revisa en Talento Humano los anexos de cada persona y\n"
                           "hace un Excel con quién está completo y qué le falta.").grid(row=0, column=1, sticky="w", padx=10)
        ttk.Checkbutton(fv, text="Exigir también la prórroga del mes", variable=self.var_exigir_prorroga).grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(4, 0))

        # --- 4. Resultados
        f4 = ttk.LabelFrame(raiz, text=" 4. Resultados ", padding=8)
        f4.grid(sticky="ew", **pad)
        ttk.Button(f4, text="Abrir último reporte", width=22, command=self.ultimo_reporte).grid(row=0, column=0, padx=3)
        ttk.Button(f4, text="Ver log", width=14, command=lambda: self.abrir(AQUI / "bot_prorrogas.log")).grid(row=0, column=1, padx=3)
        ttk.Button(f4, text="Carpeta del bot", width=16, command=lambda: self.abrir(AQUI)).grid(row=0, column=2, padx=3)
        ttk.Button(f4, text="PDF descargados", width=16,
                   command=lambda: self.abrir(AQUI / "pdfs_descargados")).grid(row=0, column=3, padx=3)

        ttk.Label(raiz, foreground="#555",
                  text="El bot corre en una ventana negra aparte y hace todo solo. Puedes ver el avance ahí.").grid(
            sticky="w", padx=10, pady=(6, 0))

        f5 = ttk.Frame(raiz)
        f5.grid(sticky="ew", padx=10, pady=(8, 0))
        ttk.Button(f5, text="¿Cómo funciona? (verificación y archivos)", command=self.mostrar_guia).pack(side="left")
        ttk.Button(f5, text="Buscar actualizaciones", command=lambda: self.buscar_actualizacion(True)).pack(side="left", padx=6)
        ttk.Button(f5, text="⏱ Cargar HORAS…", command=lambda: VentanaHoras(self)).pack(side="left")
        self.lbl_version = ttk.Label(f5, foreground="#555", text=f"Versión {version_actual()}")
        self.lbl_version.pack(side="right")

        if config_nueva:
            self.after(300, lambda: messagebox.showinfo(
                "Primera vez", "Se creó config.ini. Escoge tu Excel y la hoja en la sección 1 y da clic en 'Guardar mes'.\n"
                               "Para usar Trakio, pide el token y pégalo en config.ini."))
        if not ESTADO.exists() or leer_estado().get("guia_vista") != version_actual():
            self.after(600, self.mostrar_guia)
        if leer_estado().get("ver_cambios"):
            est = leer_estado()
            est["ver_cambios"] = False
            guardar_estado(est)
            self.after(900, lambda: self.mostrar_guia("CAMBIOS.md", f"Novedades de la versión {version_actual()}"))
        if revisar_actualizaciones:
            self.after(1500, lambda: self.buscar_actualizacion(False))

    # --- guía y actualizaciones
    def mostrar_guia(self, archivo="GUIA.md", titulo="¿Cómo funciona el bot?"):
        if archivo == "GUIA.md":
            est = leer_estado()
            est["guia_vista"] = version_actual()
            guardar_estado(est)
        ruta = AQUI / archivo
        texto = ruta.read_text(encoding="utf-8") if ruta.exists() else f"No encuentro {archivo}."
        v = tk.Toplevel(self)
        v.title(titulo)
        v.geometry("820x640")
        caja = tk.Text(v, wrap="word", font=("Segoe UI", 10), padx=14, pady=10)
        barra = ttk.Scrollbar(v, command=caja.yview)
        caja.configure(yscrollcommand=barra.set)
        barra.pack(side="right", fill="y")
        caja.pack(fill="both", expand=True)
        caja.tag_configure("h1", font=("Segoe UI", 15, "bold"), spacing3=6)
        caja.tag_configure("h2", font=("Segoe UI", 12, "bold"), foreground="#2F5597", spacing1=10, spacing3=4)
        caja.tag_configure("h3", font=("Segoe UI", 10, "bold"), spacing1=6)
        caja.tag_configure("mono", font=("Consolas", 10), background="#F2F2F2")
        en_codigo = False
        for linea in texto.splitlines():
            if linea.startswith("```"):
                en_codigo = not en_codigo
                continue
            if en_codigo:
                caja.insert("end", linea + "\n", "mono")
            elif linea.startswith("### "):
                caja.insert("end", linea[4:] + "\n", "h3")
            elif linea.startswith("## "):
                caja.insert("end", linea[3:] + "\n", "h2")
            elif linea.startswith("# "):
                caja.insert("end", linea[2:] + "\n", "h1")
            elif linea.strip() == "---":
                caja.insert("end", "\n")
            elif linea.startswith("|"):
                celdas = [c.strip().replace("**", "").replace("`", "") for c in linea.strip().strip("|").split("|")]
                if all(set(c) <= set("-: ") for c in celdas):
                    continue  # línea |---|---| de la tabla
                caja.insert("end", "   " + "   ·   ".join(celdas) + "\n",
                            "h3" if not caja.get("end-2l", "end-1c").startswith("   ") else ())
            else:
                caja.insert("end", linea.replace("**", "").replace("`", "") + "\n")
        caja.configure(state="disabled")

    def buscar_actualizacion(self, manual):
        import threading

        def trabajo():
            try:
                import actualizador
                hay = actualizador.buscar()
                self.after(0, lambda: self._ofrecer(hay, manual))
            except Exception as e:  # noqa: BLE001 - sin internet o GitHub no responde
                if manual:
                    self.after(0, lambda: messagebox.showwarning(
                        "Actualizaciones", f"No pude revisar si hay versión nueva:\n{e}"))
        threading.Thread(target=trabajo, daemon=True).start()

    def _ofrecer(self, hay, manual):
        if not hay:
            if manual:
                messagebox.showinfo("Actualizaciones", f"Ya tienes la última versión ({version_actual()}).")
            return
        etiqueta, nueva = hay
        if not messagebox.askyesno("Actualización disponible",
                                   f"Hay una versión nueva del bot.\n\nInstalada: {version_actual()}\nNueva: {nueva}\n\n"
                                   "Tu config.ini, reportes y PDF no se tocan.\n¿Actualizar ahora?"):
            return
        self.lbl_version.configure(text="Actualizando…")
        self.update_idletasks()
        try:
            import actualizador
            cambiados = actualizador.aplicar(etiqueta)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("Actualizaciones", f"No se pudo actualizar:\n{e}")
            self.lbl_version.configure(text=f"Versión {version_actual()}")
            return
        messagebox.showinfo("Actualizado", f"Listo: versión {nueva}.\nArchivos actualizados: {len(cambiados)}.\n\n"
                                           "La ventana se va a reiniciar y te mostrará las novedades.")
        est = leer_estado()
        est["ver_cambios"] = True
        guardar_estado(est)
        subprocess.Popen([sys.executable, str(Path(__file__).resolve())], cwd=AQUI)
        self.destroy()

    # --- utilidades
    def abrir(self, ruta):
        if not Path(ruta).exists():
            messagebox.showinfo("No existe", f"Todavía no existe:\n{ruta}")
            return
        os.startfile(ruta)

    def buscar_excel(self):
        ruta = filedialog.askopenfilename(title="Excel de Talento Humano",
                                          filetypes=[("Excel", "*.xlsx *.xlsm")])
        if ruta:
            self.var_ruta.set(str(Path(ruta)))
            self.cargar_hojas()

    def cargar_hojas(self):
        ruta = self.var_ruta.get().strip()
        if not ruta or not Path(ruta).exists():
            return
        try:
            hojas = hojas_del_excel(ruta)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("Excel", f"No pude abrir el Excel:\n{e}")
            return
        self.combo_hoja["values"] = hojas
        mes_txt = f"{self.var_mes.get()} {self.var_anio.get()}"
        if self.var_hoja.get() not in hojas and mes_txt in [h.strip() for h in hojas]:
            self.var_hoja.set(next(h for h in hojas if h.strip() == mes_txt))

    def comprobar_excel(self):
        """Muestra qué columna usa el bot para cada dato y cuántas personas encontró."""
        ruta, hoja = self.var_ruta.get().strip(), self.var_hoja.get()
        if not Path(ruta).exists() or not hoja:
            messagebox.showerror("Excel", "Escoge primero el Excel y la hoja.")
            return
        try:
            from bot_prorrogas import analizar_excel
            a = analizar_excel(ruta, hoja)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("Excel", f"La hoja '{hoja}' no sirve todavía:\n\n{e}")
            return
        nombres = {"documento": "Cédula", "nombre": "Nombre", "contrato": "Contrato", "fecha_final": "Fecha final"}
        lineas = [f"Encabezado en la fila {a['fila_encabezado']}.", ""]
        for campo, txt in nombres.items():
            if campo in a["columnas"]:
                lineas.append(f"✔ {txt}:  columna {a['columnas'][campo]}")
            elif campo == "fecha_final":
                lineas.append("— Fecha final: no está (no hace falta: la fecha se toma de la prórroga).")
            else:
                lineas.append(f"— {txt}: no está (no es obligatoria)")
        lineas += ["", f"Personas encontradas: {len(a['personas'])}"]
        if a["ignoradas"]:
            lineas.append(f"Filas ignoradas (cédula no numérica o sin contrato): {a['ignoradas']}")
        if a["personas"]:
            p = a["personas"][0]
            lineas += ["", "Primera persona:", f"   {p['documento']}  {p['nombre']}  —  contrato {p['contrato']}"
                       + (f"  —  fecha final {p['fecha_final']:%d/%m/%Y}" if p["fecha_final"] else "")]
        messagebox.showinfo("Comprobar Excel", "\n".join(lineas))

    def crear_plantilla(self):
        hoja = f"{self.var_mes.get()} {self.var_anio.get()}"
        ruta = filedialog.asksaveasfilename(title="Guardar plantilla", defaultextension=".xlsx",
                                            initialfile=f"Plantilla prorrogas {hoja}.xlsx",
                                            filetypes=[("Excel", "*.xlsx")])
        if not ruta:
            return
        import openpyxl
        from openpyxl.styles import Font, PatternFill
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = hoja
        ws.append(["CEDULA", "NOMBRE", "CONTRATO", "FECHA FINAL"])
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="2F5597")
        for col, ancho in zip("ABCD", (16, 40, 16, 14)):
            ws.column_dimensions[col].width = ancho
        for fila in range(2, 501):
            ws.cell(fila, 1).number_format = "@"          # cédula como texto (sin decimales ni notación científica)
            ws.cell(fila, 4).number_format = "DD/MM/YYYY"
        ws.freeze_panes = "A2"
        inst = wb.create_sheet("INSTRUCCIONES")
        for linea in [
            "Cómo llenar la hoja",
            "",
            "CEDULA: solo números, sin puntos ni espacios. Ej: 65781935",
            "NOMBRE: nombre completo (solo para el reporte).",
            "CONTRATO: número y año del contrato, como está en Talento Humano. Ej: 4342-2026 (también vale CPS-4342-2026).",
            "FECHA FINAL (opcional): nueva fecha de terminación, día/mes/año. Ej: 31/12/2026.",
            "     El bot toma la fecha de la prórroga (PDF); esta columna solo se usa con PDF escaneados.",
            "",
            "Una fila por persona. No deje filas en blanco en medio.",
            "Puede cambiar el nombre de la hoja; en el bot escoja esa hoja.",
        ]:
            inst.append([linea])
        inst["A1"].font = Font(bold=True, size=13)
        inst.column_dimensions["A"].width = 110
        try:
            wb.save(ruta)
        except PermissionError:
            messagebox.showerror("Plantilla", "No pude guardar: ¿tienes ese archivo abierto en Excel?")
            return
        if messagebox.askyesno("Plantilla", f"Plantilla creada:\n{ruta}\n\n¿Usarla en el bot y abrirla para llenarla?"):
            self.var_ruta.set(str(Path(ruta)))
            self.var_hoja.set(hoja)
            self.cargar_hojas()
            os.startfile(ruta)

    def guardar(self, avisar=True):
        ruta, hoja = self.var_ruta.get().strip(), self.var_hoja.get()
        if not Path(ruta).exists():
            messagebox.showerror("Excel", "No encuentro el archivo de Excel.")
            return False
        if not hoja:
            messagebox.showerror("Hoja", "Escoge la hoja del Excel.")
            return False
        try:
            anio = int(self.var_anio.get())
        except ValueError:
            messagebox.showerror("Año", "El año no es un número.")
            return False
        mes = MESES.index(self.var_mes.get()) + 1
        if MESES[mes - 1] not in hoja.upper() and not messagebox.askyesno(
                "Revisa", f"La hoja '{hoja}' no dice {MESES[mes - 1]}.\n¿Seguir de todos modos?"):
            return False
        guardar_config(ruta, hoja, anio, mes)
        if avisar:
            messagebox.showinfo("Listo", f"Configurado: hoja '{hoja}', prórroga de {MESES[mes - 1]} {anio}.")
        return True

    def abrir_chrome(self):
        subprocess.Popen(["cmd", "/c", str(AQUI / "abrir_chrome_bot.bat")], cwd=AQUI,
                         creationflags=subprocess.CREATE_NO_WINDOW)

    def refrescar_origen(self):
        carpeta = self.var_origen.get() == "carpeta"
        if not carpeta:
            self.var_tipo.set(TIPOS[0])  # Trakio solo tiene prórrogas
        otro = self.var_tipo.get() == TIPOS[2]
        for w in (self.ent_carpeta, self.btn_carpeta, self.rb_doc, self.rb_con):
            w.configure(state="normal" if carpeta else "disabled")
        self.combo_tipo.configure(state="readonly" if carpeta else "disabled")
        self.ent_tipo_nombre.configure(state="normal" if otro else "disabled")
        self.ent_obs.configure(state="normal" if carpeta and self.var_tipo.get() != TIPOS[0] else "disabled")

    def buscar_carpeta(self):
        ruta = filedialog.askdirectory(title="Carpeta con los PDF")
        if ruta:
            self.var_carpeta.set(str(Path(ruta)))

    def args_origen(self):
        """Argumentos del bot según el origen escogido; None si falta algo."""
        est = leer_estado()
        est.update({"origen": self.var_origen.get(), "carpeta": self.var_carpeta.get(), "por": self.var_por.get(),
                    "tipo": self.var_tipo.get(), "tipo_nombre": self.var_tipo_nombre.get(),
                    "observacion": self.var_obs.get()})
        guardar_estado(est)
        if self.var_origen.get() == "trakio":
            return []
        carpeta = self.var_carpeta.get().strip()
        if not carpeta or not Path(carpeta).is_dir():
            messagebox.showerror("Carpeta", "Escoge la carpeta donde están los PDF.")
            return None
        args = ["--carpeta", carpeta, "--por", self.var_por.get(), "--tipo", TIPO_ARG[self.var_tipo.get()]]
        if self.var_tipo.get() == TIPOS[2]:
            if not self.var_tipo_nombre.get().strip():
                messagebox.showerror("Tipo de anexo", "Escribe el tipo de anexo (usa 'Ver tipos del aplicativo').")
                return None
            args += ["--tipo-nombre", self.var_tipo_nombre.get().strip()]
        if self.var_obs.get().strip() and self.var_tipo.get() != TIPOS[0]:
            args += ["--observacion", self.var_obs.get().strip()]
        return args

    def listar_tipos(self):
        self.correr(["--listar-tipos"], "Tipos de anexo del aplicativo", con_origen=False)

    def correr(self, args, titulo, con_origen=True):
        if not self.guardar(avisar=False):
            return
        if con_origen:
            extra = self.args_origen()
            if extra is None:
                return
            args = args + extra
        for d in [x.strip() for x in self.var_verif.get().replace(";", ",").split(",") if x.strip()]:
            args += ["--verificado", d]
        subprocess.Popen([python_consola(), str(Path(__file__).resolve()), "--consola", titulo, *args],
                         cwd=AQUI, creationflags=subprocess.CREATE_NEW_CONSOLE)

    # --- acciones
    def revisar(self):
        self.correr([], "REVISAR (no guarda nada)")

    def una(self):
        doc = self.var_doc.get().strip()
        if not re.fullmatch(r"\d{5,12}", doc):
            messagebox.showerror("Documento", "Escribe el número de documento de la persona.")
            return
        self.correr(["--aplicar", "--solo", doc] + (["--confirmar"] if self.var_confirmar.get() else []),
                   f"APLICAR a {doc}")

    def todos(self):
        paso = self.var_confirmar.get()
        aviso = ("Va a GUARDAR en Talento Humano para todas las personas de la hoja"
                 + (", pidiendo Enter antes de cada Guardar." if paso else " DE UNA VEZ, sin preguntar en cada registro.")
                 + "\n\n¿Ya corriste Revisar y probaste con una persona?")
        if not messagebox.askyesno("Aplicar a todos", aviso, icon="warning"):
            return
        self.correr(["--aplicar"] + (["--confirmar"] if paso else []), "APLICAR a TODOS")

    def verificar_documentos(self):
        args = ["--auditar"] + ([] if self.var_exigir_prorroga.get() else ["--sin-prorroga"])
        doc = self.var_doc.get().strip()
        if re.fullmatch(r"\d{5,12}", doc) and messagebox.askyesno(
                "Verificar", f"¿Verificar solo a {doc}?\n(No = verificar a todas las personas de la hoja)"):
            args += ["--solo", doc]
        self.correr(args, "VERIFICAR DOCUMENTOS", con_origen=False)

    def ultimo_reporte(self):
        reportes = sorted(AQUI.glob("reporte_*.xlsx"), key=lambda p: p.stat().st_mtime)
        if not reportes:
            messagebox.showinfo("Reporte", "Todavía no hay reportes.")
            return
        os.startfile(reportes[-1])


class VentanaHoras(tk.Toplevel):
    """Cargue de horas: generar la plantilla desde el Excel, revisarla y cargarla en Talento Humano."""

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title("Cargar horas — Talento Humano")
        self.resizable(False, False)
        est = leer_estado()
        self.var_excel = tk.StringVar(value=est.get("horas_excel", r"D:\Perfil\Documentos\EXEL TALENTO HUMANO\EXEL FINAL PARA CARGUE.xlsx"))
        self.var_hoja = tk.StringVar(value=est.get("horas_hoja", ""))
        self.var_plantilla = tk.StringVar(value=est.get("horas_plantilla", ""))
        self.var_doc = tk.StringVar(value=app.var_doc.get())
        pad = {"padx": 10, "pady": 5}
        r = ttk.Frame(self, padding=12)
        r.grid()

        f1 = ttk.LabelFrame(r, text=" 1. Generar la plantilla de horas ", padding=8)
        f1.grid(sticky="ew", **pad)
        ttk.Label(f1, text="Excel de horas:").grid(row=0, column=0, sticky="w")
        ttk.Entry(f1, textvariable=self.var_excel, width=60).grid(row=0, column=1, sticky="w")
        ttk.Button(f1, text="Buscar…", command=self.buscar_excel).grid(row=0, column=2, padx=4)
        ttk.Label(f1, text="Hoja:").grid(row=1, column=0, sticky="w", pady=4)
        self.combo = ttk.Combobox(f1, textvariable=self.var_hoja, width=28)
        self.combo.grid(row=1, column=1, sticky="w")
        ttk.Label(f1, text=f"Mes: {app.var_mes.get()} {app.var_anio.get()}  (se cambia en la ventana principal)",
                  foreground="#555").grid(row=2, column=1, sticky="w")
        ttk.Button(f1, text="Generar plantilla", command=self.generar).grid(row=1, column=2, padx=4)
        ttk.Label(f1, foreground="#2F5597", justify="left", text=(
            "Toma CEDULA, NOMBRE, CONTRATO y las columnas HORAS / ADICIONALES / total masivas del mes.\n"
            "Con adicionales pone la novedad 'pago horas adicionales'; sin adicionales, 'Sin novedad'.\n"
            "Proceso, Acción, Entorno, Nivel, Zona, Localidad y Perfil: vacíos = se copian del mes anterior en TH.")
        ).grid(row=3, column=0, columnspan=3, sticky="w", pady=(6, 0))

        f2 = ttk.LabelFrame(r, text=" 2. Revisar y cargar ", padding=8)
        f2.grid(sticky="ew", **pad)
        ttk.Label(f2, text="Plantilla:").grid(row=0, column=0, sticky="w")
        ttk.Entry(f2, textvariable=self.var_plantilla, width=60).grid(row=0, column=1, columnspan=2, sticky="w")
        ttk.Button(f2, text="Buscar…", command=self.buscar_plantilla).grid(row=0, column=3, padx=4)
        ttk.Button(f2, text="Abrir plantilla", command=lambda: self.app.abrir(self.var_plantilla.get())).grid(
            row=1, column=1, sticky="w", pady=4)
        ttk.Button(f2, text="A. Revisar horas (no guarda nada)", width=34, command=lambda: self.correr("revisar")).grid(
            row=2, column=0, columnspan=2, sticky="w", pady=2)
        ttk.Button(f2, text="B. Cargar a UNA persona", width=34, command=lambda: self.correr("una")).grid(
            row=3, column=0, columnspan=2, sticky="w", pady=2)
        ttk.Label(f2, text="Documento:").grid(row=3, column=2, sticky="e")
        ttk.Entry(f2, textvariable=self.var_doc, width=16).grid(row=3, column=3, sticky="w")
        ttk.Button(f2, text="C. Cargar horas a TODOS", width=34, command=lambda: self.correr("todos")).grid(
            row=4, column=0, columnspan=2, sticky="w", pady=2)
        ttk.Label(f2, foreground="#555", text="No carga dos veces el mismo mes. Al terminar: 'Abrir último reporte'.").grid(
            row=5, column=0, columnspan=4, sticky="w", pady=(6, 0))
        ttk.Button(f2, text="Abrir último reporte de horas", command=self.ultimo_reporte).grid(
            row=6, column=0, columnspan=2, sticky="w", pady=(4, 0))
        self.after(100, self.cargar_hojas)

    def guardar_estado(self):
        est = leer_estado()
        est.update(horas_excel=self.var_excel.get(), horas_hoja=self.var_hoja.get(), horas_plantilla=self.var_plantilla.get())
        guardar_estado(est)

    def buscar_excel(self):
        ruta = filedialog.askopenfilename(parent=self, title="Excel de horas", filetypes=[("Excel", "*.xlsx *.xlsm")])
        if ruta:
            self.var_excel.set(str(Path(ruta)))
            self.cargar_hojas()

    def buscar_plantilla(self):
        ruta = filedialog.askopenfilename(parent=self, title="Plantilla de horas", filetypes=[("Excel", "*.xlsx")])
        if ruta:
            self.var_plantilla.set(str(Path(ruta)))
            self.guardar_estado()

    def cargar_hojas(self):
        ruta = self.var_excel.get().strip()
        if not ruta or not Path(ruta).exists():
            return
        try:
            hojas = hojas_del_excel(ruta)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("Excel", f"No pude abrir el Excel:\n{e}", parent=self)
            return
        self.combo["values"] = hojas
        if self.var_hoja.get() not in hojas:
            mes_txt = f"{self.app.var_mes.get()} {self.app.var_anio.get()}"
            self.var_hoja.set(next((h for h in hojas if h.strip() == mes_txt), hojas[0]))

    def generar(self):
        ruta, hoja = self.var_excel.get().strip(), self.var_hoja.get()
        if not Path(ruta).exists() or not hoja:
            messagebox.showerror("Plantilla", "Escoge el Excel de horas y la hoja.", parent=self)
            return
        anio, mes_txt = int(self.app.var_anio.get()), self.app.var_mes.get()
        mes = MESES.index(mes_txt) + 1
        salida = filedialog.asksaveasfilename(parent=self, title="Guardar plantilla de horas", defaultextension=".xlsx",
                                              initialdir=str(Path(ruta).parent),
                                              initialfile=f"Plantilla horas {mes_txt} {anio}.xlsx",
                                              filetypes=[("Excel", "*.xlsx")])
        if not salida:
            return
        try:
            import horas
            _ruta, n = horas.generar_plantilla(ruta, hoja, anio, mes, salida)
        except PermissionError:
            messagebox.showerror("Plantilla", "No pude guardar: ¿tienes ese archivo abierto en Excel?", parent=self)
            return
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("Plantilla", f"No pude generar la plantilla:\n{e}", parent=self)
            return
        self.var_plantilla.set(str(Path(salida)))
        self.guardar_estado()
        messagebox.showinfo("Plantilla", f"Plantilla creada con {n} personas.\n\nSe va a abrir: revísala, corrige lo que "
                                         "haga falta, guárdala y ciérrala.\nDespués usa 'A. Revisar horas'.", parent=self)
        os.startfile(salida)

    def correr(self, modo):
        plantilla = self.var_plantilla.get().strip()
        if not plantilla or not Path(plantilla).exists():
            messagebox.showerror("Horas", "Escoge la plantilla de horas (o genérala en el paso 1).", parent=self)
            return
        import horas
        try:
            es = horas.es_plantilla(plantilla)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("Horas", f"No pude abrir el archivo:\n{e}", parent=self)
            return
        if not es:
            # Escogieron el Excel de horas en vez de la plantilla: se genera y se abre para revisarla.
            try:
                nueva = horas.preparar(plantilla, int(self.app.var_anio.get()), MESES.index(self.app.var_mes.get()) + 1)
            except Exception as e:  # noqa: BLE001
                messagebox.showerror("Horas", f"Ese archivo no es una plantilla de horas y no pude generarla:\n{e}",
                                     parent=self)
                return
            self.var_plantilla.set(str(nueva))
            self.guardar_estado()
            messagebox.showinfo("Horas", "Ese archivo es el Excel de horas, no la plantilla.\n\n"
                                         f"Ya generé la plantilla:\n{nueva}\n\nSe va a abrir: revísala, guárdala y "
                                         "ciérrala. Después vuelve a dar clic en el botón.", parent=self)
            os.startfile(nueva)
            return
        self.guardar_estado()
        args = ["--horas", plantilla]
        if modo == "una":
            doc = self.var_doc.get().strip()
            if not re.fullmatch(r"\d{5,12}", doc):
                messagebox.showerror("Horas", "Escribe el documento de la persona.", parent=self)
                return
            args += ["--aplicar", "--solo", doc]
        elif modo == "todos":
            if not messagebox.askyesno("Cargar horas", "Va a REGISTRAR las horas en Talento Humano para todas las "
                                       "personas de la plantilla, de una vez.\n\n¿Ya corriste 'Revisar horas' y "
                                       "probaste con una persona?", icon="warning", parent=self):
                return
            args += ["--aplicar"]
        if self.app.var_confirmar.get() and modo != "revisar":
            args += ["--confirmar"]
        titulo = {"revisar": "HORAS - REVISAR", "una": "HORAS - UNA persona", "todos": "HORAS - TODOS"}[modo]
        subprocess.Popen([python_consola(), str(Path(__file__).resolve()), "--consola", titulo, *args],
                         cwd=AQUI, creationflags=subprocess.CREATE_NEW_CONSOLE)

    def ultimo_reporte(self):
        reportes = sorted(AQUI.glob("reporte_horas_*.xlsx"), key=lambda p: p.stat().st_mtime)
        if not reportes:
            messagebox.showinfo("Reporte", "Todavía no hay reportes de horas.", parent=self)
            return
        os.startfile(reportes[-1])


def modo_consola(titulo, args):
    """Corre el bot en esta consola y no la cierra al terminar, para poder leer el resultado."""
    os.system(f"title Bot de prorrogas - {titulo}")
    print(f"=== {titulo} ===\n")
    codigo = subprocess.call([sys.executable, str(BOT), *args], cwd=AQUI)
    print("\n" + ("Terminó." if codigo == 0 else f"Terminó con error (código {codigo})."))
    input("Presiona Enter para cerrar esta ventana...")


if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "--consola":
        modo_consola(sys.argv[2], sys.argv[3:])
    else:
        App().mainloop()
