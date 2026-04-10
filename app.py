import os
import re
from datetime import datetime
from pathlib import Path
from email.utils import parseaddr
from tkinter import filedialog, messagebox, ttk

import pandas as pd
import customtkinter as ctk
import win32com.client as win32

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter


COLUMNAS_BASE = [
    "Número de empleado",
    "Nombre Completo",
    "Correo Institucional",
    "Correlativo",
]

COLUMNAS_SALIDA = [
    "Asunto",
    "Mensaje",
    "Firma",
    "RutaArchivo",
    "Estado",
    "Observacion",
    "FechaEnvio",
]


def validar_correo(correo: str) -> bool:
    if not isinstance(correo, str):
        return False
    correo = correo.strip()
    if not correo:
        return False
    _, addr = parseaddr(correo)
    patron = r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$"
    return re.match(patron, addr) is not None


def texto_seguro(valor) -> str:
    if pd.isna(valor):
        return ""
    return str(valor).strip()


def solo_digitos(valor) -> str:
    return re.sub(r"\D", "", texto_seguro(valor))


def ajustar_ancho_columnas(ws):
    for col_cells in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col_cells[0].column)
        for cell in col_cells:
            try:
                cell_value = "" if cell.value is None else str(cell.value)
                if len(cell_value) > max_length:
                    max_length = len(cell_value)
            except Exception:
                pass
        adjusted = min(max(max_length + 2, 12), 60)
        ws.column_dimensions[col_letter].width = adjusted


def aplicar_formato_tabla_excel(ruta_archivo: Path, nombre_tabla: str = "TablaDatos"):
    wb = load_workbook(ruta_archivo)
    ws = wb.active

    if ws.max_row < 2 or ws.max_column < 1:
        wb.save(ruta_archivo)
        return

    ws.freeze_panes = "A2"

    header_fill = PatternFill("solid", fgColor="16A34A")
    header_font = Font(color="FFFFFF", bold=True)
    center_alignment = Alignment(vertical="center")

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center_alignment

    ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"

    if ws.tables:
        ws.tables.clear()

    tabla = Table(displayName=nombre_tabla, ref=ref)
    estilo = TableStyleInfo(
        name="TableStyleMedium9",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    tabla.tableStyleInfo = estilo
    ws.add_table(tabla)

    ajustar_ancho_columnas(ws)
    wb.save(ruta_archivo)


class AppEnvioMasivo(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Herramienta de Envío")
        self.geometry("1600x950")
        self.resizable(True, True)
        self.minsize(1400, 800)
        
        # Actualizar y maximizar ventana automáticamente
        self.update_idletasks()
        self.state('zoomed')

        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        self.df = None
        self.ruta_excel = None
        self.carpeta_pdfs = None
        self.ruta_plantilla = Path("plantilla_envio.xlsx")
        self.progress_step = 0

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=0)  # Título
        self.grid_rowconfigure(1, weight=0)  # Descripción
        self.grid_rowconfigure(2, weight=0)  # Top
        self.grid_rowconfigure(3, weight=1)  # Body (expandible - solo tabla)
        self.grid_rowconfigure(4, weight=0)  # Barra y label
        self.grid_rowconfigure(5, weight=0)  # Log

        self.crear_interfaz()

    def centrar_ventana(self):
        self.update_idletasks()
        pantalla_ancho = self.winfo_screenwidth()
        pantalla_alto = self.winfo_screenheight()

        # Obtener el tamaño actual de la ventana
        ancho = self.winfo_width()
        alto = self.winfo_height()

        x = max((pantalla_ancho // 2) - (ancho // 2), 0)
        y = max((pantalla_alto // 2) - (alto // 2), 0)

        self.geometry(f"{ancho}x{alto}+{x}+{y}")

    def crear_interfaz(self):
        titulo = ctk.CTkLabel(
            self,
            text="Herramienta de Envío Masivo",
            font=ctk.CTkFont(size=40, weight="bold"),
            fg_color="#0033A0",
            text_color="white",
            corner_radius=8
        )
        titulo.grid(row=0, column=0, padx=20, pady=(20, 10), sticky="ew")

        descripcion = ctk.CTkLabel(
            self,
            text="Carga Excel depurado, busca PDFs automáticamente, genera la plantilla y envía correos por Outlook.",
            font=ctk.CTkFont(size=18)
        )
        descripcion.grid(row=1, column=0, padx=20, pady=(0, 10), sticky="ew")

        top = ctk.CTkFrame(self, corner_radius=8)
        top.grid(row=2, column=0, padx=20, pady=8, sticky="ew")
        top.grid_columnconfigure(1, weight=1)

        btn_excel = ctk.CTkButton(
            top,
            text="Seleccionar Excel",
            command=self.cargar_excel,
            width=190,
            corner_radius=10,
            fg_color="#0033A0",
            hover_color="#002677",
            text_color="white",
            font=ctk.CTkFont(size=13, weight="bold")
        )
        btn_excel.grid(row=0, column=0, padx=12, pady=(12, 6), sticky="w")

        self.lbl_excel = ctk.CTkLabel(top, text="Ningún archivo seleccionado", anchor="w")
        self.lbl_excel.grid(row=0, column=1, padx=12, pady=(12, 6), sticky="ew")

        self.btn_pdf = ctk.CTkButton(
            top,
            text="Seleccionar carpeta PDF",
            command=self.seleccionar_carpeta_pdf,
            width=190,
            corner_radius=10,
            fg_color="#0033A0",
            hover_color="#002677",
            text_color="white",
            font=ctk.CTkFont(size=13, weight="bold")
        )
        self.btn_pdf.grid(row=1, column=0, padx=12, pady=(6, 12), sticky="w")

        self.lbl_pdf = ctk.CTkLabel(top, text="Ninguna carpeta seleccionada", anchor="w")
        self.lbl_pdf.grid(row=1, column=1, padx=12, pady=(6, 12), sticky="ew")

        body = ctk.CTkFrame(self, corner_radius=8)
        body.grid(row=3, column=0, padx=20, pady=8, sticky="nsew")
        body.grid_columnconfigure(0, weight=1)  # Tabla y configuración
        body.grid_columnconfigure(1, weight=0)  # Derecha con espacio fijo (para botones)
        body.grid_rowconfigure(0, weight=1)  # Solo tabla se expande

        izquierda = ctk.CTkFrame(body, corner_radius=8)
        izquierda.grid(row=0, column=0, padx=(0, 10), sticky="nsew")
        izquierda.grid_columnconfigure(0, weight=1)
        izquierda.grid_rowconfigure(0, weight=0)  # Configuración fija
        izquierda.grid_rowconfigure(1, weight=1)  # Solo tabla se expande

        derecha = ctk.CTkFrame(body, corner_radius=8)
        derecha.grid(row=0, column=1, padx=(10, 0), sticky="nsew")
        derecha.grid_rowconfigure(0, weight=0)  # Título fijo
        derecha.grid_rowconfigure(1, weight=1)  # Botones se expanden
        derecha.grid_columnconfigure(0, weight=1)

        # Panel superior izquierdo: configuración
        configuracion = ctk.CTkFrame(izquierda, corner_radius=8)
        configuracion.grid(row=0, column=0, padx=15, pady=(15, 15), sticky="ew")
        configuracion.grid_columnconfigure(1, weight=1)
        configuracion.grid_rowconfigure(0, weight=0)  # Asunto fijo
        configuracion.grid_rowconfigure(1, weight=0)  # Mensaje fijo
        configuracion.grid_rowconfigure(2, weight=0)  # Firma fija

        ctk.CTkLabel(
            configuracion,
            text="Asunto:",
            font=ctk.CTkFont(size=14, weight="bold")
        ).grid(row=0, column=0, padx=14, pady=(12, 6), sticky="nw")

        self.entry_asunto = ctk.CTkEntry(configuracion, corner_radius=6)
        self.entry_asunto.grid(row=0, column=1, padx=14, pady=(12, 6), sticky="ew")
        self.entry_asunto.insert(0, "")

        ctk.CTkLabel(
            configuracion,
            text="Mensaje:",
            font=ctk.CTkFont(size=14, weight="bold")
        ).grid(row=1, column=0, padx=14, pady=6, sticky="nw")

        self.txt_mensaje = ctk.CTkTextbox(configuracion, height=65, corner_radius=6)
        self.txt_mensaje.grid(row=1, column=1, padx=14, pady=6, sticky="ew")
        self.txt_mensaje.insert("1.0", "")

        ctk.CTkLabel(
            configuracion,
            text="Firma:",
            font=ctk.CTkFont(size=14, weight="bold")
        ).grid(row=2, column=0, padx=14, pady=(6, 12), sticky="nw")

        self.txt_firma = ctk.CTkTextbox(configuracion, height=40, corner_radius=10, border_width=1)
        self.txt_firma.grid(row=2, column=1, padx=14, pady=(12, 6), sticky="ew")
        self.txt_firma.insert("1.0", "Instituto de Profesionalización y Superación Docente")

        # Panel inferior izquierdo: vista previa
        preview_panel = ctk.CTkFrame(izquierda, corner_radius=8)
        preview_panel.grid(row=1, column=0, padx=15, pady=(5, 15), sticky="nsew")
        preview_panel.grid_rowconfigure(0, weight=0)
        preview_panel.grid_rowconfigure(1, weight=1)
        preview_panel.grid_columnconfigure(0, weight=1)

        lbl_vista = ctk.CTkLabel(
            preview_panel,
            text="Vista previa",
            font=ctk.CTkFont(size=24, weight="bold")
        )
        lbl_vista.grid(row=0, column=0, padx=15, pady=(15, 10), sticky="w")

        tabla_frame = ctk.CTkFrame(preview_panel, corner_radius=6)
        tabla_frame.grid(row=1, column=0, padx=15, pady=(0, 10), sticky="nsew")
        tabla_frame.grid_rowconfigure(0, weight=1)
        tabla_frame.grid_columnconfigure(0, weight=1)

        style = ttk.Style()
        try:
            style.theme_use("default")
        except Exception:
            pass

        style.configure("Treeview", rowheight=28, font=("Segoe UI", 10))
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))

        columnas = (
            "numero_empleado",
            "nombre_completo",
            "correo",
            "ruta",
            "estado",
            "observacion",
        )

        self.tree = ttk.Treeview(tabla_frame, columns=columnas, show="headings")

        self.tree.heading("numero_empleado", text="Número de empleado")
        self.tree.heading("nombre_completo", text="Nombre Completo")
        self.tree.heading("correo", text="Correo Institucional")
        self.tree.heading("ruta", text="RutaArchivo")
        self.tree.heading("estado", text="Estado")
        self.tree.heading("observacion", text="Observacion")

        self.tree.column("numero_empleado", width=180, anchor="center")
        self.tree.column("nombre_completo", width=260, anchor="w")
        self.tree.column("correo", width=240, anchor="w")
        self.tree.column("ruta", width=520, anchor="w")
        self.tree.column("estado", width=140, anchor="center")
        self.tree.column("observacion", width=220, anchor="w")

        tree_scroll_y = ttk.Scrollbar(tabla_frame, orient="vertical", command=self.tree.yview)
        tree_scroll_x = ttk.Scrollbar(tabla_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=tree_scroll_y.set, xscrollcommand=tree_scroll_x.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        tree_scroll_y.grid(row=0, column=1, sticky="ns")
        tree_scroll_x.grid(row=1, column=0, sticky="ew")

        # Panel derecho: acciones con desplazamiento
        lbl_acciones = ctk.CTkLabel(
            derecha,
            text="Acciones",
            font=ctk.CTkFont(size=24, weight="bold")
        )
        lbl_acciones.grid(row=0, column=0, padx=15, pady=(15, 10), sticky="w")

        self.action_scroll = ctk.CTkScrollableFrame(
            derecha,
            corner_radius=10,
            fg_color="#F8F9FB"
        )
        self.action_scroll.grid(row=1, column=0, padx=15, pady=(0, 10), sticky="nsew")
        self.action_scroll.grid_columnconfigure(0, weight=1)

        botones = [
            ("Buscar PDFs", self.buscar_pdfs),
            ("Validar registros", self.validar_registros),
            ("Generar plantilla", self.generar_plantilla),
            ("Enviar correos", self.enviar_correos),
            ("Guardar reporte", self.guardar_reporte),
            ("Abrir carpeta reportes", self.abrir_carpeta_reportes),
            ("Limpiar", self.limpiar),
        ]

        self.action_buttons = []
        for idx, (texto, comando) in enumerate(botones, start=1):
            fg = "#0033A0"
            hover = "#002677"
            if texto == "Limpiar":
                fg = "#D32F2F"
                hover = "#B71C1C"
            btn = ctk.CTkButton(
                self.action_scroll,
                text=texto,
                command=comando,
                height=52,
                width=200,
                corner_radius=10,
                fg_color=fg,
                hover_color=hover,
                text_color="white",
                font=ctk.CTkFont(size=13, weight="bold")
            )
            btn.grid(row=idx, column=0, padx=15, pady=6, sticky="ew")
            self.action_buttons.append(btn)

        # Initially disable all except Excel selection and Limpiar
        self.btn_pdf.configure(state="disabled")
        for btn in self.action_buttons[:-1]:  # all except Limpiar
            btn.configure(state="disabled")

        self.barra = ctk.CTkProgressBar(self, progress_color="#F5C400", corner_radius=10)
        self.barra.grid(row=4, column=0, padx=20, pady=(8, 0), sticky="ew")
        self.barra.set(0)

        self.lbl_progreso = ctk.CTkLabel(self, text="Progreso: 0%", font=ctk.CTkFont(size=12))
        self.lbl_progreso.grid(row=4, column=0, padx=20, pady=(8, 0), sticky="e")

        self.txt_log = ctk.CTkTextbox(self, height=100, font=("Consolas", 12), corner_radius=6)
        self.txt_log.grid(row=5, column=0, padx=20, pady=(0, 18), sticky="ew")

        self.log("Aplicacion iniciada.")

    def obtener_asunto(self):
        return self.entry_asunto.get().strip()

    def obtener_mensaje(self):
        return self.txt_mensaje.get("1.0", "end").strip()

    def obtener_firma(self):
        firma_texto = self.txt_firma.get("1.0", "end").strip()
        return firma_texto if firma_texto else "Instituto de Profesionalización y Superación Docente"

    def log(self, mensaje):
        hora = datetime.now().strftime("%H:%M:%S")
        self.txt_log.insert("end", f"[{hora}] {mensaje}\n")
        self.txt_log.see("end")

    def cargar_excel(self):
        ruta = filedialog.askopenfilename(
            title="Seleccionar Excel",
            filetypes=[("Archivos Excel", "*.xlsx *.xlsm *.xls")]
        )

        if not ruta:
            return

        try:
            df = pd.read_excel(ruta)

            faltantes = [c for c in COLUMNAS_BASE if c not in df.columns]
            if faltantes:
                messagebox.showerror(
                    "Columnas faltantes",
                    "Faltan estas columnas obligatorias:\n\n" + "\n".join(faltantes)
                )
                return

            for col in df.columns:
                df[col] = df[col].apply(texto_seguro)

            for col in COLUMNAS_SALIDA:
                if col not in df.columns:
                    df[col] = ""

            self.df = df
            self.ruta_excel = ruta
            self.lbl_excel.configure(text=ruta)

            self.mostrar_vista_previa()
            self.actualizar_resumen()
            self.log(f"Excel cargado: {Path(ruta).name}")

            self.progress_step = max(self.progress_step, 1)
            self.barra.set(self.progress_step / 7)
            self.lbl_progreso.configure(text=f"Progreso: {int((self.progress_step / 7)*100)}%")

            self.btn_pdf.configure(state="normal")

        except Exception as e:
            messagebox.showerror("Error", f"No se pudo cargar el archivo.\n\n{e}")
            self.log(f"Error al cargar Excel: {e}")

    def seleccionar_carpeta_pdf(self):
        carpeta = filedialog.askdirectory(title="Seleccionar carpeta con PDFs")
        if not carpeta:
            return

        self.carpeta_pdfs = carpeta
        self.lbl_pdf.configure(text=carpeta)
        self.log(f"Carpeta PDF seleccionada: {carpeta}")

        self.progress_step = max(self.progress_step, 2)
        self.barra.set(self.progress_step / 7)
        self.lbl_progreso.configure(text=f"Progreso: {int((self.progress_step / 7)*100)}%")

        self.action_buttons[0].configure(state="normal")  # Buscar PDFs

    def buscar_pdfs(self):
        if self.df is None:
            messagebox.showwarning("Aviso", "Primero carga un archivo Excel.")
            return

        if not self.carpeta_pdfs:
            messagebox.showwarning("Aviso", "Primero selecciona la carpeta de PDFs.")
            return

        carpeta = Path(self.carpeta_pdfs)
        pdfs = list(carpeta.glob("*.pdf")) + list(carpeta.glob("*.PDF"))

        if not pdfs:
            messagebox.showwarning("Aviso", "No se encontraron PDFs en la carpeta seleccionada.")
            return

        encontrados = 0
        no_encontrados = 0

        self.df["RutaArchivo"] = ""
        self.df["Estado"] = ""
        self.df["Observacion"] = ""

        for i, row in self.df.iterrows():
            numero_empleado = solo_digitos(row["Número de empleado"])
            correlativo = solo_digitos(row["Correlativo"])

            prefijo_1 = f"{numero_empleado}_{correlativo}_"
            prefijo_2 = f"{correlativo}_{numero_empleado}_"

            ruta_encontrada = ""

            for pdf in pdfs:
                nombre_pdf = pdf.stem.upper()

                if nombre_pdf.startswith(prefijo_1.upper()) or nombre_pdf.startswith(prefijo_2.upper()):
                    ruta_encontrada = str(pdf.resolve())
                    break

            if ruta_encontrada:
                self.df.at[i, "RutaArchivo"] = ruta_encontrada
                self.df.at[i, "Estado"] = "PDF ENCONTRADO"
                self.df.at[i, "Observacion"] = ""
                encontrados += 1
                self.log(
                    f"Ruta asignada | Empleado={numero_empleado} | Correlativo={correlativo} | PDF={Path(ruta_encontrada).name}"
                )
            else:
                self.df.at[i, "RutaArchivo"] = ""
                self.df.at[i, "Estado"] = "ERROR"
                self.df.at[i, "Observacion"] = "PDF no encontrado"
                no_encontrados += 1
                self.log(
                    f"No encontrado | Empleado={numero_empleado} | Correlativo={correlativo}"
                )

        self.mostrar_vista_previa()
        self.actualizar_resumen()

        self.log(f"Busqueda terminada. Encontrados: {encontrados}, No encontrados: {no_encontrados}")

        messagebox.showinfo(
            "Busqueda completada",
            f"PDFs encontrados: {encontrados}\nNo encontrados: {no_encontrados}"
        )

        self.progress_step = max(self.progress_step, 3)
        self.barra.set(self.progress_step / 7)
        self.lbl_progreso.configure(text=f"Progreso: {int((self.progress_step / 7)*100)}%")

        self.action_buttons[1].configure(state="normal")  # Generar plantilla

    def generar_plantilla(self):
        if self.df is None:
            messagebox.showwarning("Aviso", "Primero carga un archivo Excel.")
            return

        asunto = self.obtener_asunto()
        mensaje = self.obtener_mensaje()
        firma = self.obtener_firma()

        plantilla_df = pd.DataFrame({
            "Número de empleado": self.df["Número de empleado"].apply(texto_seguro),
            "Nombre Completo": self.df["Nombre Completo"].apply(texto_seguro),
            "Correlativo": self.df["Correlativo"].apply(texto_seguro),
            "CorreoDestino": self.df["Correo Institucional"].apply(texto_seguro),
            "Asunto": [asunto] * len(self.df),
            "Mensaje": [mensaje] * len(self.df),
            "RutaArchivo": self.df["RutaArchivo"].apply(texto_seguro),
            "Firma": [firma] * len(self.df),
            "Estado": self.df["Estado"].apply(texto_seguro),
            "Observacion": self.df["Observacion"].apply(texto_seguro),
        })

        try:
            plantilla_df.to_excel(self.ruta_plantilla, index=False)
            aplicar_formato_tabla_excel(self.ruta_plantilla, "TablaPlantilla")
            self.log(f"Plantilla generada correctamente: {self.ruta_plantilla.resolve()}")
            messagebox.showinfo(
                "Plantilla generada",
                f"Se actualizo correctamente el archivo:\n{self.ruta_plantilla.resolve()}"
            )
            os.startfile(self.ruta_plantilla)
            self.progress_step = max(self.progress_step, 5)
            self.barra.set(self.progress_step / 7)
            self.lbl_progreso.configure(text=f"Progreso: {int((self.progress_step / 7)*100)}%")

            self.action_buttons[2].configure(state="normal")  # Validar registros
        except PermissionError:
            messagebox.showerror(
                "Archivo en uso",
                "No se pudo generar la plantilla porque 'plantilla_envio.xlsx' está abierto.\n\nCiérralo y vuelve a intentarlo."
            )
            self.log("Error generando plantilla: plantilla_envio.xlsx esta abierto.")
        except Exception as e:
            self.log(f"Error generando plantilla: {e}")
            messagebox.showerror("Error", f"No se pudo generar la plantilla.\n\n{e}")

    def validar_registros(self):
        if self.df is None:
            messagebox.showwarning("Aviso", "Primero carga un archivo Excel.")
            return

        errores = 0

        for i, row in self.df.iterrows():
            correo = texto_seguro(row["Correo Institucional"])
            ruta = texto_seguro(row["RutaArchivo"])

            observaciones = []

            if not validar_correo(correo):
                observaciones.append("Correo invalido")

            if not ruta:
                observaciones.append("RutaArchivo vacio")
            elif not os.path.isfile(ruta):
                observaciones.append("Archivo no existe")

            if observaciones:
                self.df.at[i, "Estado"] = "ERROR"
                self.df.at[i, "Observacion"] = " | ".join(observaciones)
                errores += 1
            else:
                if self.df.at[i, "Estado"] != "ENVIADO":
                    self.df.at[i, "Estado"] = "VALIDADO"
                    self.df.at[i, "Observacion"] = ""

        self.mostrar_vista_previa()
        self.actualizar_resumen()
        self.log(f"Validacion terminada. Registros con error: {errores}")
        messagebox.showinfo("Validacion", f"Validacion completada.\nErrores encontrados: {errores}")
        self.progress_step = max(self.progress_step, 4)
        self.barra.set(self.progress_step / 7)
        self.lbl_progreso.configure(text=f"Progreso: {int((self.progress_step / 7)*100)}%")

        self.action_buttons[2].configure(state="normal")  # Generar plantilla
        self.action_buttons[3].configure(state="normal")  # Enviar correos

    def enviar_correos(self):
        if self.df is None:
            messagebox.showwarning("Aviso", "Primero carga un archivo Excel.")
            return

        try:
            outlook = win32.Dispatch("Outlook.Application")
        except Exception as e:
            messagebox.showerror("Outlook", f"No se pudo iniciar Outlook.\n\n{e}")
            self.log(f"Error iniciando Outlook: {e}")
            return

        total = len(self.df)
        enviados = 0
        asunto = self.obtener_asunto()
        mensaje = self.obtener_mensaje()
        firma = self.obtener_firma()

        for i, row in self.df.iterrows():
            correo = texto_seguro(row["Correo Institucional"])
            ruta = texto_seguro(row["RutaArchivo"])

            if self.df.at[i, "Estado"] == "ENVIADO":
                continue

            if not validar_correo(correo):
                self.df.at[i, "Estado"] = "ERROR"
                self.df.at[i, "Observacion"] = "Correo invalido"
                continue

            if not ruta or not os.path.isfile(ruta):
                self.df.at[i, "Estado"] = "ERROR"
                self.df.at[i, "Observacion"] = "Archivo no existe"
                continue

            try:
                mail = outlook.CreateItem(0)
                mail.To = correo
                mail.Subject = asunto
                mail.Body = f"{mensaje}\n\n{firma}".strip()
                mail.Attachments.Add(os.path.abspath(ruta))
                mail.Send()

                self.df.at[i, "Asunto"] = asunto
                self.df.at[i, "Mensaje"] = mensaje
                self.df.at[i, "Firma"] = firma
                self.df.at[i, "Estado"] = "ENVIADO"
                self.df.at[i, "Observacion"] = ""
                self.df.at[i, "FechaEnvio"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                enviados += 1
                self.log(f"Enviado a: {correo}")

            except Exception as e:
                self.df.at[i, "Estado"] = "ERROR"
                self.df.at[i, "Observacion"] = str(e)
                self.log(f"Error enviando a {correo}: {e}")

            progreso = (i + 1) / total
            self.barra.set(progreso)
            self.update_idletasks()

        self.mostrar_vista_previa()
        self.actualizar_resumen()
        messagebox.showinfo("Proceso terminado", f"Correos enviados: {enviados}")
        self.log(f"Proceso terminado. Total enviados: {enviados}")
        self.progress_step = max(self.progress_step, 6)
        self.barra.set(self.progress_step / 7)
        self.lbl_progreso.configure(text=f"Progreso: {int((self.progress_step / 7)*100)}%")

        self.action_buttons[4].configure(state="normal")  # Guardar reporte

    def guardar_reporte(self):
        if self.df is None:
            messagebox.showwarning("Aviso", "No hay datos para guardar.")
            return

        carpeta_reportes = Path("reportes")
        carpeta_reportes.mkdir(exist_ok=True)

        nombre = f"reporte_envio_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        ruta = carpeta_reportes / nombre

        reporte_df = self.df.copy()
        reporte_df = reporte_df[
            [
                "Número de empleado",
                "Nombre Completo",
                "Correlativo",
                "Correo Institucional",
                "RutaArchivo",
                "Estado",
                "Observacion",
                "FechaEnvio",
            ]
        ]

        try:
            reporte_df.to_excel(ruta, index=False)
            aplicar_formato_tabla_excel(ruta, "TablaReporte")
            self.log(f"Reporte guardado en: {ruta.resolve()}")
            messagebox.showinfo(
                "Reporte guardado",
                f"Reporte guardado correctamente en:\n{ruta.resolve()}"
            )
            os.startfile(ruta)
            self.progress_step = max(self.progress_step, 7)
            self.barra.set(self.progress_step / 7)
            self.lbl_progreso.configure(text=f"Progreso: {int((self.progress_step / 7)*100)}%")

            self.action_buttons[5].configure(state="normal")  # Abrir carpeta reportes
        except PermissionError:
            messagebox.showerror(
                "Archivo en uso",
                "No se pudo guardar el reporte porque el archivo está abierto.\n\nCiérralo y vuelve a intentarlo."
            )
            self.log("Error guardando reporte: archivo abierto.")
        except Exception as e:
            self.log(f"Error guardando reporte: {e}")
            messagebox.showerror("Error", f"No se pudo guardar el reporte.\n\n{e}")

    def abrir_carpeta_reportes(self):
        carpeta_reportes = Path("reportes")
        carpeta_reportes.mkdir(exist_ok=True)
        os.startfile(carpeta_reportes.resolve())

    def mostrar_vista_previa(self):
        for item in self.tree.get_children():
            self.tree.delete(item)

        if self.df is None or self.df.empty:
            return

        vista = self.df.copy()

        vista["Número de empleado"] = vista["Número de empleado"].apply(texto_seguro)
        vista["Nombre Completo"] = vista["Nombre Completo"].apply(texto_seguro)
        vista["Correo Institucional"] = vista["Correo Institucional"].apply(texto_seguro)
        vista["RutaArchivo"] = vista["RutaArchivo"].apply(texto_seguro)
        vista["Estado"] = vista["Estado"].apply(texto_seguro)
        vista["Observacion"] = vista["Observacion"].apply(texto_seguro)

        vista["_orden"] = vista["Número de empleado"].apply(lambda x: int(solo_digitos(x)) if solo_digitos(x) else 0)
        vista = vista.sort_values(["_orden"]).drop(columns=["_orden"])

        vista = vista[
            [
                "Número de empleado",
                "Nombre Completo",
                "Correo Institucional",
                "RutaArchivo",
                "Estado",
                "Observacion",
            ]
        ].head(100)

        for _, fila in vista.iterrows():
            self.tree.insert(
                "",
                "end",
                values=(
                    fila["Número de empleado"],
                    fila["Nombre Completo"],
                    fila["Correo Institucional"],
                    fila["RutaArchivo"],
                    fila["Estado"],
                    fila["Observacion"],
                )
            )

    def actualizar_resumen(self):
        total = len(self.df)
        enviados = (self.df["Estado"] == "ENVIADO").sum()
        errores = (self.df["Estado"] == "ERROR").sum()
        pdf_encontrado = (self.df["RutaArchivo"].astype(str).str.strip() != "").sum()

        texto = (
            f"Archivo: {Path(self.ruta_excel).name if self.ruta_excel else 'N/A'}\n"
            f"Carpeta PDF: {self.carpeta_pdfs if self.carpeta_pdfs else 'N/A'}\n"
            f"Plantilla: {self.ruta_plantilla.resolve()}\n"
            f"Carpeta reportes: {Path('reportes').resolve()}\n\n"
            f"Total registros: {total}\n"
            f"PDFs vinculados: {pdf_encontrado}\n"
            f"Enviados: {enviados}\n"
            f"Errores: {errores}\n"
        )


    def limpiar(self):
        self.df = None
        self.ruta_excel = None
        self.carpeta_pdfs = None
        self.lbl_excel.configure(text="Ningun archivo seleccionado")
        self.lbl_pdf.configure(text="Ninguna carpeta seleccionada")

        self.entry_asunto.delete(0, "end")
        self.txt_mensaje.delete("1.0", "end")
        self.txt_firma.delete("1.0", "end")
        self.txt_firma.insert("1.0", "Instituto de Profesionalización y Superación Docente")

        self.txt_log.delete("1.0", "end")
        self.barra.set(0)
        self.lbl_progreso.configure(text="Progreso: 0%")

        for item in self.tree.get_children():
            self.tree.delete(item)

        self.log("Aplicacion reiniciada.")
        self.progress_step = 0

        # Disable all buttons except Excel and Limpiar
        self.btn_pdf.configure(state="disabled")
        for btn in self.action_buttons[:-1]:  # all except Limpiar
            btn.configure(state="disabled")


if __name__ == "__main__":
    app = AppEnvioMasivo()
    app.mainloop()