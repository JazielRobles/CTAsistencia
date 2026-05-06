# Elaborado por Jaziel Robles Angon
import pyodbc
import tkinter as tk
import sys
import subprocess
from tkinter import messagebox, ttk, filedialog
import customtkinter as ctk
from datetime import datetime, timedelta
from PIL import Image
import hashlib
import base64
import hmac
import urllib.request
import io
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from tkcalendar import DateEntry
import time
import os
import ctypes
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

ctk.set_appearance_mode("Light")
ctk.set_default_color_theme("dark-blue")

DB_HOST = "172.16.205.247,1433"
DB_PORT = "8081"
DB_USER = "sa"
DB_PASS = "scanner*01"
DB_NAME = "zkbiotime"
LOGO_URL = "https://ct-scanner.s3.us-east-2.amazonaws.com/LOGO.png"

class DatabaseManager:
    def __init__(self):
        self.conexion = None
        self.error = None
        self.conectar()

    def conectar(self):
        try:
            drivers_instalados = pyodbc.drivers()
            driver_usar = 'ODBC Driver 17 for SQL Server'
            
            if 'ODBC Driver 18 for SQL Server' in drivers_instalados:
                driver_usar = 'ODBC Driver 18 for SQL Server'
            elif 'ODBC Driver 17 for SQL Server' in drivers_instalados:
                driver_usar = 'ODBC Driver 17 for SQL Server'
            elif 'SQL Server Native Client 11.0' in drivers_instalados:
                driver_usar = 'SQL Server Native Client 11.0'

            cadena = f"DRIVER={{{driver_usar}}};SERVER={DB_HOST};DATABASE={DB_NAME};UID={DB_USER};PWD={DB_PASS}"
            
            if '18' in driver_usar:
                cadena += ";TrustServerCertificate=yes"

            self.conexion = pyodbc.connect(cadena, timeout=5)
        except Exception as e:
            self.conexion = None
            self.error = str(e)

    def ejecutar_query(self, query, params=(), fetchone=False):
        if not self.conexion:
            return None
        try:
            cursor = self.conexion.cursor()
            cursor.execute(query, params)
            if fetchone:
                return cursor.fetchone()
            return cursor.fetchall()
        except Exception:
            return None

db = DatabaseManager()

def resource_path(relative_path):
    """ Obtiene la ruta absoluta al recurso, funciona para dev y para PyInstaller """
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

def verificar_e_instalar_driver():
    try:
        drivers = pyodbc.drivers()
        
        if 'ODBC Driver 18 for SQL Server' in drivers or 'ODBC Driver 17 for SQL Server' in drivers:
            return
            
        respuesta = messagebox.askyesno("Driver Faltante", 
            "No se detectó ningún controlador ODBC de SQL Server compatible.\n\n"
            "¿Desea instalarlo automáticamente ahora?\n(Aparecerá el escudo de Windows pidiendo permisos)")
        
        if respuesta:
            installer_path = resource_path("msodbcsql.msi")
            if os.path.exists(installer_path):
                try:
                    messagebox.showinfo("Instalando", "Por favor, acepta los permisos en la siguiente ventana.\n\nEl sistema instalará el controlador y se reiniciará automáticamente al terminar.")
                    
                    comando_ps = f"Start-Process msiexec.exe -ArgumentList '/i \"{installer_path}\" /passive IACCEPTMSODBCSQLLICENSETERMS=YES' -Verb RunAs -Wait"
                    subprocess.run(["powershell", "-WindowStyle", "Hidden", "-Command", comando_ps], capture_output=True)
                    
                    subprocess.Popen([sys.executable])
                    sys.exit()
                    
                except Exception as e:
                    messagebox.showerror("Error", f"Error instalando driver: {e}")
            else:
                messagebox.showerror("Error", "No se encontró el instalador 'msodbcsql.msi' interno.")
    except Exception:
        pass

def cargar_logo_url(size):
    try:
        req = urllib.request.Request(LOGO_URL, headers={'User-Agent': 'Mozilla/5.0'})
        raw_data = urllib.request.urlopen(req, timeout=5).read()
        im = Image.open(io.BytesIO(raw_data))
        return ctk.CTkImage(light_image=im, dark_image=im, size=size)
    except Exception:
        return None

class PanelAdminZKBioTime(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("CT Scanner - Control de Asistencia")
        self.job_reloj = None
        self.geometry("1300x850")
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self.sidebar_frame = ctk.CTkFrame(self, width=250, corner_radius=0)
        self.sidebar_frame.grid(row=0, column=0, sticky="nsew")
        self.sidebar_frame.grid_rowconfigure(8, weight=1)

        self.logo_img = cargar_logo_url((220, 70))
        if self.logo_img:
            self.logo_label = ctk.CTkLabel(self.sidebar_frame, text="", image=self.logo_img)
        else:
            self.logo_label = ctk.CTkLabel(self.sidebar_frame, text="CT SCANNER", font=("Roboto", 22, "bold"))
        self.logo_label.grid(row=0, column=0, padx=20, pady=(30, 20))

        self.btn_dashboard = self.crear_boton("Dashboard", self.mostrar_dashboard, 1)
        self.btn_empleados = self.crear_boton("Directorio Empleados", self.mostrar_empleados, 2)
        self.btn_reportes = self.crear_boton("Registros y Accesos", self.mostrar_reportes, 3)
        self.btn_ausencias = self.crear_boton("Reporte de Ausencias", self.mostrar_ausencias, 4)

        self.tema_menu = ctk.CTkOptionMenu(self.sidebar_frame, values=["Light", "Dark"], command=self.cambiar_tema)
        self.tema_menu.grid(row=7, column=0, padx=20, pady=20)

        self.main_frame = ctk.CTkFrame(self, corner_radius=0, fg_color="transparent")
        self.main_frame.grid(row=0, column=1, sticky="nsew")
        self.main_frame.grid_columnconfigure(0, weight=1)
        self.main_frame.grid_rowconfigure(1, weight=1)

        self.header_frame = ctk.CTkFrame(self.main_frame, height=60, corner_radius=0, fg_color=("white", "#212121"))
        self.header_frame.grid(row=0, column=0, sticky="ew")
        self.header_label = ctk.CTkLabel(self.header_frame, text="Dashboard", font=("Roboto", 20, "bold"))
        self.header_label.pack(side="left", padx=30, pady=15)

        self.content_frame = ctk.CTkFrame(self.main_frame, corner_radius=0, fg_color="transparent")
        self.content_frame.grid(row=1, column=0, sticky="nsew", padx=20, pady=20)
        self.content_frame.grid_columnconfigure(0, weight=1)

        self.setup_treeview_style()
        self.mostrar_dashboard()

    def crear_boton(self, text, command, row):
        btn = ctk.CTkButton(self.sidebar_frame, text=text, command=command, height=45, corner_radius=8,
                            fg_color="transparent", text_color=("gray10", "gray90"),
                            hover_color=("gray70", "gray30"), anchor="w", font=("Roboto", 14))
        btn.grid(row=row, column=0, padx=15, pady=5, sticky="ew")
        return btn

    def cambiar_tema(self, mode: str):
        ctk.set_appearance_mode(mode)
        self.setup_treeview_style()

    def setup_treeview_style(self):
        style = ttk.Style()
        style.theme_use("clam")
        mode = ctk.get_appearance_mode()
        
        bg, fg, field_bg, header_bg, header_fg, select_bg = ("#2b2b2b", "white", "#2b2b2b", "#1f1f1f", "white", "#1f538d") if mode == "Dark" else ("white", "black", "white", "#e1e1e1", "black", "#3a7ebf")

        style.configure("Treeview", background=bg, foreground=fg, fieldbackground=field_bg, borderwidth=0, rowheight=35, font=("Roboto", 11))
        style.configure("Treeview.Heading", background=header_bg, foreground=header_fg, relief="flat", font=("Roboto", 12, "bold"))
        style.map("Treeview", background=[('selected', select_bg)])
        style.map("Treeview.Heading", background=[('active', select_bg)])

    def limpiar_content(self):
        if self.job_reloj:
            self.after_cancel(self.job_reloj)
            self.job_reloj = None
        for widget in self.content_frame.winfo_children():
            widget.destroy()

    def mostrar_dashboard(self):
        self.limpiar_content()
        self.header_label.configure(text="Resumen General")
        self.content_frame.grid_columnconfigure((0, 1, 2), weight=1)

        self.lbl_reloj = ctk.CTkLabel(self.content_frame, text="", font=("Roboto", 60, "bold"))
        self.lbl_reloj.grid(row=0, column=0, columnspan=3, pady=(30, 5))
        
        self.lbl_fecha = ctk.CTkLabel(self.content_frame, text="", font=("Roboto", 24))
        self.lbl_fecha.grid(row=1, column=0, columnspan=3, pady=(0, 40))
        
        self.actualizar_reloj()

        tot_emp, reg_hoy = "0", "0"
        if db.conexion:
            res_emp = db.ejecutar_query("SELECT COUNT(*) FROM personnel_employee", fetchone=True)
            res_hoy = db.ejecutar_query("SELECT COUNT(DISTINCT emp_code) FROM iclock_transaction WHERE CAST(punch_time AS DATE) = CAST(GETDATE() AS DATE)", fetchone=True)
            tot_emp = str(res_emp[0]) if res_emp else "0"
            reg_hoy = str(res_hoy[0]) if res_hoy else "0"

        estado = "En Línea" if db.conexion else "Offline"
        color_estado = "#2CC985" if db.conexion else "#E04F5F"

        self.crear_kpi("Total Empleados", tot_emp if db.conexion else "Offline", "#2CC985", 0, 2)
        self.crear_kpi("Asistencias Hoy", reg_hoy if db.conexion else "Offline", "#3B8ED0", 1, 2)
        self.crear_kpi("Estado Sistema", estado, color_estado, 2, 2)

        if db.conexion:
            self.crear_grafico_asistencia(3)

    def crear_grafico_asistencia(self, row_idx):
        frame_grafico = ctk.CTkFrame(self.content_frame, corner_radius=15, fg_color="white")
        frame_grafico.grid(row=row_idx, column=0, columnspan=3, padx=15, pady=20, sticky="nsew")
        
        query = """
            SELECT CAST(punch_time AS DATE), COUNT(DISTINCT emp_code) 
            FROM iclock_transaction 
            WHERE punch_time >= DATEADD(DAY, -7, GETDATE()) 
            GROUP BY CAST(punch_time AS DATE)
            ORDER BY CAST(punch_time AS DATE)
        """
        datos = db.ejecutar_query(query)
        
        fechas = []
        asistencias = []
        if datos:
            for d in datos:
                fechas.append(d[0].strftime("%d/%m"))
                asistencias.append(d[1])
        
        if not fechas:
            ctk.CTkLabel(frame_grafico, text="No hay datos suficientes para el gráfico", text_color="black").pack(pady=20)
            return

        fig, ax = plt.subplots(figsize=(8, 3), dpi=100)
        fig.patch.set_facecolor('white')
        ax.set_facecolor('white')
        
        bars = ax.bar(fechas, asistencias, color="#3B8ED0", width=0.5)
        
        ax.set_title("Asistencias - Últimos 7 Días", fontsize=12, fontweight='bold', color="#333333")
        ax.set_ylabel("Empleados", fontsize=10, color="#333333")
        ax.tick_params(axis='x', colors='#333333')
        ax.tick_params(axis='y', colors='#333333')
        ax.spines['top'].set_visible(False)
        ax.spines['right'].set_visible(False)
        ax.spines['left'].set_color('#dddddd')
        ax.spines['bottom'].set_color('#dddddd')
        
        for bar in bars:
            height = bar.get_height()
            ax.text(bar.get_x() + bar.get_width()/2., height,
                    f'{int(height)}',
                    ha='center', va='bottom', fontsize=9, color="#333333")

        canvas = FigureCanvasTkAgg(fig, master=frame_grafico)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True, padx=10, pady=10)

    def actualizar_reloj(self):
        try:
            ahora = datetime.now()
            dias = ["LUNES", "MARTES", "MIERCOLES", "JUEVES", "VIERNES", "SABADO", "DOMINGO"]
            meses = ["", "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]
            self.lbl_reloj.configure(text=ahora.strftime("%H:%M:%S"))
            self.lbl_fecha.configure(text=f"{dias[ahora.weekday()]}, {ahora.day} DE {meses[ahora.month]} DE {ahora.year}")
            self.job_reloj = self.after(1000, self.actualizar_reloj)
        except Exception:
            self.job_reloj = None

    def crear_kpi(self, titulo, valor, color, col, row_idx=0):
        card = ctk.CTkFrame(self.content_frame, height=150, corner_radius=15, fg_color=color)
        card.grid(row=row_idx, column=col, padx=15, pady=10, sticky="ew")
        ctk.CTkLabel(card, text=titulo, font=("Roboto", 16, "bold"), text_color="white").pack(pady=(25, 5), padx=20, anchor="w")
        ctk.CTkLabel(card, text=valor, font=("Roboto", 36, "bold"), text_color="white").pack(pady=0, padx=20, anchor="w")

    def mostrar_empleados(self):
        self.limpiar_content()
        self.header_label.configure(text="Directorio de Personal")
        
        table_frame = ctk.CTkFrame(self.content_frame, fg_color="transparent")
        table_frame.pack(fill="both", expand=True)

        cols = ("ID Empleado", "Nombre", "Apellidos")
        tabla = ttk.Treeview(table_frame, columns=cols, show="headings", style="Treeview")
        for col in cols:
            tabla.heading(col, text=col)
            tabla.column(col, width=200, anchor="center")

        scroll = ctk.CTkScrollbar(table_frame, orientation="vertical", command=tabla.yview)
        tabla.configure(yscroll=scroll.set)
        tabla.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        datos = db.ejecutar_query("SELECT emp_code, first_name, last_name FROM personnel_employee ORDER BY emp_code") if db.conexion else [("001", "MODO", "OFFLINE")]
        if datos:
            for row in datos:
                tabla.insert("", tk.END, values=(row[0], row[1], row[2]))

    def mostrar_reportes(self):
        self.limpiar_content()
        self.header_label.configure(text="Registro de Actividad y Accesos")

        filtro_frame = ctk.CTkFrame(self.content_frame, fg_color=("gray90", "gray15"), corner_radius=10)
        filtro_frame.pack(fill="x", pady=(0, 15), ipady=10)

        ctk.CTkLabel(filtro_frame, text="Filtros:", font=("Roboto", 14, "bold")).pack(side="left", padx=(20, 10))
        
        self.entry_fecha_ini = DateEntry(filtro_frame, width=12, background='darkblue', foreground='white', borderwidth=2, date_pattern='yyyy-mm-dd')
        self.entry_fecha_ini.pack(side="left", padx=5)
        
        self.entry_fecha_fin = DateEntry(filtro_frame, width=12, background='darkblue', foreground='white', borderwidth=2, date_pattern='yyyy-mm-dd')
        self.entry_fecha_fin.pack(side="left", padx=5)

        self.entry_emp = ctk.CTkEntry(filtro_frame, placeholder_text="ID Empleado (Opcional)", width=160)
        self.entry_emp.pack(side="left", padx=5)

        btn_excel = ctk.CTkButton(filtro_frame, text="⬇️ Excel", fg_color="#107C41", hover_color="#0b5c30", width=100, command=self.descargar_excel)
        btn_excel.pack(side="right", padx=20)

        btn_buscar = ctk.CTkButton(filtro_frame, text="🔍 Buscar", command=self.ejecutar_busqueda_reportes, width=100)
        btn_buscar.pack(side="right", padx=5)

        self.table_frame_rep = ctk.CTkFrame(self.content_frame, fg_color="transparent")
        self.table_frame_rep.pack(fill="both", expand=True)

        self.cols_reportes = ("Nombre Empleado", "Id Empleado", "Fecha", "Día", "Hora Entrada", "Salida Comida", "Entrada Comida", "Hora Salida")
        self.tabla_reportes = ttk.Treeview(self.table_frame_rep, columns=self.cols_reportes, show="headings", style="Treeview")
        
        anchos = [250, 100, 100, 120, 100, 100, 100, 100]
        for col, ancho in zip(self.cols_reportes, anchos):
            self.tabla_reportes.heading(col, text=col)
            self.tabla_reportes.column(col, width=ancho, anchor="center")
            
        scroll = ctk.CTkScrollbar(self.table_frame_rep, orientation="vertical", command=self.tabla_reportes.yview)
        self.tabla_reportes.configure(yscroll=scroll.set)
        self.tabla_reportes.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

    def ejecutar_busqueda_reportes(self):
        for item in self.tabla_reportes.get_children():
            self.tabla_reportes.delete(item)

        f_ini = self.entry_fecha_ini.get()
        f_fin = self.entry_fecha_fin.get()
        e_id = self.entry_emp.get()

        if not f_ini or not f_fin:
            messagebox.showwarning("Filtro Requerido", "Por favor ingresa al menos las fechas de inicio y fin.")
            return

        if not db.conexion:
            self.tabla_reportes.insert("", tk.END, values=("MODO OFFLINE", "001", f_ini, "LUNES", "08:00:00", "14:00:00", "15:00:00", "18:00:00"))
            return

        query_emp = "SELECT emp_code, first_name, last_name FROM personnel_employee"
        params_emp = []
        if e_id:
            query_emp += " WHERE emp_code = ?"
            params_emp.append(e_id)
        query_emp += " ORDER BY emp_code"
        empleados = db.ejecutar_query(query_emp, tuple(params_emp))

        if not empleados:
            messagebox.showinfo("Info", "No se encontraron empleados.")
            return

        query_trans = """
            SELECT e.emp_code, CAST(t.punch_time AS DATE), CAST(t.punch_time AS TIME)
            FROM iclock_transaction t
            JOIN personnel_employee e ON t.emp_code = e.emp_code
            WHERE CAST(t.punch_time AS DATE) BETWEEN ? AND ?
        """
        params_trans = [f_ini, f_fin]
        if e_id:
            query_trans += " AND e.emp_code = ?"
            params_trans.append(e_id)
        query_trans += " ORDER BY t.punch_time"
        
        transacciones = db.ejecutar_query(query_trans, tuple(params_trans))
        registros = {}
        if transacciones:
            for t in transacciones:
                fecha_str = t[1].strftime("%Y-%m-%d")
                key = (str(t[0]).strip(), fecha_str)
                if key not in registros:
                    registros[key] = []
                registros[key].append(t[2])

        start_date = datetime.strptime(f_ini, "%Y-%m-%d")
        end_date = datetime.strptime(f_fin, "%Y-%m-%d")
        dias_es = ["LUNES", "MARTES", "MIERCOLES", "JUEVES", "VIERNES", "SABADO", "DOMINGO"]

        curr = start_date
        while curr <= end_date:
            f_actual = curr.strftime("%Y-%m-%d")
            dia = dias_es[curr.weekday()]
            for emp in empleados:
                key = (str(emp[0]).strip(), f_actual)
                nombre = f"{emp[1]} {emp[2]}"
                if key in registros:
                    p = registros[key]
                    ent = p[0].strftime("%H:%M:%S")
                    sal = p[-1].strftime("%H:%M:%S") if len(p) > 1 else ""
                    sal_c = p[1].strftime("%H:%M:%S") if len(p) >= 4 else ""
                    ent_c = p[2].strftime("%H:%M:%S") if len(p) >= 4 else ""
                    self.tabla_reportes.insert("", tk.END, values=(nombre, emp[0], f_actual, dia, ent, sal_c, ent_c, sal))
                else:
                    self.tabla_reportes.insert("", tk.END, values=(nombre, emp[0], f_actual, dia, "NO LABORO", "", "", ""))
            curr += timedelta(days=1)

    def descargar_excel(self):
        items = self.tabla_reportes.get_children()
        if not items:
            messagebox.showwarning("Sin Datos", "No hay registros para exportar. Realiza una búsqueda primero.")
            return

        filepath = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="Guardar Reporte como...",
            initialfile=f"Reporte_Asistencia_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )
        
        if not filepath:
            return

        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Reporte de Asistencia"

            header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid") # Azul corporativo
            header_font = Font(color="FFFFFF", bold=True)
            border_side = Side(border_style="thin", color="000000")
            thin_border = Border(left=border_side, right=border_side, top=border_side, bottom=border_side)
            center_alignment = Alignment(horizontal="center", vertical="center")
            left_alignment = Alignment(horizontal="left", vertical="center")

            ws.append(self.cols_reportes)
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.border = thin_border
                cell.alignment = center_alignment

            fill_par = PatternFill(start_color="EAEAEA", end_color="EAEAEA", fill_type="solid")
            fill_impar = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            fill_falta = PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")

            for row_idx, item in enumerate(items, start=2):
                valores = self.tabla_reportes.item(item, "values")
                ws.append(valores)
                
                es_falta = "FALTA" in valores

                for col_idx, cell in enumerate(ws[row_idx], start=1):
                    cell.border = thin_border
                    if es_falta:
                        cell.fill = fill_falta
                    else:
                        cell.fill = fill_par if row_idx % 2 == 0 else fill_impar
                    cell.alignment = left_alignment if col_idx == 1 else center_alignment

            for col in ws.columns:
                max_length = 0
                column = col[0].column_letter
                for cell in col:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = (max_length + 2)
                ws.column_dimensions[column].width = adjusted_width

            wb.save(filepath)
            messagebox.showinfo("Éxito", "El reporte en Excel se ha exportado correctamente.")
            
        except Exception as e:
            messagebox.showerror("Error", f"Ocurrió un error al generar el Excel:\n{e}")

    def mostrar_ausencias(self):
        self.limpiar_content()
        self.header_label.configure(text="Reporte de Inasistencias")

        filtro_frame = ctk.CTkFrame(self.content_frame, fg_color=("gray90", "gray15"), corner_radius=10)
        filtro_frame.pack(fill="x", pady=(0, 15), ipady=10)

        ctk.CTkLabel(filtro_frame, text="Filtros:", font=("Roboto", 14, "bold")).pack(side="left", padx=(20, 10))
        
        self.entry_fecha_ini = DateEntry(filtro_frame, width=12, background='darkblue', foreground='white', borderwidth=2, date_pattern='yyyy-mm-dd')
        self.entry_fecha_ini.pack(side="left", padx=5)
        
        self.entry_fecha_fin = DateEntry(filtro_frame, width=12, background='darkblue', foreground='white', borderwidth=2, date_pattern='yyyy-mm-dd')
        self.entry_fecha_fin.pack(side="left", padx=5)

        btn_excel = ctk.CTkButton(filtro_frame, text="⬇️ Excel", fg_color="#107C41", hover_color="#0b5c30", width=100, command=self.descargar_excel)
        btn_excel.pack(side="right", padx=20)

        btn_buscar = ctk.CTkButton(filtro_frame, text="🔍 Buscar", command=self.ejecutar_busqueda_ausencias, width=100)
        btn_buscar.pack(side="right", padx=5)

        self.table_frame_rep = ctk.CTkFrame(self.content_frame, fg_color="transparent")
        self.table_frame_rep.pack(fill="both", expand=True)

        self.cols_reportes = ("Nombre Empleado", "Id Empleado", "Fecha", "Día", "Estado")
        self.tabla_reportes = ttk.Treeview(self.table_frame_rep, columns=self.cols_reportes, show="headings", style="Treeview")
        
        anchos = [300, 100, 150, 150, 150]
        for col, ancho in zip(self.cols_reportes, anchos):
            self.tabla_reportes.heading(col, text=col)
            self.tabla_reportes.column(col, width=ancho, anchor="center")
            
        scroll = ctk.CTkScrollbar(self.table_frame_rep, orientation="vertical", command=self.tabla_reportes.yview)
        self.tabla_reportes.configure(yscroll=scroll.set)
        self.tabla_reportes.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

    def ejecutar_busqueda_ausencias(self):
        for item in self.tabla_reportes.get_children():
            self.tabla_reportes.delete(item)

        f_ini = self.entry_fecha_ini.get()
        f_fin = self.entry_fecha_fin.get()

        if not f_ini or not f_fin:
            messagebox.showwarning("Filtro Requerido", "Por favor ingresa las fechas de inicio y fin.")
            return

        if not db.conexion:
            self.tabla_reportes.insert("", tk.END, values=("MODO OFFLINE", "001", f_ini, "LUNES", "SIN CONEXION"))
            return

        empleados = db.ejecutar_query("SELECT emp_code, first_name, last_name FROM personnel_employee ORDER BY emp_code")
        if not empleados:
            messagebox.showinfo("Info", "No se encontraron empleados.")
            return

        query_trans = "SELECT e.emp_code, CAST(t.punch_time AS DATE) FROM iclock_transaction t JOIN personnel_employee e ON t.emp_code = e.emp_code WHERE CAST(t.punch_time AS DATE) BETWEEN ? AND ? GROUP BY e.emp_code, CAST(t.punch_time AS DATE)"
        transacciones = db.ejecutar_query(query_trans, (f_ini, f_fin))
        
        presentes = set()
        if transacciones:
            for t in transacciones:
                presentes.add((str(t[0]).strip(), t[1].strftime("%Y-%m-%d")))

        start_date = datetime.strptime(f_ini, "%Y-%m-%d")
        end_date = datetime.strptime(f_fin, "%Y-%m-%d")
        dias_es = ["LUNES", "MARTES", "MIERCOLES", "JUEVES", "VIERNES", "SABADO", "DOMINGO"]

        curr = start_date
        while curr <= end_date:
            f_actual = curr.strftime("%Y-%m-%d")
            dia_nombre = dias_es[curr.weekday()]
            
            for emp in empleados:
                if (str(emp[0]).strip(), f_actual) not in presentes:
                    self.tabla_reportes.insert("", tk.END, values=(f"{emp[1]} {emp[2]}", emp[0], f_actual, dia_nombre, "FALTA"))
            
            curr += timedelta(days=1)

    def generar_password_django(self, raw_password):
        iterations = 36000
        salt = base64.b64encode(os.urandom(12)).decode('ascii')
        digest = hashlib.pbkdf2_hmac('sha256', raw_password.encode('utf-8'), salt.encode('utf-8'), iterations)
        hash_val = base64.b64encode(digest).decode('ascii').strip()
        return f"pbkdf2_sha256${iterations}${salt}${hash_val}"

class LoginWindow(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Acceso - CT Scanner")
        self.geometry("400x550")
        self.resizable(False, False)
        
        x = (self.winfo_screenwidth() - 400) // 2
        y = (self.winfo_screenheight() - 550) // 2
        self.geometry(f"400x550+{x}+{y}")

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self.frame_login = ctk.CTkFrame(self, width=320, height=450, corner_radius=15)
        self.frame_login.grid(row=0, column=0, padx=20, pady=20)
        self.frame_login.grid_columnconfigure(0, weight=1)

        self.logo_img = cargar_logo_url((280, 90))
        if self.logo_img:
            ctk.CTkLabel(self.frame_login, text="", image=self.logo_img).pack(pady=(30, 10))
        else:
            ctk.CTkLabel(self.frame_login, text="CT SCANNER", font=("Roboto", 24, "bold")).pack(pady=(30, 10))

        ctk.CTkLabel(self.frame_login, text="Sistema de Ingresos y Accesos", font=("Roboto", 14), text_color="gray").pack(pady=(0, 20))

        self.usuario = ctk.CTkEntry(self.frame_login, width=250, height=40, placeholder_text="Usuario")
        self.usuario.pack(pady=10)

        self.password = ctk.CTkEntry(self.frame_login, width=250, height=40, placeholder_text="Contraseña", show="*")
        self.password.pack(pady=10)

        ctk.CTkButton(self.frame_login, text="INGRESAR", width=250, height=40, font=("Roboto", 14, "bold"), command=self.validar).pack(pady=30)

        self.bind('<Return>', lambda event: self.validar())

    def validar(self):
        user = self.usuario.get()
        code = self.password.get()
        
        if db.conexion:
            row = db.ejecutar_query("SELECT password FROM auth_user WHERE username = ?", (user,), fetchone=True)
            if row and self.verificar_password(code, row[0]):
                self.iniciar_app()
            else:
                messagebox.showerror("Error", "Usuario o contraseña incorrectos")
        else:
            if user == "admin" and code == "admin123":
                self.iniciar_app()
            else:
                msg = "Sin conexión. Modo Offline: admin/admin123"
                if db.error:
                    msg += f"\n\nDetalle del error:\n{db.error}"
                messagebox.showerror("Error", msg)

    def iniciar_app(self):
        self.withdraw()
        self.after(200, self._lanzar_principal)

    def _lanzar_principal(self):
        self.destroy()
        app = PanelAdminZKBioTime()
        app.mainloop()

    def verificar_password(self, raw_password, stored_hash):
        try:
            parts = stored_hash.split('$')
            if len(parts) == 4 and parts[0] == 'pbkdf2_sha256':
                digest = hashlib.pbkdf2_hmac('sha256', raw_password.encode('utf-8'), parts[2].encode('utf-8'), int(parts[1]))
                computed_hash = base64.b64encode(digest).decode('ascii').strip()
                return hmac.compare_digest(computed_hash, parts[3])
            return stored_hash == hashlib.sha256(raw_password.encode('utf-8')).hexdigest()
        except Exception:
            return False

if __name__ == "__main__":
    verificar_e_instalar_driver()
    login = LoginWindow()
    login.mainloop()