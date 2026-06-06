import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from tkcalendar import Calendar
from PIL import Image, ImageTk, ImageEnhance, ImageDraw, ImageFilter, ImageOps
import csv
import os
import uuid
from datetime import datetime, timedelta
import json
from collections import Counter
import threading
import time
import hashlib
from io import BytesIO
import base64
import shutil
import re
import sys

# Intentar importar módulos opcionales con manejo de errores
try:
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet
    REPORTLAB_AVAILABLE = True
except ImportError:
    REPORTLAB_AVAILABLE = False
    print("Advertencia: ReportLab no instalado. La exportación PDF estará deshabilitada.")

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False
    print("Advertencia: OpenPyXL no instalado. La exportación Excel estará deshabilitada.")

try:
    import matplotlib.pyplot as plt
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    MATPLOTLIB_AVAILABLE = True
except ImportError:
    MATPLOTLIB_AVAILABLE = False
    print("Advertencia: Matplotlib no instalado. Los gráficos estarán deshabilitados.")

try:
    import qrcode
    QRCODE_AVAILABLE = True
except ImportError:
    QRCODE_AVAILABLE = False
    print("Advertencia: QRCode no instalado. Los códigos QR estarán deshabilitados.")

# ---------------- CONFIG ----------------
ARCHIVO = "pagos.csv"
ARCHIVO_BACKUP = "pagos_backup.json"
FOTOS_DIR = "fotos_empleados"
REPORTES_DIR = "reportes"
CONFIG_FILE = "config.json"

ROLES = ["Mecánico", "Asistente", "Administrador", "Practicante", "Vendedor", "Gerente", "Supervisor", "Jefe Taller"]
METODOS = ["Efectivo", "Yape", "Plin", "Transferencia", "Tarjeta", "Depósito", "PayPal", "Criptomonedas"]

# Crear directorios necesarios
for directorio in [FOTOS_DIR, REPORTES_DIR]:
    if not os.path.exists(directorio):
        os.makedirs(directorio)

# ---------------- CONFIGURACIÓN DE TEMAS ----------------
TEMAS = {
    "Clásico": {
        "bg": "#f5f5f5", "primary": "#2E7D32", "secondary": "#E98F1F",
        "danger": "#C62828", "info": "#1565C0", "success": "#43A047",
        "warning": "#F57C00", "purple": "#6A1B9A", "gray": "#546E7A",
        "text": "#333333", "header_text": "white", "card_bg": "white"
    },
    "Oscuro": {
        "bg": "#1e1e1e", "primary": "#0D47A1", "secondary": "#FF6F00",
        "danger": "#B71C1C", "info": "#0097A7", "success": "#2E7D32",
        "warning": "#FF8F00", "purple": "#4A148C", "gray": "#424242",
        "text": "#E0E0E0", "header_text": "white", "card_bg": "#2d2d2d"
    },
    "Moderno": {
        "bg": "#E8EAF6", "primary": "#3949AB", "secondary": "#FF4081",
        "danger": "#E53935", "info": "#00ACC1", "success": "#43A047",
        "warning": "#FFA726", "purple": "#AB47BC", "gray": "#78909C",
        "text": "#263238", "header_text": "white", "card_bg": "white"
    },
    "Pastel": {
        "bg": "#FCE4EC", "primary": "#81C784", "secondary": "#FFB74D",
        "danger": "#E57373", "info": "#4FC3F7", "success": "#AED581",
        "warning": "#FFD54F", "purple": "#CE93D8", "gray": "#BCAAA4",
        "text": "#4E342E", "header_text": "#4E342E", "card_bg": "white"
    },
    "Navidad": {
        "bg": "#E8F5E9", "primary": "#C62828", "secondary": "#2E7D32",
        "danger": "#D32F2F", "info": "#1565C0", "success": "#388E3C",
        "warning": "#F57C00", "purple": "#7B1FA2", "gray": "#616161",
        "text": "#1B5E20", "header_text": "#FFD700", "card_bg": "white"
    },
    "Oceánico": {
        "bg": "#E0F7FA", "primary": "#006064", "secondary": "#FF6D00",
        "danger": "#D32F2F", "info": "#0288D1", "success": "#00796B",
        "warning": "#F57C00", "purple": "#8E24AA", "gray": "#546E7A",
        "text": "#004D40", "header_text": "white", "card_bg": "white"
    }
}

# ---------------- FUNCIONES BASE ----------------
def guardar_pago(data):
    existe = os.path.isfile(ARCHIVO)
    with open(ARCHIVO, "a", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        if not existe:
            writer.writerow(["ID", "DNI", "Nombre", "Rol", "Monto", "Método", "Fecha", "Hora", "Observaciones", "Foto", "Email", "Telefono"])
        writer.writerow(data)

def leer_pagos():
    if not os.path.isfile(ARCHIVO):
        return []
    with open(ARCHIVO, "r", newline="", encoding="utf-8") as f:
        rows = list(csv.reader(f))
        return rows[1:] if len(rows) > 1 else []

def sobrescribir_pagos(pagos):
    with open(ARCHIVO, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["ID", "DNI", "Nombre", "Rol", "Monto", "Método", "Fecha", "Hora", "Observaciones", "Foto", "Email", "Telefono"])
        writer.writerows(pagos)

def hacer_backup():
    try:
        pagos = leer_pagos()
        backup_data = {
            "fecha": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "pagos": pagos,
            "config": cargar_configuracion() if os.path.exists(CONFIG_FILE) else {}
        }
        with open(ARCHIVO_BACKUP, "w", encoding="utf-8") as f:
            json.dump(backup_data, f, indent=2, ensure_ascii=False)
        return True
    except:
        return False

def restaurar_backup():
    if not os.path.exists(ARCHIVO_BACKUP):
        messagebox.showwarning("Atención", "No existe backup")
        return False
    
    try:
        with open(ARCHIVO_BACKUP, "r", encoding="utf-8") as f:
            backup_data = json.load(f)
        
        pagos = backup_data.get("pagos", [])
        sobrescribir_pagos(pagos)
        return True
    except:
        return False

def validar_monto(monto_str):
    try:
        monto = float(monto_str)
        return monto > 0 and monto < 1000000
    except:
        return False

def validar_dni(dni):
    if not dni:
        return True
    return dni.isdigit() and len(dni) in [8, 12, 15]

def generar_hash(texto):
    return hashlib.sha256(texto.encode()).hexdigest()[:16]

def generar_qr_simple(datos, nombre_archivo):
    """Versión simple de QR sin librería externa"""
    if not QRCODE_AVAILABLE:
        return None
    try:
        qr = qrcode.QRCode(version=1, box_size=10, border=5)
        qr.add_data(datos)
        qr.make(fit=True)
        img = qr.make_image(fill_color="black", back_color="white")
        ruta = os.path.join(FOTOS_DIR, nombre_archivo)
        img.save(ruta)
        return ruta
    except:
        return None

def guardar_configuracion(config):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=2)

def cargar_configuracion():
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {"tema": "Clásico", "auto_backup": True, "backup_interval": 30}

# ---------------- CLASE DE NOTIFICACIONES ----------------
class Notificacion:
    def __init__(self, root):
        self.root = root
        self.notificaciones = []
    
    def mostrar(self, mensaje, tipo="info", duracion=3000):
        colores = {"success": "#4CAF50", "error": "#f44336", "warning": "#ff9800", "info": "#2196F3"}
        frame = tk.Frame(self.root, bg=colores.get(tipo, colores["info"]), relief="flat", bd=0)
        frame.place(relx=0.5, rely=0.95, anchor="s")
        
        label = tk.Label(frame, text=mensaje, font=("Arial", 10), bg=colores.get(tipo, colores["info"]), fg="white", padx=20, pady=8)
        label.pack()
        
        self.notificaciones.append(frame)
        self.root.after(duracion, lambda: self.cerrar(frame))
        
        # Animación de entrada
        frame.place(relx=0.5, rely=1.0, anchor="s")
        self.animar_entrada(frame)
    
    def animar_entrada(self, frame, paso=0):
        if paso < 20:
            nueva_y = 0.95 - (paso * 0.005)
            frame.place(relx=0.5, rely=nueva_y, anchor="s")
            self.root.after(20, lambda: self.animar_entrada(frame, paso + 1))
    
    def cerrar(self, frame):
        frame.destroy()
        if frame in self.notificaciones:
            self.notificaciones.remove(frame)

# ---------------- CLASE PRINCIPAL ----------------
class RegistroPagos:
    def __init__(self, root):
        self.root = root
        self.root.title("💰 Sistema Premium de Pagos - Moto Repuestos Chahua")
        self.root.geometry("1400x800")
        self.root.state('zoomed')
        
        # Cargar configuración
        self.config = cargar_configuracion()
        self.current_theme = self.config.get("tema", "Clásico")
        self.colors = TEMAS[self.current_theme]
        
        # Variables
        self.foto_path = None
        self.current_user = "Administrador"
        self.auto_backup = self.config.get("auto_backup", True)
        self.carrito_compras = []
        
        self.setup_background()
        self.crear_menu()
        self.crear_ui()
        self.cargar_tabla()
        self.actualizar_reloj()
        
        # Inicializar sistemas
        self.notificacion = Notificacion(self.root)
        
        if self.auto_backup:
            self.programar_backup()
        
        self.notificacion.mostrar(f"🎉 ¡Bienvenido {self.current_user}! Sistema listo", "success", 2000)
    
    def setup_background(self):
        # Fondo simple sin logo para evitar errores
        self.root.configure(bg=self.colors['bg'])
    
    def cambiar_tema(self, tema):
        self.current_theme = tema
        self.colors = TEMAS[tema]
        self.config['tema'] = tema
        guardar_configuracion(self.config)
        
        # Recargar UI
        for widget in self.root.winfo_children():
            widget.destroy()
        
        self.setup_background()
        self.crear_menu()
        self.crear_ui()
        self.cargar_tabla()
        self.actualizar_reloj()
        self.notificacion.mostrar(f"🎨 Tema cambiado a {tema}", "info", 1500)
    
    def crear_menu(self):
        menubar = tk.Menu(self.root)
        self.root.config(menu=menubar)
        
        # Archivo
        archivo_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="📁 Archivo", menu=archivo_menu)
        archivo_menu.add_command(label="💾 Backup Manual", command=self.hacer_backup)
        archivo_menu.add_command(label="🔄 Restaurar Backup", command=self.restaurar_backup)
        archivo_menu.add_separator()
        if OPENPYXL_AVAILABLE:
            archivo_menu.add_command(label="📊 Exportar Excel", command=self.exportar_excel)
        if REPORTLAB_AVAILABLE:
            archivo_menu.add_command(label="📄 Exportar PDF", command=self.exportar_pdf)
        archivo_menu.add_separator()
        archivo_menu.add_command(label="⚙️ Configuración", command=self.configuracion)
        archivo_menu.add_separator()
        archivo_menu.add_command(label="🚪 Salir", command=self.root.quit)
        
        # Ver
        ver_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="👁️ Ver", menu=ver_menu)
        
        temas_menu = tk.Menu(ver_menu, tearoff=0)
        ver_menu.add_cascade(label="🎨 Temas", menu=temas_menu)
        for tema in TEMAS.keys():
            temas_menu.add_command(label=tema, command=lambda t=tema: self.cambiar_tema(t))
        
        ver_menu.add_separator()
        if MATPLOTLIB_AVAILABLE:
            ver_menu.add_command(label="📊 Dashboard", command=self.mostrar_dashboard)
            ver_menu.add_command(label="📈 Panel de Control", command=self.panel_control)
        
        # Herramientas
        herramientas_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="🛠️ Herramientas", menu=herramientas_menu)
        if MATPLOTLIB_AVAILABLE:
            herramientas_menu.add_command(label="📈 Estadísticas Avanzadas", command=self.mostrar_estadisticas)
        herramientas_menu.add_command(label="🔍 Búsqueda Avanzada", command=self.busqueda_avanzada)
        herramientas_menu.add_command(label="📅 Reporte por Fechas", command=self.reporte_fechas)
        if MATPLOTLIB_AVAILABLE:
            herramientas_menu.add_command(label="📊 Comparativa Mensual", command=self.comparativa_mensual)
        herramientas_menu.add_separator()
        herramientas_menu.add_command(label="📦 Carrito de Compras", command=self.mostrar_carrito)
        herramientas_menu.add_separator()
        herramientas_menu.add_command(label="🗑️ Limpiar Todo", command=self.limpiar_todo)
        
        # Ayuda
        ayuda_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="❓ Ayuda", menu=ayuda_menu)
        ayuda_menu.add_command(label="📖 Manual", command=self.mostrar_manual)
        ayuda_menu.add_command(label="🎥 Tutorial", command=self.mostrar_tutorial)
        ayuda_menu.add_command(label="ℹ️ Acerca de", command=self.acerca_de)
    
    # ----------- UI PRINCIPAL -----------
    def crear_ui(self):
        # Panel superior
        top_panel = tk.Frame(self.root, bg=self.colors['primary'], height=120)
        top_panel.pack(fill="x")
        top_panel.pack_propagate(False)
        
        left_frame = tk.Frame(top_panel, bg=self.colors['primary'])
        left_frame.pack(side="left", padx=30, pady=15)
        
        tk.Label(left_frame, text="🏍️ MOTO REPUESTOS CHAHUA", 
                font=("Arial Black", 20), bg=self.colors['primary'], fg=self.colors['header_text']).pack()
        tk.Label(left_frame, text="Sistema Premium de Gestión de Pagos", 
                font=("Arial", 10), bg=self.colors['primary'], fg=self.colors['header_text']).pack()
        
        right_frame = tk.Frame(top_panel, bg=self.colors['primary'])
        right_frame.pack(side="right", padx=30, pady=15)
        
        self.reloj_label = tk.Label(right_frame, font=("Arial", 14, "bold"), 
                                    bg=self.colors['primary'], fg=self.colors['header_text'])
        self.reloj_label.pack()
        self.fecha_label = tk.Label(right_frame, font=("Arial", 10), 
                                    bg=self.colors['primary'], fg=self.colors['header_text'])
        self.fecha_label.pack()
        tk.Label(right_frame, text=f"👤 {self.current_user}", font=("Arial", 10, "bold"), 
                bg=self.colors['primary'], fg=self.colors['header_text']).pack()
        
        # KPI Panel
        kpi_frame = tk.Frame(self.root, bg=self.colors['bg'], height=80)
        kpi_frame.pack(fill="x", padx=15, pady=10)
        
        self.kpi_labels = {}
        kpis = [
            ("📊 Total Pagos", "total_pagos", "#2E7D32"),
            ("💰 Monto Total", "total_monto", "#E98F1F"),
            ("📈 Promedio", "promedio", "#1565C0"),
            ("📅 Pagos Hoy", "pagos_hoy", "#43A047"),
            ("👥 Empleados", "empleados", "#00838F"),
            ("💳 Métodos", "metodos", "#AD1457")
        ]
        
        for text, key, color in kpis:
            frame = tk.Frame(kpi_frame, bg="white", relief="raised", bd=1)
            frame.pack(side="left", padx=6, pady=5, expand=True, fill="both")
            tk.Label(frame, text=text, font=("Arial", 8), bg="white", fg="gray").pack(pady=(5,0))
            label_valor = tk.Label(frame, text="0", font=("Arial", 13, "bold"), bg="white", fg=color)
            label_valor.pack(pady=5)
            self.kpi_labels[key] = label_valor
        
        # Contenedor principal con scroll
        canvas_container = tk.Canvas(self.root, highlightthickness=0, bg=self.colors['bg'])
        scrollbar = ttk.Scrollbar(self.root, orient="vertical", command=canvas_container.yview)
        scrollable_frame = tk.Frame(canvas_container, bg=self.colors['bg'])
        
        scrollable_frame.bind("<Configure>", lambda e: canvas_container.configure(scrollregion=canvas_container.bbox("all")))
        canvas_container.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas_container.configure(yscrollcommand=scrollbar.set)
        
        canvas_container.pack(side="left", fill="both", expand=True, padx=15)
        scrollbar.pack(side="right", fill="y")
        
        # Panel principal dividido
        main_container = tk.Frame(scrollable_frame, bg=self.colors['bg'])
        main_container.pack(fill="both", expand=True)
        
        # Columna izquierda - Formulario
        left_column = tk.Frame(main_container, bg=self.colors['bg'])
        left_column.pack(side="left", fill="both", expand=True, padx=(0, 8))
        
        # Columna derecha - Foto
        right_column = tk.Frame(main_container, bg=self.colors['bg'])
        right_column.pack(side="right", fill="both", expand=True, padx=(8, 0))
        
        self.crear_formulario(left_column)
        self.crear_panel_foto(right_column)
        
        # Tabla de pagos
        table_frame = tk.LabelFrame(scrollable_frame, text="📋 Registro de Pagos", 
                                    bg="white", font=("Arial", 11, "bold"), fg=self.colors['primary'])
        table_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        self.crear_tabla(table_frame)
        
        # Barra de estado
        self.status_bar = tk.Label(self.root, text="✅ Sistema listo", bg=self.colors['gray'], 
                                    fg="white", font=("Arial", 8), anchor="w", padx=10)
        self.status_bar.place(relx=0, rely=0.98, relwidth=1)
        
        self.actualizar_kpis()
    
    def crear_formulario(self, parent):
        form = tk.LabelFrame(parent, text="📝 Datos del Pago", bg="white", 
                            font=("Arial", 11, "bold"), fg=self.colors['primary'], padx=20, pady=15)
        form.pack(fill="both", expand=True, pady=5)
        
        # Campos del formulario
        self.widgets = {}
        
        # DNI
        tk.Label(form, text="DNI:", bg="white", font=("Arial", 9, "bold"), fg="#333").grid(row=0, column=0, padx=5, pady=5, sticky="w")
        self.widgets['entry_dni'] = tk.Entry(form, width=20, font=("Arial", 9), relief="solid", bd=1)
        self.widgets['entry_dni'].grid(row=0, column=1, padx=5, pady=5, sticky="ew")
        
        # Nombre
        tk.Label(form, text="Nombre Completo:", bg="white", font=("Arial", 9, "bold"), fg="#333").grid(row=0, column=2, padx=5, pady=5, sticky="w")
        self.widgets['entry_nombre'] = tk.Entry(form, width=25, font=("Arial", 9), relief="solid", bd=1)
        self.widgets['entry_nombre'].grid(row=0, column=3, padx=5, pady=5, sticky="ew")
        
        # Rol
        tk.Label(form, text="Rol:", bg="white", font=("Arial", 9, "bold"), fg="#333").grid(row=0, column=4, padx=5, pady=5, sticky="w")
        self.widgets['combo_rol'] = ttk.Combobox(form, values=ROLES, state="readonly", width=18, font=("Arial", 9))
        self.widgets['combo_rol'].set("Seleccionar")
        self.widgets['combo_rol'].grid(row=0, column=5, padx=5, pady=5, sticky="ew")
        
        # Monto
        tk.Label(form, text="Monto (S/):", bg="white", font=("Arial", 9, "bold"), fg="#333").grid(row=1, column=0, padx=5, pady=5, sticky="w")
        self.widgets['entry_monto'] = tk.Entry(form, width=20, font=("Arial", 9), relief="solid", bd=1)
        self.widgets['entry_monto'].grid(row=1, column=1, padx=5, pady=5, sticky="ew")
        
        # Método
        tk.Label(form, text="Método de Pago:", bg="white", font=("Arial", 9, "bold"), fg="#333").grid(row=1, column=2, padx=5, pady=5, sticky="w")
        self.widgets['combo_metodo'] = ttk.Combobox(form, values=METODOS, state="readonly", width=18, font=("Arial", 9))
        self.widgets['combo_metodo'].set("Seleccionar")
        self.widgets['combo_metodo'].grid(row=1, column=3, padx=5, pady=5, sticky="ew")
        
        # Fecha
        tk.Label(form, text="Fecha:", bg="white", font=("Arial", 9, "bold"), fg="#333").grid(row=1, column=4, padx=5, pady=5, sticky="w")
        self.widgets['calendario'] = Calendar(form, selectmode="day", date_pattern="yyyy-mm-dd", width=20,
                                 background=self.colors['info'], foreground='white',
                                 normalbackground="white", weekendbackground="#f0f0f0",
                                 headersbackground=self.colors['info'], headersforeground='white')
        self.widgets['calendario'].selection_set(datetime.now().strftime("%Y-%m-%d"))
        self.widgets['calendario'].grid(row=1, column=5, padx=5, pady=5, sticky="ew")
        
        # Observaciones
        tk.Label(form, text="Observaciones:", bg="white", font=("Arial", 9, "bold"), fg="#333").grid(row=2, column=0, padx=5, pady=5, sticky="w")
        self.widgets['entry_obs'] = tk.Entry(form, width=60, font=("Arial", 9), relief="solid", bd=1)
        self.widgets['entry_obs'].grid(row=2, column=1, columnspan=5, padx=5, pady=5, sticky="ew")
        
        # Email
        tk.Label(form, text="Email:", bg="white", font=("Arial", 9, "bold"), fg="#333").grid(row=3, column=0, padx=5, pady=5, sticky="w")
        self.widgets['entry_email'] = tk.Entry(form, width=30, font=("Arial", 9), relief="solid", bd=1)
        self.widgets['entry_email'].grid(row=3, column=1, columnspan=2, padx=5, pady=5, sticky="ew")
        
        # Teléfono
        tk.Label(form, text="Teléfono:", bg="white", font=("Arial", 9, "bold"), fg="#333").grid(row=3, column=3, padx=5, pady=5, sticky="w")
        self.widgets['entry_telefono'] = tk.Entry(form, width=20, font=("Arial", 9), relief="solid", bd=1)
        self.widgets['entry_telefono'].grid(row=3, column=4, columnspan=2, padx=5, pady=5, sticky="ew")
        
        # Expandir columnas
        for i in range(6):
            form.grid_columnconfigure(i, weight=1)
        
        # Botones de acción
        btn_frame = tk.Frame(form, bg="white")
        btn_frame.grid(row=4, column=0, columnspan=6, pady=15)
        
        botones = [
            ("➕ AGREGAR", self.agregar_pago, self.colors['success']),
            ("✏️ EDITAR", self.editar_pago, self.colors['warning']),
            ("❌ ELIMINAR", self.eliminar_pago, self.colors['danger']),
            ("🗑️ LIMPIAR", self.limpiar_formulario, self.colors['gray']),
            ("💾 GUARDAR", self.guardar_borrador, self.colors['info']),
            ("📦 CARRITO", self.agregar_carrito, self.colors['secondary']),
            ("🖨️ IMPRIMIR", self.imprimir_recibo, self.colors['primary'])
        ]
        
        for i, (text, cmd, color) in enumerate(botones):
            btn = tk.Button(btn_frame, text=text, command=cmd, bg=color, fg="white",
                          font=("Arial", 8, "bold"), width=11, cursor="hand2", relief="flat")
            btn.grid(row=i//4, column=i%4, padx=4, pady=4)
    
    def crear_panel_foto(self, parent):
        # Panel de foto
        foto_frame = tk.LabelFrame(parent, text="📸 Foto del Empleado", bg="white", 
                                   font=("Arial", 11, "bold"), fg=self.colors['primary'])
        foto_frame.pack(fill="both", expand=True, pady=5)
        
        # Área de foto
        self.foto_label = tk.Label(foto_frame, bg="#E0E0E0", relief="ridge", bd=3)
        self.foto_label.pack(pady=15, padx=15)
        
        self.placeholder_img = self.create_placeholder(250, 250)
        self.foto_label.config(image=self.placeholder_img, width=250, height=250)
        self.foto_label.image = self.placeholder_img
        
        # Botones de foto
        btn_frame = tk.Frame(foto_frame, bg="white")
        btn_frame.pack(pady=10)
        
        tk.Button(btn_frame, text="📷 Cargar Foto", command=self.cargar_foto,
                 bg=self.colors['info'], fg="white", font=("Arial", 8), width=12, cursor="hand2").pack(side="left", padx=5)
        tk.Button(btn_frame, text="🎨 Editar Foto", command=self.editar_foto,
                 bg=self.colors['warning'], fg="white", font=("Arial", 8), width=12, cursor="hand2").pack(side="left", padx=5)
        tk.Button(btn_frame, text="🗑️ Quitar Foto", command=self.quitar_foto,
                 bg=self.colors['danger'], fg="white", font=("Arial", 8), width=12, cursor="hand2").pack(side="left", padx=5)
        
        self.foto_info = tk.Label(foto_frame, text="Sin foto", bg="white", font=("Arial", 8), fg="gray")
        self.foto_info.pack(pady=5)
        
        # Último pago
        preview_frame = tk.LabelFrame(parent, text="🔄 Último Registro", bg="white",
                                      font=("Arial", 9, "bold"), fg=self.colors['primary'])
        preview_frame.pack(fill="x", pady=5)
        
        self.preview_label = tk.Label(preview_frame, text="No hay registros", bg="white", 
                                       font=("Arial", 8), fg="gray", wraplength=280)
        self.preview_label.pack(pady=10)
    
    def create_placeholder(self, width, height):
        img = Image.new('RGB', (width, height), color='#E0E0E0')
        draw = ImageDraw.Draw(img)
        draw.text((width//2-30, height//2-10), "📷", fill='gray')
        return ImageTk.PhotoImage(img)
    
    def crear_tabla(self, parent):
        table_container = tk.Frame(parent)
        table_container.pack(fill="both", expand=True, padx=5, pady=5)
        
        scroll_y = ttk.Scrollbar(table_container, orient="vertical")
        scroll_x = ttk.Scrollbar(table_container, orient="horizontal")
        
        cols = ("ID", "DNI", "Nombre", "Rol", "Monto", "Método", "Fecha", "Hora", "Obs")
        self.tabla = ttk.Treeview(table_container, columns=cols, show="headings", height=15,
                                  yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        
        scroll_y.config(command=self.tabla.yview)
        scroll_x.config(command=self.tabla.xview)
        
        column_widths = {"ID": 70, "DNI": 90, "Nombre": 150, "Rol": 100,
                        "Monto": 80, "Método": 100, "Fecha": 90, "Hora": 70, "Obs": 180}
        
        for col in cols:
            self.tabla.heading(col, text=col, command=lambda c=col: self.sort_column(c))
            self.tabla.column(col, width=column_widths.get(col, 100), anchor="center")
        
        style = ttk.Style()
        style.configure("Treeview", rowheight=25, font=("Arial", 9))
        style.configure("Treeview.Heading", font=("Arial", 9, "bold"))
        
        self.tabla.grid(row=0, column=0, sticky="nsew")
        scroll_y.grid(row=0, column=1, sticky="ns")
        scroll_x.grid(row=1, column=0, sticky="ew")
        
        table_container.grid_rowconfigure(0, weight=1)
        table_container.grid_columnconfigure(0, weight=1)
        
        self.tabla.bind("<Double-1>", lambda e: self.editar_pago())
        self.tabla.bind("<Button-3>", self.menu_contextual)
    
    def menu_contextual(self, event):
        item = self.tabla.identify_row(event.y)
        if item:
            self.tabla.selection_set(item)
            menu = tk.Menu(self.root, tearoff=0)
            menu.add_command(label="✏️ Editar", command=self.editar_pago)
            menu.add_command(label="❌ Eliminar", command=self.eliminar_pago)
            menu.add_separator()
            menu.add_command(label="📋 Ver Detalles", command=self.ver_detalles)
            menu.add_command(label="🖨️ Imprimir", command=self.imprimir_recibo)
            menu.post(event.x_root, event.y_root)
    
    def ver_detalles(self):
        seleccion = self.tabla.selection()
        if not seleccion:
            return
        
        valores = self.tabla.item(seleccion[0], "values")
        
        detalle = tk.Toplevel(self.root)
        detalle.title("Detalles del Pago")
        detalle.geometry("500x550")
        detalle.configure(bg="white")
        
        detalle.update_idletasks()
        x = (detalle.winfo_screenwidth() // 2) - (500 // 2)
        y = (detalle.winfo_screenheight() // 2) - (550 // 2)
        detalle.geometry(f'500x550+{x}+{y}')
        
        tk.Label(detalle, text="DETALLES COMPLETOS", font=("Arial Black", 14), 
                bg="white", fg=self.colors['primary']).pack(pady=15)
        
        info_frame = tk.Frame(detalle, bg="white")
        info_frame.pack(pady=10, padx=30)
        
        detalles = [
            ("🆔 ID:", valores[0]), ("🆔 DNI:", valores[1]), ("👤 Nombre:", valores[2]),
            ("💼 Rol:", valores[3]), ("💰 Monto:", f"S/ {valores[4]}"), ("💳 Método:", valores[5]),
            ("📅 Fecha:", valores[6]), ("⏰ Hora:", valores[7]), ("📝 Observaciones:", valores[8] if len(valores) > 8 else "Ninguna")
        ]
        
        for campo, valor in detalles:
            frame = tk.Frame(info_frame, bg="white")
            frame.pack(fill="x", pady=4)
            tk.Label(frame, text=campo, width=14, anchor="w", bg="white", 
                    font=("Arial", 9, "bold")).pack(side="left")
            tk.Label(frame, text=valor, anchor="w", bg="white", 
                    font=("Arial", 9)).pack(side="left", padx=10)
        
        # Buscar foto
        pagos_completos = leer_pagos()
        for p in pagos_completos:
            if p[0] == valores[0]:
                if len(p) > 9 and p[9] and os.path.exists(p[9]):
                    try:
                        img = Image.open(p[9])
                        img = img.resize((150, 150), Image.Resampling.LANCZOS)
                        foto_tk = ImageTk.PhotoImage(img)
                        foto_label = tk.Label(info_frame, image=foto_tk, bg="white")
                        foto_label.image = foto_tk
                        foto_label.pack(pady=10)
                    except:
                        pass
                break
        
        tk.Button(detalle, text="Cerrar", command=detalle.destroy,
                 bg=self.colors['gray'], fg="white", font=("Arial", 10), cursor="hand2").pack(pady=15)
    
    # ----------- FUNCIONES DE FOTO -----------
    def cargar_foto(self):
        archivo = filedialog.askopenfilename(title="Seleccionar foto", 
            filetypes=[("Imágenes", "*.jpg *.jpeg *.png *.bmp *.gif *.webp")])
        
        if archivo:
            try:
                img = Image.open(archivo)
                img = img.resize((250, 250), Image.Resampling.LANCZOS)
                
                nombre_foto = f"{uuid.uuid4()}.jpg"
                ruta_foto = os.path.join(FOTOS_DIR, nombre_foto)
                img.save(ruta_foto, "JPEG", quality=85)
                
                self.foto_path = ruta_foto
                self.foto_img = ImageTk.PhotoImage(img)
                self.foto_label.config(image=self.foto_img)
                self.foto_label.image = self.foto_img
                self.foto_info.config(text=f"✅ Foto cargada", fg="green")
                self.notificacion.mostrar("📸 Foto cargada exitosamente", "success", 1500)
                
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo cargar: {str(e)}")
    
    def editar_foto(self):
        if not self.foto_path or not os.path.exists(self.foto_path):
            messagebox.showwarning("Atención", "Primero cargue una foto")
            return
        
        edit_win = tk.Toplevel(self.root)
        edit_win.title("🎨 Editor de Foto")
        edit_win.geometry("450x500")
        edit_win.configure(bg="white")
        
        tk.Label(edit_win, text="EDITOR DE FOTO", font=("Arial Black", 12), 
                bg="white", fg=self.colors['primary']).pack(pady=10)
        
        # Vista previa
        img_original = Image.open(self.foto_path)
        img_original.thumbnail((250, 250))
        preview = ImageTk.PhotoImage(img_original)
        preview_label = tk.Label(edit_win, image=preview, bg="white")
        preview_label.image = preview
        preview_label.pack(pady=10)
        
        efectos_frame = tk.Frame(edit_win, bg="white")
        efectos_frame.pack(pady=10)
        
        def aplicar_efecto(efecto):
            try:
                img = Image.open(self.foto_path)
                if efecto == "Blur":
                    img = img.filter(ImageFilter.BLUR)
                elif efecto == "Contour":
                    img = img.filter(ImageFilter.CONTOUR)
                elif efecto == "Sharpen":
                    img = img.filter(ImageFilter.SHARPEN)
                elif efecto == "Rotar 90°":
                    img = img.rotate(90, expand=True)
                elif efecto == "Rotar 180°":
                    img = img.rotate(180, expand=True)
                elif efecto == "Negativo":
                    img = ImageOps.invert(img.convert('RGB'))
                elif efecto == "Escala Grises":
                    img = ImageOps.grayscale(img)
                elif efecto == "Brillo +":
                    enhancer = ImageEnhance.Brightness(img)
                    img = enhancer.enhance(1.3)
                elif efecto == "Contraste +":
                    enhancer = ImageEnhance.Contrast(img)
                    img = enhancer.enhance(1.3)
                
                img.save(self.foto_path, "JPEG", quality=85)
                img = img.resize((250, 250), Image.Resampling.LANCZOS)
                self.foto_img = ImageTk.PhotoImage(img)
                self.foto_label.config(image=self.foto_img)
                self.foto_label.image = self.foto_img
                
                # Actualizar preview
                new_preview = img.resize((250, 250), Image.Resampling.LANCZOS)
                new_preview_tk = ImageTk.PhotoImage(new_preview)
                preview_label.config(image=new_preview_tk)
                preview_label.image = new_preview_tk
                
                self.notificacion.mostrar(f"🎨 Efecto aplicado: {efecto}", "info", 1000)
            except Exception as e:
                messagebox.showerror("Error", str(e))
        
        efectos = ["Blur", "Contour", "Sharpen", "Rotar 90°", "Rotar 180°", "Negativo", "Escala Grises", "Brillo +", "Contraste +"]
        
        for i, efecto in enumerate(efectos):
            btn = tk.Button(efectos_frame, text=efecto, command=lambda e=efecto: aplicar_efecto(e),
                           bg=self.colors['info'], fg="white", font=("Arial", 8), width=11, cursor="hand2")
            btn.grid(row=i//3, column=i%3, padx=4, pady=4)
        
        tk.Button(edit_win, text="💾 Guardar y Cerrar", command=edit_win.destroy,
                 bg=self.colors['success'], fg="white", font=("Arial", 10), cursor="hand2").pack(pady=15)
    
    def quitar_foto(self):
        self.foto_path = None
        self.foto_label.config(image=self.placeholder_img)
        self.foto_info.config(text="Sin foto", fg="gray")
        self.notificacion.mostrar("Foto eliminada", "info", 1000)
    
    # ----------- FUNCIONES CRUD -----------
    def agregar_pago(self):
        dni = self.widgets['entry_dni'].get().strip()
        nombre = self.widgets['entry_nombre'].get().strip()
        rol = self.widgets['combo_rol'].get()
        monto = self.widgets['entry_monto'].get().strip()
        metodo = self.widgets['combo_metodo'].get()
        fecha = self.widgets['calendario'].get_date()
        obs = self.widgets['entry_obs'].get().strip()
        email = self.widgets['entry_email'].get().strip()
        telefono = self.widgets['entry_telefono'].get().strip()
        hora = datetime.now().strftime("%H:%M:%S")
        
        if not all([dni, nombre, rol != "Seleccionar", monto, metodo != "Seleccionar"]):
            messagebox.showerror("Error", "Complete todos los campos obligatorios")
            return
        
        if not validar_monto(monto):
            messagebox.showerror("Error", "Monto inválido")
            return
        
        uid = str(uuid.uuid4())[:8]
        foto_ruta = self.foto_path if self.foto_path else ""
        
        guardar_pago([uid, dni, nombre, rol, f"{float(monto):.2f}", metodo, fecha, hora, obs, foto_ruta, email, telefono])
        
        self.cargar_tabla()
        self.limpiar_formulario()
        
        self.notificacion.mostrar(f"✅ Pago registrado: {nombre} - S/ {monto}", "success", 2000)
        self.hacer_backup_auto()
        self.actualizar_kpis()
    
    def eliminar_pago(self):
        seleccion = self.tabla.selection()
        if not seleccion:
            messagebox.showwarning("Atención", "Seleccione un pago")
            return
        
        valores = self.tabla.item(seleccion[0], "values")
        
        if messagebox.askyesno("Confirmar", f"¿Eliminar pago de {valores[2]} (S/ {valores[4]})?"):
            pagos = leer_pagos()
            pagos = [p for p in pagos if p[0] != valores[0]]
            sobrescribir_pagos(pagos)
            self.cargar_tabla()
            self.notificacion.mostrar(f"🗑️ Pago de {valores[2]} eliminado", "warning", 1500)
            self.hacer_backup_auto()
    
    def editar_pago(self):
        seleccion = self.tabla.selection()
        if not seleccion:
            messagebox.showwarning("Atención", "Seleccione un pago")
            return
        
        valores = self.tabla.item(seleccion[0], "values")
        
        self.widgets['entry_dni'].delete(0, tk.END)
        self.widgets['entry_dni'].insert(0, valores[1])
        self.widgets['entry_nombre'].delete(0, tk.END)
        self.widgets['entry_nombre'].insert(0, valores[2])
        self.widgets['combo_rol'].set(valores[3])
        self.widgets['entry_monto'].delete(0, tk.END)
        self.widgets['entry_monto'].insert(0, valores[4])
        self.widgets['combo_metodo'].set(valores[5])
        self.widgets['calendario'].selection_set(valores[6])
        
        obs_completa = valores[8] if len(valores) > 8 else ""
        self.widgets['entry_obs'].delete(0, tk.END)
        self.widgets['entry_obs'].insert(0, obs_completa)
        
        # Buscar email y teléfono en los datos completos
        pagos_completos = leer_pagos()
        for p in pagos_completos:
            if p[0] == valores[0]:
                if len(p) > 10:
                    self.widgets['entry_email'].delete(0, tk.END)
                    self.widgets['entry_email'].insert(0, p[10])
                    self.widgets['entry_telefono'].delete(0, tk.END)
                    self.widgets['entry_telefono'].insert(0, p[11] if len(p) > 11 else "")
                break
        
        # Cargar foto
        for p in pagos_completos:
            if p[0] == valores[0] and len(p) > 9 and p[9] and os.path.exists(p[9]):
                self.foto_path = p[9]
                try:
                    img = Image.open(p[9])
                    img = img.resize((250, 250), Image.Resampling.LANCZOS)
                    self.foto_img = ImageTk.PhotoImage(img)
                    self.foto_label.config(image=self.foto_img)
                    self.foto_label.image = self.foto_img
                    self.foto_info.config(text="Foto existente", fg="green")
                except:
                    pass
                break
        
        if messagebox.askyesno("Editar", "¿Actualizar este pago?"):
            self.eliminar_pago()
            self.agregar_pago()
    
    def limpiar_formulario(self):
        self.widgets['entry_dni'].delete(0, tk.END)
        self.widgets['entry_nombre'].delete(0, tk.END)
        self.widgets['combo_rol'].set("Seleccionar")
        self.widgets['entry_monto'].delete(0, tk.END)
        self.widgets['combo_metodo'].set("Seleccionar")
        self.widgets['entry_obs'].delete(0, tk.END)
        self.widgets['entry_email'].delete(0, tk.END)
        self.widgets['entry_telefono'].delete(0, tk.END)
        self.quitar_foto()
        self.widgets['calendario'].selection_set(datetime.now().strftime("%Y-%m-%d"))
        self.notificacion.mostrar("Formulario limpiado", "info", 1000)
    
    def guardar_borrador(self):
        borrador = {
            "dni": self.widgets['entry_dni'].get(),
            "nombre": self.widgets['entry_nombre'].get(),
            "rol": self.widgets['combo_rol'].get(),
            "monto": self.widgets['entry_monto'].get(),
            "metodo": self.widgets['combo_metodo'].get(),
            "obs": self.widgets['entry_obs'].get(),
            "email": self.widgets['entry_email'].get(),
            "telefono": self.widgets['entry_telefono'].get()
        }
        
        with open("borrador.json", "w", encoding="utf-8") as f:
            json.dump(borrador, f, indent=2)
        
        self.notificacion.mostrar("💾 Borrador guardado", "info", 1500)
    
    def agregar_carrito(self):
        nombre = self.widgets['entry_nombre'].get().strip()
        monto = self.widgets['entry_monto'].get().strip()
        
        if not nombre or not monto:
            messagebox.showwarning("Atención", "Complete nombre y monto")
            return
        
        self.carrito_compras.append({"nombre": nombre, "monto": monto, "fecha": datetime.now().strftime("%Y-%m-%d %H:%M")})
        self.notificacion.mostrar(f"🛒 {nombre} agregado al carrito", "success", 1000)
    
    def mostrar_carrito(self):
        if not self.carrito_compras:
            messagebox.showinfo("Carrito", "El carrito está vacío")
            return
        
        carrito_win = tk.Toplevel(self.root)
        carrito_win.title("🛒 Carrito de Compras")
        carrito_win.geometry("450x350")
        carrito_win.configure(bg="white")
        
        tk.Label(carrito_win, text="CARRITO DE COMPRAS", font=("Arial Black", 12), 
                bg="white", fg=self.colors['primary']).pack(pady=10)
        
        text_area = tk.Text(carrito_win, width=55, height=12, font=("Courier", 9))
        text_area.pack(pady=10, padx=20)
        
        total = 0
        for i, item in enumerate(self.carrito_compras, 1):
            text_area.insert(tk.END, f"{i}. {item['nombre']} - S/ {item['monto']} ({item['fecha']})\n")
            total += float(item['monto'])
        
        text_area.insert(tk.END, f"\n{'='*50}\nTOTAL: S/ {total:.2f}")
        text_area.config(state="disabled")
        
        def vaciar_carrito():
            self.carrito_compras = []
            carrito_win.destroy()
            self.notificacion.mostrar("Carrito vaciado", "info", 1000)
        
        tk.Button(carrito_win, text="Vaciar Carrito", command=vaciar_carrito,
                 bg=self.colors['danger'], fg="white", font=("Arial", 9), cursor="hand2").pack(pady=10)
    
    def cargar_tabla(self):
        for item in self.tabla.get_children():
            self.tabla.delete(item)
        
        pagos = leer_pagos()
        for pago in pagos:
            self.tabla.insert("", "end", values=pago[:9])
        
        self.actualizar_kpis()
        self.status_bar.config(text=f"✅ Total registros: {len(pagos)} | Última actualización: {datetime.now().strftime('%H:%M:%S')}")
    
    # ----------- FUNCIONES DE ACTUALIZACIÓN -----------
    def actualizar_reloj(self):
        ahora = datetime.now()
        self.reloj_label.config(text=ahora.strftime("%H:%M:%S"))
        self.fecha_label.config(text=ahora.strftime("%A, %d de %B de %Y"))
        self.root.after(1000, self.actualizar_reloj)
    
    def actualizar_kpis(self):
        pagos = leer_pagos()
        if not pagos:
            return
        
        total_monto = sum(float(p[4]) for p in pagos)
        total_pagos = len(pagos)
        promedio = total_monto / total_pagos if total_pagos > 0 else 0
        
        hoy = datetime.now().strftime("%Y-%m-%d")
        pagos_hoy = sum(1 for p in pagos if p[6] == hoy)
        
        # Empleados únicos
        empleados = len(set(p[2] for p in pagos))
        
        # Métodos usados
        metodos = len(set(p[5] for p in pagos))
        
        self.kpi_labels["total_pagos"].config(text=str(total_pagos))
        self.kpi_labels["total_monto"].config(text=f"S/ {total_monto:,.2f}")
        self.kpi_labels["promedio"].config(text=f"S/ {promedio:.2f}")
        self.kpi_labels["pagos_hoy"].config(text=str(pagos_hoy))
        self.kpi_labels["empleados"].config(text=str(empleados))
        self.kpi_labels["metodos"].config(text=str(metodos))
        
        # Actualizar preview
        if pagos:
            ultimo = pagos[-1]
            self.preview_label.config(text=f"📌 {ultimo[2]} - S/ {ultimo[4]} - {ultimo[6]}")
    
    def sort_column(self, col):
        items = [(self.tabla.set(item, col), item) for item in self.tabla.get_children('')]
        items.sort()
        for index, (val, item) in enumerate(items):
            self.tabla.move(item, '', index)
    
    # ----------- FUNCIONES AVANZADAS -----------
    def mostrar_estadisticas(self):
        if not MATPLOTLIB_AVAILABLE:
            messagebox.showwarning("Atención", "Matplotlib no está instalado. No se pueden mostrar gráficos.")
            return
        
        pagos = leer_pagos()
        if not pagos:
            messagebox.showwarning("Atención", "No hay datos")
            return
        
        stats_win = tk.Toplevel(self.root)
        stats_win.title("📊 Estadísticas")
        stats_win.geometry("800x600")
        stats_win.configure(bg="white")
        
        tk.Label(stats_win, text="ESTADÍSTICAS", font=("Arial Black", 14), 
                bg="white", fg=self.colors['primary']).pack(pady=15)
        
        # Crear gráficos
        fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10, 5))
        
        roles = Counter(p[3] for p in pagos)
        roles_data = list(roles.keys())
        roles_values = list(roles.values())
        ax1.pie(roles_values, labels=roles_data, autopct='%1.1f%%', startangle=90)
        ax1.set_title('Pagos por Rol', fontsize=10, fontweight='bold')
        
        metodos = Counter(p[5] for p in pagos)
        metodos_data = list(metodos.keys())
        metodos_values = list(metodos.values())
        ax2.bar(metodos_data, metodos_values, color='#2E7D32', alpha=0.7)
        ax2.set_title('Pagos por Método', fontsize=10, fontweight='bold')
        ax2.set_xlabel('Método')
        ax2.set_ylabel('Cantidad')
        plt.setp(ax2.xaxis.get_majorticklabels(), rotation=45)
        
        plt.tight_layout()
        canvas = FigureCanvasTkAgg(fig, stats_win)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True, padx=20, pady=20)
        
        # Mostrar resumen
        total_monto = sum(float(p[4]) for p in pagos)
        resumen = f"Total Pagos: {len(pagos)}\nMonto Total: S/ {total_monto:,.2f}\nPromedio: S/ {total_monto/len(pagos):.2f}"
        tk.Label(stats_win, text=resumen, font=("Arial", 10), bg="white", justify="left").pack(pady=10)
    
    def mostrar_dashboard(self):
        if not MATPLOTLIB_AVAILABLE:
            messagebox.showwarning("Atención", "Matplotlib no está instalado.")
            return
        
        pagos = leer_pagos()
        if not pagos:
            messagebox.showwarning("Atención", "No hay datos")
            return
        
        dashboard = tk.Toplevel(self.root)
        dashboard.title("📊 Dashboard Ejecutivo")
        dashboard.geometry("900x600")
        dashboard.configure(bg="white")
        
        tk.Label(dashboard, text="DASHBOARD EJECUTIVO", font=("Arial Black", 14), 
                bg="white", fg=self.colors['primary']).pack(pady=15)
        
        # Métricas
        metrics_frame = tk.Frame(dashboard, bg="white")
        metrics_frame.pack(pady=10)
        
        total_pagos = len(pagos)
        total_monto = sum(float(p[4]) for p in pagos)
        promedio = total_monto / total_pagos if total_pagos > 0 else 0
        
        metricas = [
            ("Total Pagos", total_pagos, "#2E7D32"),
            ("Monto Total", f"S/ {total_monto:,.0f}", "#E98F1F"),
            ("Promedio", f"S/ {promedio:.0f}", "#1565C0"),
        ]
        
        for i, (titulo, valor, color) in enumerate(metricas):
            frame = tk.Frame(metrics_frame, bg=color, relief="raised", bd=2, width=200, height=80)
            frame.grid(row=0, column=i, padx=10, pady=10)
            frame.pack_propagate(False)
            tk.Label(frame, text=titulo, font=("Arial", 9), bg=color, fg="white").pack(pady=(10,0))
            tk.Label(frame, text=str(valor), font=("Arial", 16, "bold"), bg=color, fg="white").pack(pady=(5,10))
        
        # Gráfico de evolución mensual
        fig, ax = plt.subplots(figsize=(10, 4))
        
        meses = {}
        for p in pagos:
            mes = p[6][:7]
            meses[mes] = meses.get(mes, 0) + float(p[4])
        
        if meses:
            meses_ordenados = sorted(meses.keys())
            montos = [meses[m] for m in meses_ordenados]
            ax.plot(meses_ordenados, montos, marker='o', linewidth=2, markersize=6, color='#2E7D32')
            ax.fill_between(meses_ordenados, montos, alpha=0.3, color='#2E7D32')
            ax.set_title('Evolución Mensual', fontsize=10, fontweight='bold')
            ax.set_xlabel('Mes')
            ax.set_ylabel('Monto (S/)')
            plt.setp(ax.xaxis.get_majorticklabels(), rotation=45)
        
        plt.tight_layout()
        canvas = FigureCanvasTkAgg(fig, dashboard)
        canvas.draw()
        canvas.get_tk_widget().pack(pady=20, padx=20)
    
    def busqueda_avanzada(self):
        busqueda_win = tk.Toplevel(self.root)
        busqueda_win.title("🔍 Búsqueda Avanzada")
        busqueda_win.geometry("500x500")
        busqueda_win.configure(bg="white")
        
        tk.Label(busqueda_win, text="BÚSQUEDA AVANZADA", font=("Arial Black", 12), 
                bg="white", fg=self.colors['primary']).pack(pady=10)
        
        frame = tk.Frame(busqueda_win, bg="white")
        frame.pack(pady=10, padx=20)
        
        # Campos de búsqueda
        tk.Label(frame, text="Nombre:", bg="white", font=("Arial", 9, "bold")).grid(row=0, column=0, pady=5, sticky="w")
        nombre_entry = tk.Entry(frame, width=30, font=("Arial", 9))
        nombre_entry.grid(row=0, column=1, pady=5, padx=5)
        
        tk.Label(frame, text="DNI:", bg="white", font=("Arial", 9, "bold")).grid(row=1, column=0, pady=5, sticky="w")
        dni_entry = tk.Entry(frame, width=30, font=("Arial", 9))
        dni_entry.grid(row=1, column=1, pady=5, padx=5)
        
        tk.Label(frame, text="Rol:", bg="white", font=("Arial", 9, "bold")).grid(row=2, column=0, pady=5, sticky="w")
        rol_combo = ttk.Combobox(frame, values=["Todos"] + ROLES, state="readonly", width=27)
        rol_combo.set("Todos")
        rol_combo.grid(row=2, column=1, pady=5, padx=5)
        
        tk.Label(frame, text="Método:", bg="white", font=("Arial", 9, "bold")).grid(row=3, column=0, pady=5, sticky="w")
        metodo_combo = ttk.Combobox(frame, values=["Todos"] + METODOS, state="readonly", width=27)
        metodo_combo.set("Todos")
        metodo_combo.grid(row=3, column=1, pady=5, padx=5)
        
        tk.Label(frame, text="Desde:", bg="white", font=("Arial", 9, "bold")).grid(row=4, column=0, pady=5, sticky="w")
        desde_cal = Calendar(frame, selectmode="day", date_pattern="yyyy-mm-dd", width=25)
        desde_cal.selection_set((datetime.now() - timedelta(days=30)).strftime("%Y-%m-%d"))
        desde_cal.grid(row=4, column=1, pady=5, padx=5)
        
        tk.Label(frame, text="Hasta:", bg="white", font=("Arial", 9, "bold")).grid(row=5, column=0, pady=5, sticky="w")
        hasta_cal = Calendar(frame, selectmode="day", date_pattern="yyyy-mm-dd", width=25)
        hasta_cal.selection_set(datetime.now().strftime("%Y-%m-%d"))
        hasta_cal.grid(row=5, column=1, pady=5, padx=5)
        
        def realizar_busqueda():
            pagos = leer_pagos()
            resultados = pagos
            
            if nombre_entry.get():
                nombre = nombre_entry.get().lower()
                resultados = [p for p in resultados if nombre in p[2].lower()]
            if dni_entry.get():
                dni = dni_entry.get()
                resultados = [p for p in resultados if dni in p[1]]
            if rol_combo.get() != "Todos":
                rol = rol_combo.get()
                resultados = [p for p in resultados if p[3] == rol]
            if metodo_combo.get() != "Todos":
                metodo = metodo_combo.get()
                resultados = [p for p in resultados if p[5] == metodo]
            
            desde = desde_cal.get_date()
            hasta = hasta_cal.get_date()
            resultados = [p for p in resultados if desde <= p[6] <= hasta]
            
            for item in self.tabla.get_children():
                self.tabla.delete(item)
            
            if resultados:
                for p in resultados:
                    self.tabla.insert("", "end", values=p[:9])
                messagebox.showinfo("Búsqueda", f"✅ {len(resultados)} resultados encontrados")
            else:
                messagebox.showinfo("Búsqueda", "❌ No se encontraron resultados")
            
            busqueda_win.destroy()
        
        tk.Button(frame, text="🔍 BUSCAR", command=realizar_busqueda,
                 bg=self.colors['success'], fg="white", font=("Arial", 10, "bold"), cursor="hand2")\
                 .grid(row=6, column=0, columnspan=2, pady=15)
    
    def reporte_fechas(self):
        reporte_win = tk.Toplevel(self.root)
        reporte_win.title("📅 Reporte por Fechas")
        reporte_win.geometry("400x400")
        reporte_win.configure(bg="white")
        
        tk.Label(reporte_win, text="REPORTE POR PERIODO", font=("Arial Black", 12), 
                bg="white", fg=self.colors['primary']).pack(pady=10)
        
        frame = tk.Frame(reporte_win, bg="white")
        frame.pack(pady=15)
        
        tk.Label(frame, text="Fecha Inicio:", bg="white", font=("Arial", 9, "bold")).grid(row=0, column=0, pady=5)
        inicio_cal = Calendar(frame, selectmode="day", date_pattern="yyyy-mm-dd", width=22)
        inicio_cal.grid(row=0, column=1, pady=5)
        inicio_cal.selection_set((datetime.now() - timedelta(days=30)).strftime("%Y-%m-%d"))
        
        tk.Label(frame, text="Fecha Fin:", bg="white", font=("Arial", 9, "bold")).grid(row=1, column=0, pady=5)
        fin_cal = Calendar(frame, selectmode="day", date_pattern="yyyy-mm-dd", width=22)
        fin_cal.grid(row=1, column=1, pady=5)
        fin_cal.selection_set(datetime.now().strftime("%Y-%m-%d"))
        
        def generar_reporte():
            inicio = inicio_cal.get_date()
            fin = fin_cal.get_date()
            
            pagos = leer_pagos()
            pagos_filtrados = [p for p in pagos if inicio <= p[6] <= fin]
            
            if not pagos_filtrados:
                messagebox.showwarning("Atención", "No hay pagos en el período")
                return
            
            total = sum(float(p[4]) for p in pagos_filtrados)
            
            resumen = f"""
            📅 PERÍODO: {inicio} al {fin}
            {'='*35}
            📊 TOTAL PAGOS: {len(pagos_filtrados)}
            💰 MONTO TOTAL: S/ {total:,.2f}
            📈 PROMEDIO: S/ {total/len(pagos_filtrados):.2f}
            """
            messagebox.showinfo("Resumen", resumen)
            reporte_win.destroy()
        
        tk.Button(frame, text="📊 GENERAR", command=generar_reporte,
                 bg=self.colors['info'], fg="white", font=("Arial", 10, "bold"), cursor="hand2")\
                 .grid(row=2, column=0, columnspan=2, pady=15)
    
    def comparativa_mensual(self):
        if not MATPLOTLIB_AVAILABLE:
            messagebox.showwarning("Atención", "Matplotlib no está instalado.")
            return
        
        pagos = leer_pagos()
        if not pagos:
            messagebox.showwarning("Atención", "No hay datos")
            return
        
        comp_win = tk.Toplevel(self.root)
        comp_win.title("Comparativa Mensual")
        comp_win.geometry("800x500")
        comp_win.configure(bg="white")
        
        tk.Label(comp_win, text="COMPARATIVA MENSUAL", font=("Arial Black", 12), 
                bg="white", fg=self.colors['primary']).pack(pady=10)
        
        meses = {}
        for p in pagos:
            mes = p[6][:7]
            if mes not in meses:
                meses[mes] = 0
            meses[mes] += float(p[4])
        
        fig, ax = plt.subplots(figsize=(10, 5))
        meses_ordenados = sorted(meses.keys())
        montos = [meses[m] for m in meses_ordenados]
        ax.bar(meses_ordenados, montos, color='#2E7D32', alpha=0.7)
        ax.set_title('Montos por Mes', fontsize=12, fontweight='bold')
        ax.set_xlabel('Mes')
        ax.set_ylabel('Monto Total (S/)')
        plt.setp(ax.xaxis.get_majorticklabels(), rotation=45)
        
        plt.tight_layout()
        canvas = FigureCanvasTkAgg(fig, comp_win)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True, padx=20, pady=20)
    
    def imprimir_recibo(self):
        seleccion = self.tabla.selection()
        if not seleccion:
            messagebox.showwarning("Atención", "Seleccione un pago")
            return
        
        valores = self.tabla.item(seleccion[0], "values")
        
        recibo = tk.Toplevel(self.root)
        recibo.title("Recibo de Pago")
        recibo.geometry("400x550")
        recibo.configure(bg="white")
        
        recibo.update_idletasks()
        x = (recibo.winfo_screenwidth() // 2) - (400 // 2)
        y = (recibo.winfo_screenheight() // 2) - (550 // 2)
        recibo.geometry(f'400x550+{x}+{y}')
        
        tk.Label(recibo, text="MOTO REPUESTOS CHAHUA", font=("Arial Black", 12), 
                bg="white", fg=self.colors['primary']).pack(pady=15)
        tk.Label(recibo, text="RECIBO DE PAGO", font=("Arial", 10, "bold"), bg="white").pack()
        
        tk.Frame(recibo, height=2, bg=self.colors['primary']).pack(fill="x", padx=30, pady=10)
        
        datos = [
            ("📅 Fecha:", valores[6]), ("⏰ Hora:", valores[7]), ("🆔 DNI:", valores[1]),
            ("👤 Nombre:", valores[2]), ("💼 Rol:", valores[3]), ("💰 Monto:", f"S/ {valores[4]}"),
            ("💳 Método:", valores[5])
        ]
        
        for label, value in datos:
            frame = tk.Frame(recibo, bg="white")
            frame.pack(fill="x", padx=30, pady=3)
            tk.Label(frame, text=label, width=10, anchor="w", bg="white", 
                    font=("Arial", 9, "bold")).pack(side="left")
            tk.Label(frame, text=value, anchor="w", bg="white", 
                    font=("Arial", 9)).pack(side="left", padx=5)
        
        tk.Frame(recibo, height=2, bg=self.colors['primary']).pack(fill="x", padx=30, pady=15)
        tk.Label(recibo, text="¡Gracias por su preferencia!", font=("Arial", 8, "italic"), 
                bg="white", fg="gray").pack()
        tk.Label(recibo, text=f"ID: {valores[0]}", font=("Arial", 7), 
                bg="white", fg="gray").pack(pady=5)
        
        tk.Button(recibo, text="Cerrar", command=recibo.destroy,
                 bg=self.colors['gray'], fg="white", font=("Arial", 9), cursor="hand2").pack(pady=15)
    
    def panel_control(self):
        panel = tk.Toplevel(self.root)
        panel.title("Panel de Control")
        panel.geometry("700x600")
        panel.configure(bg="white")
        
        tk.Label(panel, text="PANEL DE CONTROL", font=("Arial Black", 14), 
                bg="white", fg=self.colors['primary']).pack(pady=15)
        
        frame = tk.Frame(panel, bg="white")
        frame.pack(pady=15)
        
        botones = [
            ("📊 Estadísticas", self.mostrar_estadisticas),
            ("🔍 Búsqueda", self.busqueda_avanzada),
            ("📅 Reporte", self.reporte_fechas),
            ("💾 Backup", self.hacer_backup),
            ("🔄 Restaurar", self.restaurar_backup),
            ("📦 Carrito", self.mostrar_carrito),
            ("🎨 Tema", lambda: self.cambiar_tema_dialog(panel))
        ]
        
        for i, (text, cmd) in enumerate(botones):
            btn = tk.Button(frame, text=text, command=cmd, bg=self.colors['info'], fg="white",
                          font=("Arial", 9), width=18, height=2, cursor="hand2", relief="flat")
            btn.grid(row=i//3, column=i%3, padx=8, pady=6)
    
    def cambiar_tema_dialog(self, parent):
        tema_win = tk.Toplevel(parent)
        tema_win.title("Temas")
        tema_win.geometry("300x350")
        tema_win.configure(bg="white")
        
        tk.Label(tema_win, text="SELECCIONAR TEMA", font=("Arial Black", 11), 
                bg="white", fg=self.colors['primary']).pack(pady=10)
        
        for tema in TEMAS.keys():
            btn = tk.Button(tema_win, text=tema, command=lambda t=tema: self.cambiar_tema(t),
                           bg=self.colors['info'], fg="white", width=18, pady=6, cursor="hand2")
            btn.pack(pady=4)
    
    def exportar_excel(self):
        if not OPENPYXL_AVAILABLE:
            messagebox.showwarning("Atención", "OpenPyXL no está instalado. No se puede exportar a Excel.")
            return
        
        pagos = leer_pagos()
        if not pagos:
            messagebox.showwarning("Atención", "No hay datos")
            return
        
        archivo = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not archivo:
            return
        
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Pagos"
            
            header_font = Font(bold=True, color="FFFFFF")
            header_fill = PatternFill(start_color="2E7D32", end_color="2E7D32", fill_type="solid")
            
            headers = ["ID", "DNI", "Nombre", "Rol", "Monto", "Método", "Fecha", "Hora", "Observaciones"]
            ws.append(headers)
            
            for col in range(1, len(headers) + 1):
                cell = ws.cell(row=1, column=col)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center")
            
            for pago in pagos:
                ws.append(pago[:9])
            
            wb.save(archivo)
            messagebox.showinfo("Éxito", f"Exportado a {archivo}")
            self.notificacion.mostrar("Exportación Excel completada", "success")
        except Exception as e:
            messagebox.showerror("Error", str(e))
    
    def exportar_pdf(self):
        if not REPORTLAB_AVAILABLE:
            messagebox.showwarning("Atención", "ReportLab no está instalado. No se puede exportar a PDF.")
            return
        
        pagos = leer_pagos()
        if not pagos:
            messagebox.showwarning("Atención", "No hay datos")
            return
        
        archivo = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF", "*.pdf")])
        if not archivo:
            return
        
        try:
            doc = SimpleDocTemplate(archivo, pagesize=landscape(A4))
            styles = getSampleStyleSheet()
            
            story = [
                Paragraph("💰 MOTO REPUESTOS CHAHUA", styles["Title"]),
                Spacer(1, 12),
                Paragraph("Reporte de Pagos", styles["Heading2"]),
                Spacer(1, 12),
                Paragraph(f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}", styles["Normal"]),
                Spacer(1, 20)
            ]
            
            data = [["ID", "DNI", "Nombre", "Rol", "Monto", "Método", "Fecha", "Hora"]]
            for pago in pagos:
                data.append(pago[:8])
            
            table = Table(data, repeatRows=1)
            table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#2E7D32")),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, 0), 8),
                ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
                ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
            ]))
            
            story.append(table)
            doc.build(story)
            messagebox.showinfo("Éxito", "PDF exportado")
            self.notificacion.mostrar("Exportación PDF completada", "success")
        except Exception as e:
            messagebox.showerror("Error", str(e))
    
    def hacer_backup(self):
        if hacer_backup():
            self.notificacion.mostrar("💾 Backup creado", "success", 1500)
        else:
            self.notificacion.mostrar("❌ Error al crear backup", "error", 1500)
    
    def hacer_backup_auto(self):
        if self.auto_backup:
            hacer_backup()
    
    def programar_backup(self):
        def backup_thread():
            while True:
                time.sleep(1800)  # 30 minutos
                if self.auto_backup:
                    hacer_backup()
        threading.Thread(target=backup_thread, daemon=True).start()
    
    def restaurar_backup(self):
        if restaurar_backup():
            self.cargar_tabla()
            self.notificacion.mostrar("🔄 Backup restaurado", "success")
        else:
            self.notificacion.mostrar("❌ Error al restaurar backup", "error", 1500)
    
    def limpiar_todo(self):
        if messagebox.askyesno("⚠️ Advertencia", "¿Eliminar TODOS los registros?\n¡Esta acción no se puede deshacer!"):
            sobrescribir_pagos([])
            self.cargar_tabla()
            self.notificacion.mostrar("🗑️ Todos los registros eliminados", "warning")
            hacer_backup()
    
    def configuracion(self):
        config_win = tk.Toplevel(self.root)
        config_win.title("⚙️ Configuración")
        config_win.geometry("450x350")
        config_win.configure(bg="white")
        
        tk.Label(config_win, text="CONFIGURACIÓN", font=("Arial Black", 12), 
                bg="white", fg=self.colors['primary']).pack(pady=15)
        
        frame = tk.Frame(config_win, bg="white")
        frame.pack(pady=15, padx=30)
        
        self.auto_backup_var = tk.BooleanVar(value=self.auto_backup)
        tk.Checkbutton(frame, text="Backup Automático", variable=self.auto_backup_var,
                      bg="white", font=("Arial", 10)).grid(row=0, column=0, pady=8, sticky="w")
        
        def guardar():
            self.auto_backup = self.auto_backup_var.get()
            self.config['auto_backup'] = self.auto_backup
            guardar_configuracion(self.config)
            messagebox.showinfo("Configuración", "Guardada")
            config_win.destroy()
        
        tk.Button(frame, text="💾 GUARDAR", command=guardar,
                 bg=self.colors['success'], fg="white", font=("Arial", 10), cursor="hand2")\
                 .grid(row=1, column=0, columnspan=2, pady=15)
    
    def mostrar_manual(self):
        manual = tk.Toplevel(self.root)
        manual.title("📖 Manual")
        manual.geometry="600x500"
        manual.configure(bg="white")
        
        text_widget = tk.Text(manual, wrap="word", font=("Arial", 9))
        text_widget.pack(fill="both", expand=True, padx=10, pady=10)
        
        manual_text = """
        📘 MANUAL - SISTEMA PREMIUM DE PAGOS
        
        FUNCIONALIDADES:
        
        1. REGISTRO DE PAGOS
           - Complete el formulario con los datos
           - Carga de foto del empleado
           - Campos: DNI, Nombre, Rol, Monto, etc.
        
        2. BÚSQUEDA Y REPORTES
           - Búsqueda avanzada por múltiples filtros
           - Reportes por fechas
           - Exportación a Excel/PDF
        
        3. HERRAMIENTAS
           - Carrito de compras
           - Backup automático
           - Múltiples temas visuales
        
        🔑 CONTRASEÑA: admin123
        
        💡 CONSEJOS:
        - Use la búsqueda avanzada para filtrar
        - Active backup automático para seguridad
        - Personalice el tema según preferencia
        """
        
        text_widget.insert("1.0", manual_text)
        text_widget.config(state="disabled")
    
    def mostrar_tutorial(self):
        tutorial = tk.Toplevel(self.root)
        tutorial.title("🎥 Tutorial")
        tutorial.geometry("450x450")
        tutorial.configure(bg="white")
        
        tk.Label(tutorial, text="TUTORIAL RÁPIDO", font=("Arial Black", 12), 
                bg="white", fg=self.colors['primary']).pack(pady=15)
        
        pasos = [
            "1️⃣ Complete el formulario con los datos",
            "2️⃣ Opcional: Cargue foto del empleado",
            "3️⃣ Presione 'Agregar' para guardar",
            "4️⃣ Use búsqueda avanzada para filtrar",
            "5️⃣ Genere reportes desde Herramientas",
            "6️⃣ Cambie el tema desde Ver > Temas",
            "7️⃣ Exporte datos a Excel o PDF"
        ]
        
        for paso in pasos:
            tk.Label(tutorial, text=paso, font=("Arial", 10), bg="white", 
                    anchor="w", justify="left").pack(pady=6, padx=25)
        
        tk.Button(tutorial, text="Entendido", command=tutorial.destroy,
                 bg=self.colors['success'], fg="white", font=("Arial", 9), cursor="hand2").pack(pady=15)
    
    def acerca_de(self):
        messagebox.showinfo("Acerca de", 
                           "💰 SISTEMA PREMIUM DE PAGOS\n"
                           "MOTO REPUESTOS CHAHUA\n\n"
                           "Versión: 5.0\n"
                           "© 2024\n\n"
                           "✨ CARACTERÍSTICAS:\n"
                           "• 6 Temas visuales\n"
                           "• Backup automático\n"
                           "• Editor de fotos\n"
                           "• Carrito de compras\n\n"
                           "📞 Soporte: sistemas@chahua.com")

def login():
    def verificar():
        if entry.get() == "admin123":
            ventana.destroy()
            root = tk.Tk()
            app = RegistroPagos(root)
            root.mainloop()
        else:
            messagebox.showerror("Error", "Contraseña incorrecta")
            entry.delete(0, tk.END)
    
    ventana = tk.Tk()
    ventana.title("🔐 Acceso Premium")
    ventana.geometry("450x350")
    ventana.configure(bg="#f0f0f0")
    ventana.resizable(False, False)
    
    ventana.update_idletasks()
    x = (ventana.winfo_screenwidth() // 2) - (450 // 2)
    y = (ventana.winfo_screenheight() // 2) - (350 // 2)
    ventana.geometry(f'450x350+{x}+{y}')
    
    frame = tk.Frame(ventana, bg="white", padx=30, pady=30)
    frame.pack(expand=True, fill="both")
    
    tk.Label(frame, text="🏍️ MOTO REPUESTOS CHAHUA", font=("Arial Black", 14), 
            bg="white", fg="#2E7D32").pack(pady=(0, 8))
    tk.Label(frame, text="SISTEMA PREMIUM DE PAGOS", font=("Arial", 10, "bold"), 
            bg="white", fg="#E98F1F").pack(pady=(0, 20))
    
    tk.Label(frame, text="🔑 Ingrese la contraseña de acceso:", 
            font=("Arial", 10), bg="white").pack(pady=(0, 8))
    
    entry = tk.Entry(frame, show="*", font=("Arial", 11), justify="center", width=22,
                    relief="solid", bd=2)
    entry.pack(pady=8)
    entry.bind("<Return>", lambda e: verificar())
    
    tk.Button(frame, text="INGRESAR", command=verificar, bg="#2E7D32", fg="white",
             font=("Arial", 10, "bold"), width=12, cursor="hand2", relief="flat",
             pady=4).pack(pady=12)
    
    ventana.mainloop()

if __name__ == "__main__":
    # Crear archivo CSV si no existe
    if not os.path.isfile(ARCHIVO):
        with open(ARCHIVO, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(["ID", "DNI", "Nombre", "Rol", "Monto", "Método", "Fecha", "Hora", "Observaciones", "Foto", "Email", "Telefono"])
    
    login()