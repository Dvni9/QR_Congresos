"""Gestión de invitaciones y control de accesos mediante códigos QR."""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import smtplib
import qrcode
import cv2
import csv 
import os
import io 
import hashlib 
import time
from email.mime.multipart import MIMEMultipart 
from email.mime.text import MIMEText
from email.mime.image import MIMEImage 
from email.utils import formatdate, make_msgid
import openpyxl
import numpy as np
from PIL import Image, ImageTk
import threading
import json
import sys
import ctypes
from ctypes import wintypes
import unicodedata

CF_HTML = None
if os.name == 'nt':
    try:
        user32 = ctypes.windll.user32
        kernel32 = ctypes.windll.kernel32

        user32.RegisterClipboardFormatW.argtypes = [wintypes.LPCWSTR]
        user32.RegisterClipboardFormatW.restype = wintypes.UINT

        user32.OpenClipboard.argtypes = [wintypes.HWND]
        user32.OpenClipboard.restype = wintypes.BOOL

        user32.CloseClipboard.argtypes = []
        user32.CloseClipboard.restype = wintypes.BOOL

        user32.GetClipboardData.argtypes = [wintypes.UINT]
        user32.GetClipboardData.restype = wintypes.HANDLE

        kernel32.GlobalSize.argtypes = [wintypes.HGLOBAL]
        kernel32.GlobalSize.restype = ctypes.c_size_t

        kernel32.GlobalLock.argtypes = [wintypes.HGLOBAL]
        kernel32.GlobalLock.restype = ctypes.c_void_p

        kernel32.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
        kernel32.GlobalUnlock.restype = wintypes.BOOL

        CF_HTML = user32.RegisterClipboardFormatW("HTML Format")
    except Exception:
        CF_HTML = None



if getattr(sys, 'frozen', False):
    SCRIPT_DIR = os.path.dirname(sys.executable)
else:
    SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

ARCHIVO_EMAILS = os.path.join(SCRIPT_DIR, "email.xlsx")
ARCHIVO_RESPUESTAS = os.path.join(SCRIPT_DIR, "response.xlsx")
ARCHIVO_PLANTILLA = os.path.join(SCRIPT_DIR, "plantilla_email.json")

def configurar_tema_moderno(root):
    """
    Aplica una configuración de estilos personalizada sobre la interfaz gráfica.
    
    Establece la paleta de colores corporativa (azul/gris) y configura fuentes,
    bordes y comportamientos dinámicos de hover y selección en los elementos
    de ttk (Frames, Notebook, Treeview, Entries, Buttons y Comboboxes).
    
    Args:
        root (tk.Tk): Ventana raíz de la aplicación sobre la que aplicar el estilo.
    """
    style = ttk.Style()
    style.theme_use('clam')
    
    bg_principal = "#F8FAFC"
    bg_tarjeta = "#FFFFFF"
    brand_color = "#2478BE"
    brand_dark = "#1E6099"
    accent_color = "#06B6D4"
    text_primary = "#1E293B"
    text_muted = "#64748B"
    border_color = "#E2E8F0"
    
    root.configure(bg=bg_principal)
    
    style.configure(".", background=bg_principal, foreground=text_primary, font=("Segoe UI", 10))
    style.configure("TFrame", background=bg_principal)
    
    style.configure("TNotebook", background=bg_principal, borderwidth=0)
    style.configure("TNotebook.Tab", 
                    background="#E2E8F0", 
                    foreground=text_muted, 
                    font=("Segoe UI", 10), 
                    padding=[16, 8], 
                    lightcolor="#E2E8F0", 
                    bordercolor="#E2E8F0")
    
    style.map("TNotebook.Tab",
              background=[("selected", "#FFFFFF"), ("active", "#F1F5F9")],
              foreground=[("selected", brand_color), ("active", text_primary)],
              lightcolor=[("selected", "#FFFFFF")],
              bordercolor=[("selected", "#E2E8F0")])
              
    style.configure("TLabelframe", background=bg_principal, bordercolor=border_color, borderwidth=1, relief="solid")
    style.configure("TLabelframe.Label", font=("Segoe UI", 10, "bold"), foreground=brand_color, background=bg_principal, padding=[8, 0])
    
    style.configure("TLabel", background=bg_principal, foreground=text_primary, font=("Segoe UI", 10))
    style.configure("Title.TLabel", font=("Segoe UI", 16, "bold"), foreground=brand_color, background=bg_principal)
    style.configure("Subtitle.TLabel", font=("Segoe UI", 11, "bold"), foreground=text_primary, background=bg_principal)
    style.configure("Muted.TLabel", font=("Segoe UI", 9, "italic"), foreground=text_muted, background=bg_principal)
    
    style.configure("TButton", 
                    background=brand_color, 
                    foreground="#FFFFFF", 
                    font=("Segoe UI", 10, "bold"), 
                    padding=[14, 8], 
                    borderwidth=0, 
                    relief="flat")
    style.map("TButton",
              background=[("active", brand_dark), ("disabled", "#CBD5E1")],
              foreground=[("disabled", "#94A3B8")])
              
    style.configure("Secondary.TButton", 
                    background="#FFFFFF", 
                    foreground=text_primary, 
                    font=("Segoe UI", 10), 
                    padding=[14, 8], 
                    borderwidth=1, 
                    relief="solid", 
                    bordercolor=border_color)
    style.map("Secondary.TButton",
              background=[("active", "#F1F5F9"), ("disabled", "#F8FAFC")],
              foreground=[("disabled", "#94A3B8")],
              bordercolor=[("active", "#CBD5E1")])
              
    style.configure("TCheckbutton", background=bg_principal, font=("Segoe UI", 10), foreground=text_primary)
    
    style.configure("TEntry", 
                    fieldbackground="#FFFFFF", 
                    background="#FFFFFF",
                    foreground=text_primary, 
                    bordercolor=border_color, 
                    lightcolor=border_color, 
                    darkcolor=border_color,
                    insertcolor=text_primary,
                    padding=6,
                    font=("Segoe UI", 10))
    style.map("TEntry",
              bordercolor=[("focus", brand_color), ("active", border_color)])
              
    style.configure("TCombobox",
                    fieldbackground="#FFFFFF",
                    background="#FFFFFF",
                    foreground=text_primary,
                    bordercolor=border_color,
                    arrowcolor=text_muted,
                    padding=6,
                    font=("Segoe UI", 10))
    style.map("TCombobox",
              bordercolor=[("focus", brand_color)])
    
    style.configure("Treeview", 
                    background="#FFFFFF", 
                    foreground=text_primary, 
                    rowheight=30,
                    fieldbackground="#FFFFFF", 
                    font=("Segoe UI", 10),
                    borderwidth=0)
    
    style.configure("Treeview.Heading", 
                    background="#F1F5F9", 
                    foreground=text_primary, 
                    font=("Segoe UI", 10, "bold"), 
                    padding=[0, 10],
                    borderwidth=1,
                    relief="flat")
                    
    style.map("Treeview", 
              background=[("selected", "#EEF2F6")], 
              foreground=[("selected", brand_color)])


def sanear_email(email_str):
    """
    Sanea una dirección de correo electrónico:
    - Elimina cualquier tipo de espacio en blanco (incluido \xa0).
    - Convierte 'ñ' a 'n' y letras con tildes a sus equivalentes sin tilde.
    - Elimina otros caracteres especiales no permitidos en la parte local (deja solo letras, números, '.', '_', '-', '+').
    - Codifica el dominio a Punycode (IDNA) y limpia caracteres especiales inválidos en el dominio.
    """
    if not email_str:
        return ""
    cleaned = (
        email_str.replace('\xa0', '')
        .replace(' ', '')
        .replace('\t', '')
        .replace('\n', '')
        .replace('\r', '')
        .strip()
    )
    
    if "@" in cleaned:
        local, domain = cleaned.rsplit("@", 1)
        
        # 1. Procesar parte local
        try:
            # Normalizar para separar acentos y eñes (ej: ñ -> n + tilde comb.)
            local_normalized = unicodedata.normalize('NFKD', local)
            local_ascii = local_normalized.encode('ascii', 'ignore').decode('ascii')
            # Filtrar para dejar solo caracteres alfanuméricos y los símbolos estándar de email
            local_saneada = "".join(c for c in local_ascii if c.isalnum() or c in "._-+")
        except Exception:
            local_saneada = local
            
        # 2. Procesar parte de dominio
        try:
            # Limpiar caracteres especiales inválidos en el dominio, manteniendo letras, números, guión, punto y no-ASCII
            domain_clean = "".join(c for c in domain if c.isalnum() or c in ".-" or ord(c) > 127)
            domain_ascii = domain_clean.encode('idna').decode('ascii')
            # Por seguridad extra, filtrar el resultado ASCII del dominio
            domain_saneado = "".join(c for c in domain_ascii if c.isalnum() or c in ".-")
        except Exception:
            domain_saneado = domain
            
        cleaned = f"{local_saneada}@{domain_saneado}"
        
    return cleaned


class VentanaLogin:
    """
    Gestiona la ventana modal de inicio de sesión previa al arranque de la aplicación.
    
    Permite seleccionar usuarios preconfigurados desde el archivo local 'ini.xlsx'
    o introducir de forma manual la dirección de correo y la contraseña SMTP.
    Realiza una autenticación de prueba contra el servidor SMTP antes de permitir
    el acceso a la aplicación principal.
    """

    def __init__(self, root, es_cambio=False):
        """
        Constructor e inicializador de la ventana modal de login.
        
        Establece el diseño visual, lee los usuarios configurados en el archivo 'ini.xlsx',
        centra la ventana en pantalla y define el comportamiento condicional de la interfaz
        (si hay usuarios cargados muestra un menú desplegable; de lo contrario, campos de texto).
        
        Args:
            root (tk.Tk): Ventana raíz de la aplicación que actuará como padre de la modal.
            es_cambio (bool): Indica si la ventana se abre como cambio de cuenta (no destruye el proceso principal al cerrar).
        """
        self.root = root
        self.es_cambio = es_cambio 
        self.servidor = None  
        self.email_usuario = None

        self.ventana = tk.Toplevel(root)
        self.ventana.title("Envío de QR - Congresos")
        self.ventana.configure(bg="#F8FAFC")
        self.ventana.resizable(False, False)
        
        self.ventana.grab_set()  

        icon_path = os.path.join(getattr(sys, '_MEIPASS', SCRIPT_DIR), "logoQr.ico")
        if os.path.exists(icon_path):
            try:
                self.ventana.iconbitmap(icon_path)
            except Exception:
                try:
                    img = Image.open(icon_path)
                    photo = ImageTk.PhotoImage(img)
                    self.ventana.iconphoto(True, photo)
                except Exception:
                    pass

        self.usuarios = {}
        archivo_ini = os.path.join(SCRIPT_DIR, "ini.xlsx")
        if os.path.exists(archivo_ini):
            try:
                wb = openpyxl.load_workbook(archivo_ini)
                sheet = wb.active
                rows = list(sheet.iter_rows(values_only=True))
                if len(rows) > 1:
                    headers = [str(h).strip().lower() if h else "" for h in rows[0]]
                    col_nombre = None
                    col_correo = None
                    col_pass = None
                    col_host = None
                    col_user = None
                    for idx, header in enumerate(headers):
                        if "nombre" in header:
                            col_nombre = idx
                        elif "correo" in header or "email" in header:
                            col_correo = idx
                        elif "contrase" in header or "pass" in header:
                            col_pass = idx
                        elif "servidor" in header or "host" in header or "smtp" in header:
                            col_host = idx
                        elif "usuario" in header or "login" in header or "user" in header:
                            col_user = idx
                    
                    if col_nombre is not None and col_correo is not None and col_pass is not None:
                        for row in rows[1:]:
                            max_col = max(col_nombre, col_correo, col_pass)
                            if col_host is not None:
                                max_col = max(max_col, col_host)
                            if col_user is not None:
                                max_col = max(max_col, col_user)
                            if len(row) > max_col:
                                name = str(row[col_nombre]).strip() if row[col_nombre] is not None else ""
                                email = str(row[col_correo]).strip() if row[col_correo] is not None else ""
                                passwd = str(row[col_pass]).strip() if row[col_pass] is not None else ""
                                host = str(row[col_host]).strip() if col_host is not None and row[col_host] is not None else ""
                                user = str(row[col_user]).strip() if col_user is not None and row[col_user] is not None else ""
                                if name and email and passwd:
                                    self.usuarios[name] = (email, passwd, host, user)
                
                if not self.usuarios:
                    messagebox.showwarning(
                        "Advertencia de Configuración",
                        f"El archivo 'ini.xlsx' fue encontrado en:\n{archivo_ini}\n\nPero no se pudieron cargar usuarios válidos. Verifica las columnas de Nombre, Correo y Contraseña.",
                        parent=self.ventana
                    )
            except Exception as e:
                messagebox.showerror(
                    "Error de Configuración",
                    f"Se encontró el archivo 'ini.xlsx' pero ocurrió un error al intentar abrirlo:\n{e}",
                    parent=self.ventana
                )
        else:
            messagebox.showwarning(
                "Archivo 'ini.xlsx' No Encontrado",
                f"No se encontró el archivo de configuración 'ini.xlsx' en:\n{SCRIPT_DIR}\n\nPor favor, asegúrate de colocar 'ini.xlsx' en la misma carpeta que el ejecutable para poder seleccionar usuarios en la app.",
                parent=self.ventana
            )

        if self.usuarios:
            self.ventana.geometry("400x150")
        else:
            self.ventana.geometry("400x190")

        self.ventana.update_idletasks()
        
        w = 400
        h = 150 if self.usuarios else 190
        x = (self.ventana.winfo_screenwidth() // 2) - (w // 2)
        y = (self.ventana.winfo_screenheight() // 2) - (h // 2)
        self.ventana.geometry(f"+{x}+{y}")

        frame = ttk.Frame(self.ventana, padding=20)
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(1, weight=1)

        if self.usuarios:
            ttk.Label(frame, text="Usuario:").grid(row=0, column=0, sticky="w", pady=8, padx=5)
            valores = ["Seleccionar usuario ->"] + list(self.usuarios.keys())
            self.combo_usuario = ttk.Combobox(frame, values=valores, state="readonly", width=30)
            self.combo_usuario.grid(row=0, column=1, pady=8, padx=5, sticky="ew")
            self.combo_usuario.current(0)  

            self.btn_login = ttk.Button(frame, text="Conectar", command=self.intentar_login)
            self.btn_login.grid(row=1, column=0, columnspan=2, pady=15, sticky="ew")
        else:
            ttk.Label(frame, text="Email:").grid(row=0, column=0, sticky="w", pady=6, padx=5)
            self.entrada_email = ttk.Entry(frame, width=30)
            self.entrada_email.grid(row=0, column=1, pady=6, padx=5, sticky="ew")

            ttk.Label(frame, text="Contraseña:").grid(row=1, column=0, sticky="w", pady=6, padx=5)
            self.entrada_pass = ttk.Entry(frame, width=30, show="*")
            self.entrada_pass.grid(row=1, column=1, pady=6, padx=5, sticky="ew")

            self.btn_login = ttk.Button(frame, text="Conectar", command=self.intentar_login)
            self.btn_login.grid(row=2, column=0, columnspan=2, pady=15, sticky="ew")

        self.ventana.protocol("WM_DELETE_WINDOW", self.al_cerrar)

    def intentar_login(self):
        """
        Valida las credenciales ingresadas realizando una autenticación SMTP de prueba.
        
        Normaliza el texto de los campos limpiando espacios ocultos y caracteres especiales
        (como espacios de no separación \xa0). Determina automáticamente la dirección del
        servidor SMTP a partir del dominio del correo (Outlook/Gmail) o de la configuración
        del ini.xlsx. Si la validación es correcta, guarda las credenciales en memoria y
        cierra la ventana de login.
        
        Raises:
            smtplib.SMTPAuthenticationError: Si las credenciales introducidas son inválidas.
            Exception: Si ocurre un problema de red o conexión al puerto SMTP.
        """
        host_config = ""
        user_login = ""
        if self.usuarios:
            usuario_sel = self.combo_usuario.get()
            if not usuario_sel or usuario_sel == "Seleccionar usuario ->":
                messagebox.showwarning("Aviso", "Selecciona primero un usuario", parent=self.ventana)
                return
            datos_usr = self.usuarios[usuario_sel]
            email = datos_usr[0]
            passwd = datos_usr[1]
            host_config = datos_usr[2] if len(datos_usr) > 2 else ""
            user_login = datos_usr[3] if len(datos_usr) > 3 else ""
        else:
            email = self.entrada_email.get().strip()
            passwd = self.entrada_pass.get().strip()

        if email:
            email = email.replace('\xa0', '').replace(' ', '').strip()
        if user_login:
            user_login = user_login.replace('\xa0', '').replace(' ', '').strip()
        if passwd:
            passwd = passwd.replace('\xa0', ' ').strip()
            passwd_no_spaces = passwd.replace(' ', '')
            if len(passwd_no_spaces) == 16 and passwd_no_spaces.isalpha():
                passwd = passwd_no_spaces

        if not email or not passwd:
            messagebox.showwarning("Aviso", "¡Rellena los campos primero!", parent=self.ventana)
            return

        email_lower = email.lower()
        if host_config:
            smtp_server = host_config
        elif any(dom in email_lower for dom in ["outlook.", "hotmail.", "live.", "office365.", "msn."]):
            smtp_server = "smtp.office365.com"
        else:
            smtp_server = "smtp.gmail.com"

        try:
            servidor = smtplib.SMTP(smtp_server, 587)
            servidor.ehlo()
            servidor.starttls()
            
            login_username = user_login if user_login else email
            servidor.login(login_username, passwd)

            self.email_usuario = email
            self.passwd_usuario = passwd
            self.host_usuario = host_config
            self.user_usuario = user_login
            
            try:
                servidor.quit()
            except Exception:
                pass
                
            self.ventana.destroy()

        except smtplib.SMTPAuthenticationError:
            messagebox.showerror("Error", "Credenciales incorrectas.", parent=self.ventana)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo conectar:\n{e}", parent=self.ventana) 

    def al_cerrar(self):
        """
        Manejador del evento de cierre de la ventana de inicio de sesión.
        
        Si el inicio de sesión se cierra sin éxito durante el arranque inicial de la aplicación,
        se destruye el objeto de ventana raíz para finalizar todo el proceso. Si se invoca
        desde un cambio de cuenta dentro de la aplicación activa, solo destruye la modal.
        """
        if self.es_cambio:
            self.ventana.destroy()
        else:
            self.root.destroy()

class AppCongresos:
    """
    Clase principal que coordina el panel de control y las pestañas de la aplicación.
    
    Orquesta la vista de base de datos activa, el editor de correo individual y masivo,
    el escáner de códigos QR en tiempo real, el registro de entradas manuales, la gestión
    de justificantes y la lista de distribución en copia carbón (CC) de correos.
    """

    def __init__(self, root, email_login=None, passwd_login=None, host_login=None, user_login=None):
        """
        Inicializa los elementos, estados y widgets de la aplicación de gestión de congresos.
        
        Almacena las credenciales SMTP en memoria, define el título de la ventana y el tamaño,
        asocia el protocolo de guardado y salida, y monta de forma secuencial cada una de las
        pestañas de control de la interfaz gráfica.
        
        Args:
            root (tk.Tk): Ventana raíz sobre la que se monta la aplicación.
            email_login (str): Correo del remitente autenticado.
            passwd_login (str): Contraseña SMTP del remitente.
            host_login (str): Host del servidor SMTP (opcional, prioridad sobre autodetección).
            user_login (str): Nombre de usuario SMTP alternativo (opcional).
        """
        self.root = root
        self.email_remitente = email_login
        self.passwd_remitente = passwd_login
        self.host_remitente = host_login
        self.user_remitente = user_login
        self.root.title("Gestor Invitaciones")
        self.root.geometry("850x660")
        try:
            self.root.state('zoomed')
        except Exception:
            pass
        
        self.root.pack_propagate(False)
        
        self.frame_estado = ttk.Frame(self.root, padding=(10, 5))
        self.frame_estado.pack(fill="x", side="bottom")
        
        self.lbl_usuario_activo = ttk.Label(self.frame_estado, text=f"Conectado como: {self.email_remitente}", style="Muted.TLabel")
        self.lbl_usuario_activo.pack(side="left")
        
        self.btn_cambiar_cuenta = ttk.Button(self.frame_estado, text="Cambiar de Cuenta", command=self.cambiar_de_cuenta, style="Secondary.TButton")
        self.btn_cambiar_cuenta.pack(side="right")
        
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=10, pady=10)
        
        self.tab_bd = ttk.Frame(self.notebook)
        self.tab_email = ttk.Frame(self.notebook)
        self.tab_escaner = ttk.Frame(self.notebook)
        self.tab_registro_manual = ttk.Frame(self.notebook)
        self.tab_justificante = ttk.Frame(self.notebook)
        self.tab_copia = ttk.Frame(self.notebook)
        
        self.notebook.add(self.tab_bd, text="Base de Datos")
        self.notebook.add(self.tab_email, text="Enviar Email")
        self.notebook.add(self.tab_escaner, text="Escáner QR")
        self.notebook.add(self.tab_registro_manual, text="Registro Manual")
        self.notebook.add(self.tab_justificante, text="Justificante")
        self.notebook.add(self.tab_copia, text="Copia")
        
        self.lista_checkbox_vars = {}
        
        self.ruta_bd_actual = ARCHIVO_EMAILS
        self.nombre_bd_actual = os.path.basename(ARCHIVO_EMAILS)
        
        self.enviando_masivo = False
        self.cancelar_envio = False
        
        self.montar_bd()
        self.montar_formulario_email()
        self.montar_escaner()
        self.montar_registro_manual()
        self.montar_justificante()
        self.montar_pestana_copia()
        self.cooldown_escaner = False

        self.root.protocol("WM_DELETE_WINDOW", self.guardar_plantilla_y_cerrar)
        
    def detectar_columnas(self, headers):
        """
        Analiza una lista de cabeceras de texto y deduce el índice numérico de cada campo requerido.
        
        Examina las cabeceras buscando palabras clave mediante comparaciones en minúsculas.
        Esto flexibiliza el formato del Excel o CSV importado y evita dependencias de orden.
        El ID se comprueba con una lista blanca exacta para prevenir conflictos con otros términos.
        
        Args:
            headers (list of str): Cabeceras de columna de la hoja de cálculo.
        
        Returns:
            tuple: Índices correspondientes a (N, Nombre, Apellido, Cargo, Empresa, Correo).
                   Los índices pueden retornar como None si no se localiza el campo.
        """
        col_n = None
        col_nom = None
        col_ape = None
        col_car = None
        col_emp = None
        col_cor = None
        
        for idx, h in enumerate(headers):
            h_clean = str(h).strip().lower() if h else ""
            if h_clean in ["n", "id", "id_contacto", "numero", "número", "nº", "num"]:
                col_n = idx
            elif "nombre" in h_clean:
                col_nom = idx
            elif "apellido" in h_clean or "surname" in h_clean:
                col_ape = idx
            elif "cargo" in h_clean or "puesto" in h_clean or "position" in h_clean or "role" in h_clean:
                col_car = idx
            elif "empresa" in h_clean or "company" in h_clean or "compañía" in h_clean:
                col_emp = idx
            elif "correo" in h_clean or "email" in h_clean or "mail" in h_clean:
                col_cor = idx
        return col_n, col_nom, col_ape, col_car, col_emp, col_cor

    def conectar_smtp(self):
        """
        Instancia y devuelve una conexión SMTP autenticada bajo demanda.
        
        Determina dinámicamente el host SMTP del remitente y establece la comunicación segura
        utilizando el puerto 587 (TLS). Este esquema de conexión bajo demanda evita que el
        servidor cierre la sesión de forma prematura por tiempos de inactividad (timeouts).
        
        Returns:
            smtplib.SMTP: Objeto de conexión autenticado y listo para realizar envíos.
        """
        email_lower = self.email_remitente.lower()
        if self.host_remitente:
            smtp_server = self.host_remitente
        elif any(dom in email_lower for dom in ["outlook.", "hotmail.", "live.", "office365.", "msn."]):
            smtp_server = "smtp.office365.com"
        else:
            smtp_server = "smtp.gmail.com"
            
        servidor = smtplib.SMTP(smtp_server, 587)
        servidor.ehlo()
        servidor.starttls()
        
        login_username = self.user_remitente if self.user_remitente else self.email_remitente
        servidor.login(login_username, self.passwd_remitente)
        return servidor

    def leer_contactos_de_ruta(self, ruta):
        """
        Carga contactos de forma homogénea desde un archivo Excel (.xlsx/.xls) o CSV en disco.
        
        En el caso de archivos CSV, detecta de forma automática el delimitador de campos (, , ; o \t)
        y utiliza decodificación robusta con fallback a Latin-1. En archivos Excel, lee las celdas
        a través de openpyxl y asocia las cabeceras detectadas con la estructura interna de contactos.
        
        Args:
            ruta (str): Ubicación absoluta en disco del archivo a leer.
        
        Returns:
            list of dict: Colección de diccionarios que representan a cada asistente, conteniendo
                          las claves: 'N', 'Nombre', 'Apellido', 'Cargo', 'Empresa' y 'Correo'.
        """
        contactos = []
        if not os.path.exists(ruta):
            return contactos
            
        if ruta.lower().endswith(".csv"):
            contenido_rows = []
            try:
                with open(ruta, "r", newline="", encoding="utf-8-sig") as csv_f:
                    line = csv_f.readline()
                    delim = ","
                    if ";" in line:
                        delim = ";"
                    elif "\t" in line:
                        delim = "\t"
                    csv_f.seek(0)
                    reader = csv.reader(csv_f, delimiter=delim)
                    contenido_rows = list(reader)
            except UnicodeDecodeError:
                try:
                    with open(ruta, "r", newline="", encoding="latin-1") as csv_f:
                        line = csv_f.readline()
                        delim = ","
                        if ";" in line:
                            delim = ";"
                        elif "\t" in line:
                            delim = "\t"
                        csv_f.seek(0)
                        reader = csv.reader(csv_f, delimiter=delim)
                        contenido_rows = list(reader)
                except Exception as e:
                    print("Error leyendo CSV (latin-1):", e)
                    return contactos
            except Exception as e:
                print("Error leyendo CSV (utf-8):", e)
                return contactos

            if not contenido_rows:
                return contactos

            headers = [str(h).strip().lower() for h in contenido_rows[0]]
            col_n, col_nombre, col_apellido, col_cargo, col_empresa, col_correo = self.detectar_columnas(headers)

            if col_correo is None:
                col_n, col_nombre, col_apellido, col_cargo, col_empresa, col_correo = 0, 1, 2, 3, 4, 5

            col_enviado = None
            for idx, h in enumerate(headers):
                if str(h).strip().lower() == "enviado":
                    col_enviado = idx
                    break

            for idx, row in enumerate(contenido_rows[1:], start=2):
                if not row or not any(row):
                    continue
                
                def val_row(idx_col, default=""):
                    if idx_col is not None and idx_col < len(row) and row[idx_col] is not None:
                        return str(row[idx_col]).strip()
                    return default

                contactos.append({
                    "N": val_row(col_n, "0"),
                    "Nombre": val_row(col_nombre),
                    "Apellido": val_row(col_apellido),
                    "Cargo": val_row(col_cargo),
                    "Empresa": val_row(col_empresa),
                    "Correo": val_row(col_correo),
                    "Enviado": val_row(col_enviado) if col_enviado is not None else "",
                    "RowIndex": idx
                })

        else:
            try:
                wb = openpyxl.load_workbook(ruta)
                hoja = wb.active
                rows = list(hoja.iter_rows(values_only=True))
                if len(rows) > 0:
                    cabeceras = [str(celda).lower().strip() if celda else "" for celda in rows[0]]
                    col_n, col_nombre, col_apellido, col_cargo, col_empresa, col_correo = self.detectar_columnas(cabeceras)
                    
                    if col_n is None: col_n = 0
                    if col_nombre is None: col_nombre = 1
                    if col_apellido is None: col_apellido = 2
                    if col_cargo is None: col_cargo = 3
                    if col_empresa is None: col_empresa = 4
                    if col_correo is None: col_correo = 5

                    col_enviado = None
                    for idx, h in enumerate(cabeceras):
                        if str(h).strip().lower() == "enviado":
                            col_enviado = idx
                            break

                    for idx, fila in enumerate(rows[1:], start=2):
                        if not any(fila): continue
                        
                        def val_cell(idx_col, default=""):
                            if idx_col is not None and idx_col < len(fila) and fila[idx_col] is not None:
                                return str(fila[idx_col]).strip()
                            return default
                            
                        contactos.append({
                            "N": val_cell(col_n, "0"),
                            "Nombre": val_cell(col_nombre),
                            "Apellido": val_cell(col_apellido),
                            "Cargo": val_cell(col_cargo),
                            "Empresa": val_cell(col_empresa),
                            "Correo": val_cell(col_correo),
                            "Enviado": val_cell(col_enviado) if col_enviado is not None else "",
                            "RowIndex": idx
                        })
            except Exception as e:
                print("Error leyendo Excel:", e)
        return contactos

    def guardar_contactos_a_ruta(self, ruta, contactos):
        """
        Guarda la colección de contactos suministrada en formato CSV o Excel según la extensión de la ruta.
        
        Ordena la lista de forma ascendente según el ID antes de la escritura. Si escribe un CSV,
        intenta conservar el delimitador existente y utiliza codificación UTF-8-sig (con firma BOM)
        para que programas como Microsoft Excel interpreten caracteres con acentos y eñes correctamente.
        
        Args:
            ruta (str): Ruta absoluta de destino del archivo en disco.
            contactos (list of dict): Contactos a guardar.
        """
        def get_n_key(item):
            try:
                return int(float(item.get("N", "0")))
            except ValueError:
                return 999999
        
        contactos_ordenados = sorted(contactos, key=get_n_key)

        if ruta.lower().endswith(".csv"):
            delim = ";"
            if os.path.exists(ruta):
                try:
                    with open(ruta, "r", encoding="utf-8") as f:
                        line = f.readline()
                        if "," in line:
                            delim = ","
                        elif "\t" in line:
                            delim = "\t"
                except Exception:
                    pass
            
            try:
                with open(ruta, "w", newline="", encoding="utf-8-sig") as csv_f:
                    writer = csv.writer(csv_f, delimiter=delim)
                    writer.writerow(["N", "Nombre", "Apellido", "Cargo", "Empresa", "Correo"])
                    for d in contactos_ordenados:
                        writer.writerow([
                            d.get("N", ""),
                            d.get("Nombre", ""),
                            d.get("Apellido", ""),
                            d.get("Cargo", ""),
                            d.get("Empresa", ""),
                            d.get("Correo", "")
                        ])
            except Exception as e:
                print("Error escribiendo CSV:", e)
                raise e
        else:
            try:
                wb = openpyxl.Workbook()
                sheet = wb.active
                sheet.title = "Contactos"
                sheet.append(["N", "Nombre", "Apellido", "Cargo", "Empresa", "Correo"])
                for d in contactos_ordenados:
                    sheet.append([
                        d.get("N", ""),
                        d.get("Nombre", ""),
                        d.get("Apellido", ""),
                        d.get("Cargo", ""),
                        d.get("Empresa", ""),
                        d.get("Correo", "")
                    ])
                wb.save(ruta)
            except Exception as e:
                print("Error escribiendo Excel:", e)
                raise e

    def agregar_contacto_a_global(self, d):
        """
        Incorpora un contacto en segundo plano al archivo maestro central 'email.xlsx'.
        
        Comprueba si existe coincidencia exacta de los campos en el maestro para evitar duplicados.
        Si el contacto no existe, le asigna un número identificador correlativo único
        (incrementando el mayor ID encontrado) y lo añade a la colección del archivo.
        
        Args:
            d (dict): Datos del asistente que se va a consolidar en el maestro global.
        """
        if not os.path.exists(ARCHIVO_EMAILS):
            try:
                self.guardar_contactos_a_ruta(ARCHIVO_EMAILS, [])
            except Exception:
                pass

        try:
            contactos_maestros = self.leer_contactos_de_ruta(ARCHIVO_EMAILS)
            contactos_existentes = []
            max_n = 0
            for row in contactos_maestros:
                n_val = row.get("N", "0")
                try:
                    n_int = int(float(n_val))
                    if n_int > max_n: max_n = n_int
                except ValueError:
                    pass
                    
                contactos_existentes.append((
                    row.get("Nombre", "").lower().strip(),
                    row.get("Apellido", "").lower().strip(),
                    row.get("Cargo", "").lower().strip(),
                    row.get("Empresa", "").lower().strip(),
                    row.get("Correo", "").lower().strip()
                ))

            key_new = (
                d.get("Nombre", "").lower().strip(),
                d.get("Apellido", "").lower().strip(),
                d.get("Cargo", "").lower().strip(),
                d.get("Empresa", "").lower().strip(),
                d.get("Correo", "").lower().strip()
            )

            if key_new not in contactos_existentes:
                n_nuevo = d.get("N", "0")
                if n_nuevo == "0" or any(row.get("N", "") == n_nuevo for row in contactos_maestros):
                    n_nuevo = str(max_n + 1)
                
                nuevo_contacto = {
                    "N": n_nuevo,
                    "Nombre": d.get("Nombre", ""),
                    "Apellido": d.get("Apellido", ""),
                    "Cargo": d.get("Cargo", ""),
                    "Empresa": d.get("Empresa", ""),
                    "Correo": d.get("Correo", "")
                }
                contactos_maestros.append(nuevo_contacto)
                self.guardar_contactos_a_ruta(ARCHIVO_EMAILS, contactos_maestros)
        except Exception as e:
            print("Error al guardar en el Excel maestro de segundo plano:", e)

    def montar_bd(self):
        """
        Configura y empaqueta la interfaz gráfica de la pestaña 'Base de Datos'.
        
        Define la estructura de la tabla (Treeview), añade barras de desplazamiento vertical,
        crea los botones de refresco de datos e importación de archivos externos, y enlaza la
        selección de filas a la recarga automática del formulario de envío de invitaciones.
        """
        self.lbl_bd = ttk.Label(self.tab_bd, text="Base de datos: " + self.nombre_bd_actual, style="Title.TLabel")
        self.lbl_bd.pack(pady=15)
        
        columnas = ("N", "Nombre", "Apellido", "Cargo", "Empresa", "Correo")
        
        frame_tabla = ttk.Frame(self.tab_bd)
        frame_tabla.pack(fill="both", expand=True, padx=20, pady=10)
        
        self.tabla = ttk.Treeview(frame_tabla, columns=columnas, show="headings", height=8)
        scrollbar_y = ttk.Scrollbar(frame_tabla, orient="vertical", command=self.tabla.yview)
        self.tabla.configure(yscrollcommand=scrollbar_y.set)
        
        for col in columnas:
            self.tabla.heading(col, text=col)
            if col in ["Correo", "Cargo"]:
                self.tabla.column(col, width=160, anchor="w")
            elif col == "N":
                self.tabla.column(col, width=50, anchor="center")
            else:
                self.tabla.column(col, width=120, anchor="w")
            
        self.tabla.pack(side="left", fill="both", expand=True)
        scrollbar_y.pack(side="right", fill="y")
        
        frame_botones = ttk.Frame(self.tab_bd)
        frame_botones.pack(pady=15)
        
        btn_cargar = ttk.Button(frame_botones, text="Refrescar Tabla", command=self.cargar_csv_prueba, style="Secondary.TButton")
        btn_cargar.pack(side="left", padx=8)
        
        btn_importar = ttk.Button(frame_botones, text="Importar Excel/CSV", command=self.importar_excel)
        btn_importar.pack(side="left", padx=8)
        
        self.tabla.bind("<<TreeviewSelect>>", self.al_seleccionar_fila)

        self.cargar_csv_prueba()

    def cargar_csv_prueba(self):
        """
        Recarga y actualiza las filas del Treeview con los contactos de la base de datos de trabajo activa.
        
        Vacía las celdas visuales previas del widget, lee el archivo de trabajo activo,
        puebla la tabla y actualiza la etiqueta de información del archivo en uso.
        """
        if hasattr(self, 'lbl_bd'):
            self.lbl_bd.config(text="Base de datos: " + self.nombre_bd_actual)

        for item in self.tabla.get_children():
            self.tabla.delete(item)
            
        if not os.path.exists(self.ruta_bd_actual):
            if self.ruta_bd_actual == ARCHIVO_EMAILS:
                try:
                    self.guardar_contactos_a_ruta(ARCHIVO_EMAILS, [])
                except Exception as e:
                    print("Error creando email.xlsx vacío:", e)
                messagebox.showinfo("Aviso, no se ha detectado ningún Excel", "Se ha creado email.xlsx vacío en la carpeta.")
            return
            
        try:
            contactos = self.leer_contactos_de_ruta(self.ruta_bd_actual)
            for d in contactos:
                valores = (
                    d.get("N", ""),
                    d.get("Nombre", ""),
                    d.get("Apellido", ""),
                    d.get("Cargo", ""),
                    d.get("Empresa", ""),
                    d.get("Correo", "")
                )
                self.tabla.insert("", "end", values=valores)
        except Exception as e:
            print("Ha petao intentando parsear el archivo de contactos:", e)
        self.actualizar_contactos_totales()

    def importar_excel(self):
        """
        Maneja el flujo de importación de una base de datos externa de contactos.
        
        Abre un diálogo de selección de archivo. Al leer el nuevo archivo, cruza y añade todos sus
        registros no duplicados al maestro global de segundo plano ('email.xlsx'). Por último, establece
        la ruta del archivo importado como la base de datos de trabajo activa y actualiza la tabla.
        """
        ruta = filedialog.askopenfilename(
            title="Selecciona archivo de contactos", 
            filetypes=[
                ("Archivos compatibles", "*.xlsx *.xls *.csv"),
                ("Archivos Excel", "*.xlsx *.xls"), 
                ("Archivos CSV", "*.csv"),
                ("Todos los archivos", "*.*")
            ]
        )
        if not ruta: return
        
        try:
            contactos_maestros = self.leer_contactos_de_ruta(ARCHIVO_EMAILS)
            contactos_existentes_dict = {}
            max_n = 0
            for d in contactos_maestros:
                try:
                    n_int = int(float(d.get("N", "0")))
                    if n_int > max_n:
                        max_n = n_int
                except ValueError:
                    pass
                key_ex = (
                    d.get("Nombre", "").lower().strip(),
                    d.get("Apellido", "").lower().strip(),
                    d.get("Cargo", "").lower().strip(),
                    d.get("Empresa", "").lower().strip(),
                    d.get("Correo", "").lower().strip()
                )
                if any(key_ex):
                    contactos_existentes_dict[key_ex] = d

            nuevos_contactos = self.leer_contactos_de_ruta(ruta)
            datos_importados_count = 0
            next_n = max_n + 1

            for c in nuevos_contactos:
                key_val = (
                    c.get("Nombre", "").lower().strip(),
                    c.get("Apellido", "").lower().strip(),
                    c.get("Cargo", "").lower().strip(),
                    c.get("Empresa", "").lower().strip(),
                    c.get("Correo", "").lower().strip()
                )
                if not key_val[4]:
                    continue
                    
                if key_val not in contactos_existentes_dict:
                    n_val = c.get("N", "")
                    id_usado = any(d["N"] == n_val for d in contactos_existentes_dict.values())
                    if not n_val or id_usado or n_val == "0":
                        n_val = str(next_n)
                        next_n += 1
                    else:
                        try:
                            n_int = int(float(n_val))
                            if n_int >= next_n:
                                next_n = n_int + 1
                            n_val = str(n_int)
                        except ValueError:
                            pass
                    
                    nuevo_d = {
                        "N": n_val,
                        "Nombre": c.get("Nombre", ""),
                        "Apellido": c.get("Apellido", ""),
                        "Cargo": c.get("Cargo", ""),
                        "Empresa": c.get("Empresa", ""),
                        "Correo": c.get("Correo", "")
                    }
                    contactos_existentes_dict[key_val] = nuevo_d
                    datos_importados_count += 1

            self.guardar_contactos_a_ruta(ARCHIVO_EMAILS, list(contactos_existentes_dict.values()))
                
            self.ruta_bd_actual = ruta
            self.nombre_bd_actual = os.path.basename(ruta)
            
            self.cargar_csv_prueba()
            
            messagebox.showinfo("Éxito", f"Importación finalizada. Se añadieron {datos_importados_count} contactos nuevos a email.xlsx. Ahora trabajas con {self.nombre_bd_actual}.")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo importar el archivo:\n{e}")

    def montar_formulario_email(self):
        """
        Configura los campos y etiquetas de la pestaña 'Enviar Email'.
        
        Crea el formulario de edición (Nombre, Apellidos, Cargo, Empresa, Correo), los botones de
        acción (Enviar Invitación, Limpiar, Enviar Masivo), el editor de plantilla de texto (Asunto y Cuerpo)
        y la barra de progreso de envío masivo.
        """
        # Banner de Estado del Envío Masivo
        self.frame_estado_envio = tk.Frame(self.tab_email, bg="#EFF6FF", bd=1, relief="solid", highlightbackground="#DBEAFE", highlightthickness=1)
        self.frame_estado_envio.pack(padx=25, pady=(10, 5), fill="x")
        
        self.lbl_estado_envio = tk.Label(
            self.frame_estado_envio, 
            text="Estado: Inactivo (Listo para enviar)", 
            font=("Segoe UI", 10, "bold"), 
            bg="#EFF6FF", 
            fg="#1E40AF", 
            anchor="w", 
            padx=15, 
            pady=8
        )
        self.lbl_estado_envio.pack(fill="x")

        # Banner de Archivo Activo
        self.frame_archivo_activo = tk.Frame(self.tab_email, bg="#EFF6FF", bd=1, relief="solid", highlightbackground="#DBEAFE", highlightthickness=1)
        self.frame_archivo_activo.pack(padx=25, pady=(0, 5), fill="x")
        
        self.lbl_info_excel = tk.Label(
            self.frame_archivo_activo, 
            text=f"Archivo activo: {self.nombre_bd_actual}", 
            font=("Segoe UI", 10, "bold"), 
            bg="#EFF6FF", 
            fg="#1E40AF", 
            anchor="w", 
            padx=15, 
            pady=8
        )
        self.lbl_info_excel.pack(fill="x")

        frame = ttk.LabelFrame(self.tab_email, text="Datos del Invitado a añadir (Solo para envíos individuales)", padding=[20, 15])
        frame.pack(padx=25, pady=10, fill="x")
        frame.columnconfigure(1, weight=1)
        
        ttk.Label(frame, text="Nombre:").grid(row=0, column=0, pady=6, padx=10, sticky="e")
        self.entry_nombre = ttk.Entry(frame, width=35)
        self.entry_nombre.grid(row=0, column=1, pady=6, padx=10, sticky="ew")

        ttk.Label(frame, text="Apellidos:").grid(row=1, column=0, pady=6, padx=10, sticky="e")
        self.entry_apellidos = ttk.Entry(frame, width=35)
        self.entry_apellidos.grid(row=1, column=1, pady=6, padx=10, sticky="ew")

        ttk.Label(frame, text="Cargo:").grid(row=2, column=0, pady=6, padx=10, sticky="e")
        self.entry_cargo = ttk.Entry(frame, width=35)
        self.entry_cargo.grid(row=2, column=1, pady=6, padx=10, sticky="ew")

        ttk.Label(frame, text="Empresa:").grid(row=3, column=0, pady=6, padx=10, sticky="e")
        self.entry_empresa = ttk.Entry(frame, width=35)
        self.entry_empresa.grid(row=3, column=1, pady=6, padx=10, sticky="ew")

        ttk.Label(frame, text="Email:").grid(row=4, column=0, pady=6, padx=10, sticky="e")
        self.entry_email = ttk.Entry(frame, width=35)
        self.entry_email.grid(row=4, column=1, pady=6, padx=10, sticky="ew") 
        
        frame_btn = ttk.Frame(self.tab_email)
        frame_btn.pack(pady=10)
        
        self.btn_enviar = ttk.Button(frame_btn, text="Generar QR y Enviar", command=self.enviar_qr_email)
        self.btn_enviar.pack(side="left", padx=8)
        
        self.btn_masivo = ttk.Button(frame_btn, text="Envío Masivo", command=self.enviar_masivo)
        self.btn_masivo.pack(side="left", padx=8)

        self.btn_limpiar = ttk.Button(frame_btn, text="Limpiar Campos", command=self.clear_fields_unused_placeholder if False else self.limpiar_campos, style="Secondary.TButton")
        self.btn_limpiar.pack(side="left", padx=8)

        # Límite máximo y advertencia a la derecha de los botones
        ttk.Label(frame_btn, text="Límite máximo:").pack(side="left", padx=(15, 2))
        self.entry_max_emails = ttk.Entry(frame_btn, width=8)
        self.entry_max_emails.pack(side="left", padx=2)
        self.entry_max_emails.insert(0, "100")
        
        self.lbl_advertencia_max = ttk.Label(
            frame_btn, 
            text="No pasarse de 100 excepto permiso explícito, ya que con el plan actual tenemos 300 correos y cada vez que mandamos uno, se manda 3 veces: 1 al invitado, 1 al remitente (el usuario que lo envía, Tú) y 1 para la persona en copia (asegúrate de tener a alguien en copia)", 
            font=("Segoe UI", 8, "bold"), 
            foreground="#DC2626",
            wraplength=380,
            justify="left"
        )
        self.lbl_advertencia_max.pack(side="left", padx=(10, 8))

        frame_custom = ttk.LabelFrame(self.tab_email, text="Personalización del Email", padding=[20, 15])
        frame_custom.pack(padx=25, pady=10, fill="both", expand=True)
        frame_custom.columnconfigure(1, weight=1)

        ttk.Label(frame_custom, text="Asunto:").grid(row=0, column=0, pady=6, padx=10, sticky="w")
        self.entry_asunto = ttk.Entry(frame_custom, width=50)
        self.entry_asunto.grid(row=0, column=1, pady=6, padx=10, sticky="ew")

        ttk.Label(frame_custom, text="Cuerpo central:").grid(row=1, column=0, pady=6, padx=10, sticky="nw")
        self.text_cuerpo = tk.Text(frame_custom, height=3, width=50, wrap="word",
                                   font=("Segoe UI", 10), bg="#FFFFFF", fg="#1E293B",
                                   relief="solid", bd=1, highlightthickness=1,
                                   highlightbackground="#E2E8F0", highlightcolor="#2478BE",
                                   padx=8, pady=8)
        self.text_cuerpo.grid(row=1, column=1, pady=6, padx=10, sticky="ew")

        ttk.Label(frame_custom, text="Firma (HTML):").grid(row=2, column=0, pady=6, padx=10, sticky="nw")
        self.text_firma = tk.Text(frame_custom, height=3, width=50, wrap="word",
                                  font=("Segoe UI", 10), bg="#FFFFFF", fg="#1E293B",
                                  relief="solid", bd=1, highlightthickness=1,
                                  highlightbackground="#E2E8F0", highlightcolor="#2478BE",
                                  padx=8, pady=8)
        self.text_firma.grid(row=2, column=1, pady=6, padx=10, sticky="ew")
        self.text_firma.bind("<<Paste>>", self.al_pegar_firma)

        self.cargar_plantilla_usuario()

    def obtener_html_portapapeles(self):
        """
        Extrae código HTML del portapapeles del sistema si está disponible en Windows.
        
        Usa la API de Windows mediante ctypes para abrir el portapapeles, registrar el formato
        'HTML Format' y extraer los bytes correspondientes. Analiza la cabecera estándar de Windows
        para localizar los delimitadores de comentarios '<!--StartFragment-->' y '<!--EndFragment-->'
        y extraer exclusivamente el fragmento HTML copiado de aplicaciones como Outlook o navegadores.
        
        Returns:
            str: El código HTML extraído del fragmento copiado, o None si no hay datos HTML disponibles
                 o si ocurre un error/no estamos en Windows.
        """
        if CF_HTML is None or os.name != 'nt':
            return None
        
        if not user32.OpenClipboard(None):
            return None
            
        try:
            handle = user32.GetClipboardData(CF_HTML)
            if not handle:
                return None
                
            size = kernel32.GlobalSize(handle)
            if not size:
                return None
                
            pcontents = kernel32.GlobalLock(handle)
            if not pcontents:
                return None
                
            data = ctypes.string_at(pcontents, size)
            kernel32.GlobalUnlock(handle)
            
            decoded = data.decode("utf-8", errors="ignore").rstrip("\x00")
            start_tag = "<!--StartFragment-->"
            end_tag = "<!--EndFragment-->"
            
            start_idx = decoded.find(start_tag)
            if start_idx != -1:
                content = decoded[start_idx + len(start_tag):]
                end_idx = content.find(end_tag)
                if end_idx != -1:
                    return content[:end_idx].strip()
            return None
        except Exception as e:
            print("Error al leer HTML del portapapeles:", e)
            return None
        finally:
            user32.CloseClipboard()

    def al_pegar_firma(self, event):
        """
        Manejador de evento invocado cuando el usuario pega contenido en el editor de firma.
        
        Intenta capturar el portapapeles en formato HTML (típico al copiar firmas de Outlook o
        documentos enriquecidos). Si localiza código HTML válido, limpia el editor e inserta
        la cadena HTML de origen directamente. Devuelve 'break' para anular la inserción del
        texto plano que Tkinter ejecutaría por defecto. Si no hay HTML, permite que el evento
        siga su curso estándar (pegado de texto plano).
        
        Args:
            event (tk.Event): Evento de pegado (<<Paste>>).
            
        Returns:
            str: 'break' si se interceptó y pegó el HTML; None en caso contrario.
        """
        html_content = self.obtener_html_portapapeles()
        if html_content:
            event.widget.delete("1.0", tk.END)
            event.widget.insert("1.0", html_content)
            return "break"

    def generar_qr_bytes(self, email_dest):
        """
        Genera un código QR cifrado/hasheado y devuelve su representación en bytes PNG en memoria.
        
        Para mantener la privacidad del correo electrónico, calcula su hash SHA-256 y extrae los primeros
        15 caracteres como contenido de la imagen. Esto minimiza el tamaño y densidad del código QR,
        facilitando su lectura rápida a través de cualquier cámara o webcam de baja resolución.
        
        Args:
            email_dest (str): Correo del asistente que se procesará en el código QR.
        
        Returns:
            bytes: Datos binarios de la imagen del código QR en formato PNG.
        """
        id_unico = hashlib.sha256(email_dest.lower().strip().encode('utf-8')).hexdigest()[:15]
        qr = qrcode.QRCode(version=1, box_size=10, border=5)
        qr.add_data(id_unico)
        qr.make(fit=True)
        img = qr.make_image(fill_color="black", back_color="white")
        
        buffer = io.BytesIO()
        img.save(buffer)
        return buffer.getvalue()

    def crear_mensaje(self, nombre, numero, email_dest, asunto, cuerpo_base, qr_bytes, firma=None):
        """
        Construye un mensaje de correo electrónico multipart (MIME) con diseño responsivo y firma.
        
        Estructura el correo con multipart/related para inyectar la imagen del código QR directamente
        en el cuerpo HTML (usando cid:qr_acceso), añade una versión de texto alternativo plano,
        calcula la fecha local y añade identificadores Message-ID válidos, copias (CC) y la firma
        personalizada del remitente si está configurada.
        
        Args:
            nombre (str): Nombre del asistente destinatario.
            numero (str): Número/ID del asistente.
            email_dest (str): Dirección de correo del destinatario.
            asunto (str): Asunto del correo electrónico.
            cuerpo_base (str): Cuerpo con comodines {nombre} y {numero} que serán reemplazados.
            qr_bytes (bytes): Imagen del código QR en bytes.
            firma (str, optional): Firma de correo electrónico del remitente en formato HTML o texto plano.
        
        Returns:
            MIMEMultipart: Objeto de mensaje estructurado listo para ser enviado.
        """
        msg = MIMEMultipart('related')
        msg['From'] = sanear_email(self.email_remitente)
        msg['To'] = sanear_email(email_dest)
        
        emails_cc = self.obtener_emails_cc()
        if self.email_remitente:
            remitente_clean = sanear_email(self.email_remitente)
            emails_cc_saneados = [sanear_email(cc) for cc in emails_cc if cc.strip()]
            if remitente_clean not in emails_cc_saneados:
                emails_cc_saneados.append(remitente_clean)
        else:
            emails_cc_saneados = [sanear_email(cc) for cc in emails_cc if cc.strip()]
            
        if emails_cc_saneados:
            msg['Cc'] = ", ".join(emails_cc_saneados)
            
        msg['Subject'] = asunto
        msg['Date'] = formatdate(localtime=True)
        
        domain = self.email_remitente.split('@')[-1] if '@' in self.email_remitente else 'gmail.com'
        msg['Message-ID'] = make_msgid(domain=domain)
        msg['MIME-Version'] = '1.0'

        msg_alternative = MIMEMultipart('alternative')
        msg.attach(msg_alternative)

        firma_plain = ""
        firma_html = ""
        if firma:
            import re
            firma_limpia = re.sub(r'<[^<]+?>', '', firma).strip()
            if firma_limpia:
                firma_plain = f"\n\n--\n{firma_limpia}"
            
            if "<" in firma and ">" in firma:
                firma_html = f'<div class="signature" style="margin-top: 25px; border-top: 1px solid #e2e8f0; padding-top: 15px;">{firma}</div>'
            else:
                firma_formatted = firma.replace("\n", "<br/>")
                firma_html = f'<div class="signature" style="margin-top: 25px; border-top: 1px solid #e2e8f0; padding-top: 15px; font-size: 14px; color: #64748b;">{firma_formatted}</div>'

        cuerpo_plain = f"Hola {nombre},\n\n{cuerpo_base}\n\nNo compartas tu QR, asociado al número {numero}{firma_plain}"
        part_plain = MIMEText(cuerpo_plain, 'plain', 'utf-8')
        msg_alternative.attach(part_plain)

        cuerpo_html = f"""<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <style>
    body {{
      font-family: 'Helvetica Neue', Helvetica, Arial, sans-serif;
      background-color: #f4f6f8;
      margin: 0;
      padding: 0;
      -webkit-font-smoothing: antialiased;
    }}
    .container {{
      max-width: 600px;
      margin: 40px auto;
      background: #ffffff;
      border-radius: 12px;
      box-shadow: 0 4px 15px rgba(0,0,0,0.05);
      border: 1px solid #eef2f5;
      overflow: hidden;
    }}
    .header {{
      background: linear-gradient(135deg, #4f46e5, #06b6d4);
      padding: 30px;
      text-align: center;
      color: #ffffff;
    }}
    .header h1 {{
      margin: 0;
      font-size: 24px;
      font-weight: 700;
      letter-spacing: 0.5px;
    }}
    .content {{
      padding: 40px 30px;
      color: #334155;
      line-height: 1.6;
    }}
    .greeting {{
      font-size: 18px;
      font-weight: 600;
      margin-bottom: 20px;
    }}
    .message {{
      font-size: 16px;
      margin-bottom: 30px;
      white-space: pre-line;
    }}
    .qr-box {{
      text-align: center;
      background-color: #f8fafc;
      border: 2px dashed #cbd5e1;
      border-radius: 8px;
      padding: 20px;
      margin: 30px 0;
    }}
    .qr-image {{
      display: inline-block;
      padding: 10px;
      background: #ffffff;
      border-radius: 6px;
      box-shadow: 0 2px 8px rgba(0,0,0,0.05);
    }}
    .qr-footer-text {{
      margin-top: 15px;
      font-size: 14px;
      color: #64748b;
      font-weight: 500;
    }}
    .footer {{
      background-color: #f8fafc;
      padding: 20px;
      text-align: center;
      font-size: 12px;
      color: #94a3b8;
      border-top: 1px solid #e2e8f0;
    }}
  </style>
</head>
<body>
  <div class="container">
    <div class="header">
      <h1>Invitación Oficial al Congreso</h1>
    </div>
    <div class="content">
      <div class="greeting">Hola, {nombre}:</div>
      <div class="message">{cuerpo_base}</div>
      <div class="qr-box">
        <div class="qr-image">
          <img src="cid:qr_acceso" alt="Código QR de Acceso" width="200" height="200" style="display: block; border: none;" />
        </div>
        <div class="qr-footer-text">Asociado al registro N° {numero}</div>
      </div>
      {firma_html}
    </div>
    <div class="footer">
      <p>Este correo electrónico e invitación son personales e intransferibles.</p>
      <p>Por favor, no comparta su código QR de acceso con nadie.</p>
    </div>
  </div>
</body>
</html>
"""
        part_html = MIMEText(cuerpo_html, 'html', 'utf-8')
        msg_alternative.attach(part_html)

        imagen_adjunta = MIMEImage(qr_bytes, name="qr_acceso.png")
        imagen_adjunta.add_header('Content-ID', '<qr_acceso>')
        imagen_adjunta.add_header('Content-Disposition', 'inline', filename='qr_acceso.png')
        msg.attach(imagen_adjunta)

        return msg

    def enviar_masivo(self):
        """
        Inicia el envío masivo de correos de invitación a todos los contactos de la base activa.
        
        Solicita confirmación al usuario para evitar lanzamientos accidentales, deshabilita los controles
        de envío de la interfaz gráfica y lanza la tarea de transmisión en un hilo secundario
        (Thread) para evitar congelar el hilo principal de la interfaz de usuario.
        """
        if not os.path.exists(self.ruta_bd_actual):
            messagebox.showerror("Error", f"No existe el archivo {self.nombre_bd_actual}")
            return
            
        batch_size = 999999
        cooldown_mins = 0.0

        try:
            max_emails_str = self.entry_max_emails.get().strip()
            if max_emails_str:
                max_emails = int(max_emails_str)
                if max_emails < 0:
                    raise ValueError()
        except ValueError:
            messagebox.showerror("Error de entrada", "El límite máximo de correos debe ser un número entero positivo.")
            return
            
        if not messagebox.askyesno("Confirmar", "¿Seguro que quieres iniciar el envío masivo?"):
            return
            
        asunto = self.entry_asunto.get().strip()
        cuerpo_base = self.text_cuerpo.get("1.0", tk.END).strip()
        firma = self.text_firma.get("1.0", tk.END).strip() if hasattr(self, 'text_firma') else ""

        self.btn_masivo.config(state="disabled")
        self.btn_enviar.config(state="disabled")
        if hasattr(self, 'entry_max_emails'):
            self.entry_max_emails.config(state="disabled")
        
        self.enviando_masivo = True
        self.cancelar_envio = False
        
        hilo = threading.Thread(
            target=self._hilo_enviar_masivo, 
            args=(asunto, cuerpo_base, firma, batch_size, cooldown_mins), 
            daemon=True
        )
        hilo.start()

    def _hilo_enviar_masivo(self, asunto, cuerpo_base, firma, batch_size, cooldown_mins):
        """
        Bucle en segundo plano que gestiona el envío de correos masivos a la base de datos activa.
        
        Abre una conexión SMTP y realiza los envíos de forma asíncrona, aplicando un retardo
        de seguridad de 1.5 segundos entre correos para evitar saturaciones. Actualiza la barra
        de progreso de la interfaz usando llamadas con 'self.root.after' por seguridad de hilos.
        
        Args:
            asunto (str): Asunto del correo que se enviará.
            cuerpo_base (str): Cuerpo del mensaje con comodines de personalización.
            firma (str): Firma de correo electrónico del remitente.
        """
        servidor = None
        total_enviados_actual = 0
        try:
            try:
                max_emails_str = self.entry_max_emails.get().strip()
                max_emails = int(max_emails_str) if max_emails_str else None
                if max_emails is not None and max_emails <= 0:
                    max_emails = None
            except ValueError:
                max_emails = None

            filas_todas = []
            if os.path.exists(self.ruta_bd_actual):
                filas_todas = self.leer_contactos_de_ruta(self.ruta_bd_actual)
            
            filas_validas = []
            for fila in filas_todas:
                email = fila.get("Correo", "").strip()
                enviado_val = fila.get("Enviado", "").strip().lower()
                if email and enviado_val != "sí":
                    filas_validas.append(fila)

            total_total = len(filas_validas)
            
            if not filas_validas:
                self.root.after(0, lambda: messagebox.showwarning("Aviso", "No hay destinatarios con correos válidos pendientes para enviar."))
                return

            limite_alcanzado = False
            idx = 0
            while idx < total_total and not self.cancelar_envio:
                if max_emails is not None and total_enviados_actual >= max_emails:
                    limite_alcanzado = True
                    break

                self.actualizar_ui_estado("Conectando al servidor SMTP para tanda...")
                servidor = self.conectar_smtp()
                
                batch_sent = 0
                while batch_sent < batch_size and idx < total_total and not self.cancelar_envio:
                    if max_emails is not None and total_enviados_actual >= max_emails:
                        limite_alcanzado = True
                        break

                    fila = filas_validas[idx]
                    email_dest = fila.get("Correo", "").strip()
                    nombre = fila.get("Nombre", "").strip()
                    numero = fila.get("N", "").strip()
                    row_index = fila.get("RowIndex")
                    
                    qr_bytes = self.generar_qr_bytes(email_dest)
                    msg = self.crear_mensaje(nombre, numero, email_dest, asunto, cuerpo_base, qr_bytes, firma=firma)
                    
                    servidor.send_message(msg)
                    
                    if row_index is not None:
                        self.registrar_enviado_en_archivo(self.ruta_bd_actual, row_index, email_dest)

                    total_enviados_actual += 1
                    if max_emails is not None and total_enviados_actual >= max_emails:
                        limite_alcanzado = True
                    batch_sent += 1
                    idx += 1
                    
                    self.actualizar_ui_estado(
                        f"Enviando... Tanda actual: {batch_sent}/{batch_size} (Total enviados: {total_enviados_actual}/{total_total})"
                    )
                    
                    if batch_sent < batch_size and idx < total_total and not self.cancelar_envio:
                        if limite_alcanzado:
                            break
                        time.sleep(1.5)
                
                try:
                    servidor.quit()
                    servidor = None
                except Exception:
                    pass
                
                if limite_alcanzado:
                    break
                
                if idx < total_total and not self.cancelar_envio and not limite_alcanzado:
                    cooldown_seconds = int(cooldown_mins * 60)
                    while cooldown_seconds > 0 and not self.cancelar_envio:
                        mins, secs = divmod(cooldown_seconds, 60)
                        self.actualizar_ui_estado(
                            f"Espera de Cooldown (Enviados: {total_enviados_actual}/{total_total}) - Próxima tanda en: {mins:02d}m {secs:02d}s"
                        )
                        time.sleep(1)
                        cooldown_seconds -= 1
            
            if limite_alcanzado:
                self.reproducir_ping()
                self.actualizar_ui_estado(f"Límite alcanzado. Se enviaron {total_enviados_actual} correos.")
                self.root.after(0, lambda: messagebox.showinfo("Límite Alcanzado", f"Se ha alcanzado el límite máximo de {max_emails} correos.\nSe enviaron {total_enviados_actual} correos con éxito."))
            elif self.cancelar_envio:
                self.actualizar_ui_estado(f"Cancelado. Se enviaron {total_enviados_actual} correos en total.")
                self.root.after(0, lambda: messagebox.showinfo("Cancelado", f"El envío se canceló. Se enviaron {total_enviados_actual} correos en total."))
            else:
                self.reproducir_ping()
                self.actualizar_ui_estado(f"Completado. Enviados {total_enviados_actual}/{total_total} correos.")
                self.root.after(0, lambda: messagebox.showinfo("Envío Masivo", f"Se han enviado {total_enviados_actual} invitaciones únicas con éxito."))
        except Exception as e:
            self.actualizar_ui_estado(f"Error en el envío: {e}")
            self.root.after(0, lambda err=e: messagebox.showerror("Error", f"Fallo durante el envío masivo:\n{err}"))
        finally:
            if servidor:
                try:
                    servidor.quit()
                except Exception:
                    pass
            self.enviando_masivo = False
            self.root.after(0, self.restaurar_botones_envio)

    def cancelar_envio_masivo(self):
        if hasattr(self, 'enviando_masivo') and self.enviando_masivo:
            if messagebox.askyesno("Confirmar", "¿Seguro que quieres cancelar el envío masivo restante?"):
                self.cancelar_envio = True
                self.actualizar_ui_estado("Cancelando envío masivo...")

    def actualizar_ui_estado(self, texto):
        if hasattr(self, 'lbl_estado_envio'):
            self.root.after(0, lambda: self.lbl_estado_envio.config(text=f"Estado: {texto}"))

    def restaurar_botones_envio(self):
        self.btn_masivo.config(state="normal")
        self.btn_enviar.config(state="normal")
        if hasattr(self, 'entry_max_emails'):
            self.entry_max_emails.config(state="normal")

    def reproducir_ping(self):
        try:
            import winsound
            import time
            winsound.Beep(1200, 120)
            time.sleep(0.05)
            winsound.Beep(1500, 120)
            time.sleep(0.05)
            winsound.Beep(1800, 250)
        except Exception:
            try:
                import winsound
                winsound.MessageBeep()
            except Exception:
                pass

    def mostrar_dialogo_reintentar(self, titulo, mensaje):
        result = [None]
        event = threading.Event()
        def ask():
            res = messagebox.askretrycancel(titulo, mensaje)
            result[0] = res
            event.set()
        self.root.after(0, ask)
        event.wait()
        return result[0]

    def registrar_enviado_en_archivo(self, ruta_file, row_index, email_dest):
        while True:
            try:
                if ruta_file.lower().endswith((".xlsx", ".xls")):
                    wb = openpyxl.load_workbook(ruta_file)
                    hoja = wb.active
                    
                    headers = [str(cell.value).strip() if cell.value is not None else "" for cell in hoja[1]]
                    col_enviado = -1
                    for idx, h in enumerate(headers):
                        if h.lower() == "enviado":
                            col_enviado = idx + 1
                            break
                    if col_enviado == -1:
                        col_enviado = len(headers) + 1
                        hoja.cell(row=1, column=col_enviado, value="Enviado")
                    
                    hoja.cell(row=row_index, column=col_enviado, value="Sí")
                    wb.save(ruta_file)
                    wb.close()
                else:
                    delim = ";"
                    if os.path.exists(ruta_file):
                        try:
                            with open(ruta_file, "r", encoding="utf-8") as f:
                                line = f.readline()
                                if "," in line:
                                    delim = ","
                                elif "\t" in line:
                                    delim = "\t"
                        except Exception:
                            pass
                    
                    contenido_rows = []
                    try:
                        with open(ruta_file, "r", newline="", encoding="utf-8-sig") as csv_f:
                            reader = csv.reader(csv_f, delimiter=delim)
                            contenido_rows = list(reader)
                    except UnicodeDecodeError:
                        with open(ruta_file, "r", newline="", encoding="latin-1") as csv_f:
                            reader = csv.reader(csv_f, delimiter=delim)
                            contenido_rows = list(reader)
                    
                    if contenido_rows:
                        headers = [str(h).strip() for h in contenido_rows[0]]
                        col_enviado = -1
                        for idx, h in enumerate(headers):
                            if h.lower() == "enviado":
                                col_enviado = idx
                                break
                        if col_enviado == -1:
                            col_enviado = len(headers)
                            contenido_rows[0].append("Enviado")
                        
                        for r_idx in range(1, len(contenido_rows)):
                            while len(contenido_rows[r_idx]) < len(contenido_rows[0]):
                                contenido_rows[r_idx].append("")
                        
                        if row_index - 1 < len(contenido_rows):
                            contenido_rows[row_index - 1][col_enviado] = "Sí"
                            
                        with open(ruta_file, "w", newline="", encoding="utf-8-sig") as csv_f:
                            writer = csv.writer(csv_f, delimiter=delim)
                            writer.writerows(contenido_rows)
                break
            except PermissionError:
                titulo = "Archivo Bloqueado"
                mensaje = f"El archivo '{os.path.basename(ruta_file)}' está abierto por otro programa (como Excel).\n\nPor favor, ciérrelo y haga clic en Reintentar para continuar con el envío masivo."
                reintentar = self.mostrar_dialogo_reintentar(titulo, mensaje)
                if not reintentar:
                    raise Exception("El usuario canceló el guardado del archivo de contactos por estar bloqueado.")

    def actualizar_contactos_totales(self):
        if hasattr(self, 'lbl_contactos_totales') and self.lbl_contactos_totales.winfo_exists():
            count = 0
            if os.path.exists(self.ruta_bd_actual):
                try:
                    contactos = self.leer_contactos_de_ruta(self.ruta_bd_actual)
                    count = len(contactos)
                except Exception as e:
                    print("Error counting total rows:", e)
            self.lbl_contactos_totales.config(text=str(count))

    def montar_escaner(self):
        """
        Configura y posiciona los elementos visuales de la pestaña 'Escáner QR'.
        
        Crea el área de reproducción de vídeo (etiqueta), los botones de control (Iniciar y Detener)
        y enlaza el cambio de tamaño del contenedor a la función de ajuste proporcional de visualización.
        """
        ttk.Label(self.tab_escaner, text="Detector QR", style="Title.TLabel").pack(pady=15)
        
        frame_video_border = ttk.Frame(self.tab_escaner, padding=2, style="TLabelframe")
        frame_video_border.pack(pady=10)
        
        self.lbl_video = ttk.Label(frame_video_border)
        self.lbl_video.pack()
        
        frame_btn = ttk.Frame(self.tab_escaner)
        frame_btn.pack(pady=15)
        
        self.btn_cam = ttk.Button(frame_btn, text="Iniciar Cámara", command=self.iniciar_camara)
        self.btn_cam.pack(side="left", padx=8)
        
        self.btn_stop = ttk.Button(frame_btn, text="Detener Cámara", command=self.detener_camara, state="disabled", style="Secondary.TButton")
        self.btn_stop.pack(side="left", padx=8)
        
        self.cap = None
        self.detector = cv2.QRCodeDetector()
        self.leyendo = False
        
        self.ancho_previsualizacion = 400
        self.alto_previsualizacion = 300
        
        self.tab_escaner.bind("<Configure>", self.al_redimensionar_escaner)

    def enviar_qr_email(self):
        """
        Envía de forma individual la invitación con el QR al contacto indicado en el formulario.
        
        Valida la existencia del correo, genera el mensaje, inicia una conexión SMTP temporal
        para enviar el correo y posteriormente actualiza/registra el contacto en la base de datos
        de trabajo activa y en el maestro global de segundo plano.
        """
        nombre = self.entry_nombre.get().strip()
        apellidos = self.entry_apellidos.get().strip()
        cargo = self.entry_cargo.get().strip()
        empresa = self.entry_empresa.get().strip()
        email_dest = self.entry_email.get().strip()

        if not email_dest:
            messagebox.showwarning("Error Formulario", "¡Necesito un email al menos!")
            return

        datos_csv = []
        existe_contacto = False
        numero = None
        next_n = 1

        if os.path.exists(self.ruta_bd_actual):
            try:
                datos_csv = self.leer_contactos_de_ruta(self.ruta_bd_actual)
                for fila_clean in datos_csv:
                    c_val = fila_clean.get("Correo", "")
                    n_val = fila_clean.get("N", "")
                    try:
                        n_int = int(float(n_val))
                        if n_int >= next_n:
                            next_n = n_int + 1
                    except ValueError:
                        pass
                    
                    if c_val.lower().strip() == email_dest.lower().strip():
                        existe_contacto = True
                        numero = n_val
                        fila_clean["Nombre"] = nombre
                        fila_clean["Apellido"] = apellidos
                        fila_clean["Cargo"] = cargo
                        fila_clean["Empresa"] = empresa
            except Exception as e:
                print("Error leyendo archivo en enviar_qr_email:", e)

        if not existe_contacto:
            numero = str(next_n)
            nuevo_contacto = {
                "N": numero,
                "Nombre": nombre,
                "Apellido": apellidos,
                "Cargo": cargo,
                "Empresa": empresa,
                "Correo": email_dest
            }
            datos_csv.append(nuevo_contacto)

        qr_bytes = self.generar_qr_bytes(email_dest)
        
        try:
            asunto = self.entry_asunto.get().strip()
            cuerpo_base = self.text_cuerpo.get("1.0", tk.END).strip()
            firma = self.text_firma.get("1.0", tk.END).strip() if hasattr(self, 'text_firma') else ""
            
            msg = self.crear_mensaje(nombre, numero, email_dest, asunto, cuerpo_base, qr_bytes, firma=firma)
            
            servidor = self.conectar_smtp()
            try:
                servidor.send_message(msg)
            finally:
                try:
                    servidor.quit()
                except Exception:
                    pass
            
            messagebox.showinfo("Enviado", f"¡Invitación enviada con éxito a {email_dest}!")
        except Exception as e:
            messagebox.showerror("Error Email", f"Fallo al enviar correo:\n{e}")
            return

        try:
            self.guardar_contactos_a_ruta(self.ruta_bd_actual, datos_csv)
            
            contacto_d = {
                "N": numero,
                "Nombre": nombre,
                "Apellido": apellidos,
                "Cargo": cargo,
                "Empresa": empresa,
                "Correo": email_dest
            }
            self.agregar_contacto_a_global(contacto_d)
            
            self.cargar_csv_prueba()
            self.limpiar_campos()
        except Exception as e:
            messagebox.showerror("Error de guardado", f"No se pudo guardar o actualizar el contacto:\n{e}")

    def al_seleccionar_fila(self, evento):
        """
        Manejador de selección de filas del Treeview de la base de datos.
        
        Captura los valores de la fila seleccionada por el usuario en la tabla principal y
        los inserta en los campos de edición rápida del formulario de envío de email individual.
        
        Args:
            evento (tk.Event): Evento de selección de Tkinter.
        """
        seleccion = self.tabla.selection()
        if not seleccion:
            return
        
        valores = self.tabla.item(seleccion[0])["values"]
        
        self.entry_nombre.delete(0, tk.END)
        self.entry_nombre.insert(0, valores[1])
        
        self.entry_apellidos.delete(0, tk.END)
        self.entry_apellidos.insert(0, valores[2])
        
        self.entry_cargo.delete(0, tk.END)
        self.entry_cargo.insert(0, valores[3])
        
        self.entry_empresa.delete(0, tk.END)
        self.entry_empresa.insert(0, valores[4])
        
        self.entry_email.delete(0, tk.END)
        self.entry_email.insert(0, valores[5])
        
        self.notebook.select(self.tab_email)

    def limpiar_campos(self):
        """
        Restablece y borra los campos de entrada de la pestaña de envío de correos individuales.
        """
        self.entry_nombre.delete(0, tk.END)
        self.entry_apellidos.delete(0, tk.END)
        self.entry_cargo.delete(0, tk.END)
        self.entry_empresa.delete(0, tk.END)
        self.entry_email.delete(0, tk.END)



    def iniciar_camara(self):
        """
        Inicia la captura de vídeo desde la cámara web predeterminada del sistema.
        
        Inicializa el flujo de OpenCV (VideoCapture), evalúa las dimensiones de la pestaña para
        ajustar el tamaño inicial del frame y arranca el ciclo iterativo de actualización visual.
        """
        self.cap = cv2.VideoCapture(0)
        if not self.cap.isOpened():
            messagebox.showerror("Error Camara", "Webcam no detectada.")
            return
            
        w_tab = self.tab_escaner.winfo_width()
        h_tab = self.tab_escaner.winfo_height()
        
        class FauxConfigureEvent:
            def __init__(self, w, h, widget):
                self.width = w
                self.height = h
                self.widget = widget
                
        self.al_redimensionar_escaner(FauxConfigureEvent(w_tab, h_tab, self.tab_escaner))
        
        self.btn_cam.config(state="disabled")
        self.btn_stop.config(state="normal")
        self.leyendo = True
        self.cooldown_escaner = False
        self.actualizar_frame()

    def al_redimensionar_escaner(self, event):
        """
        Manejador de redimensionado dinámico para la vista previa del reproductor de la cámara.
        
        Resta márgenes de seguridad para prevenir bucles de tamaño infinitos en la interfaz gráfica
        y redimensiona de forma proporcional el frame de la cámara respetando el ratio de aspecto
        del dispositivo físico capturado por OpenCV (o un fallback estándar 4:3).
        
        Args:
            event (tk.Event): Evento que contiene las nuevas dimensiones de la pestaña.
        """
        if event.widget != self.tab_escaner:
            return
            
        self.ancho_escaner_disp = max(100, event.width - 60)
        self.alto_escaner_disp = max(100, event.height - 160)
        
        ratio = 1.33  
        if self.cap and self.cap.isOpened():
            w_orig = self.cap.get(cv2.CAP_PROP_FRAME_WIDTH)
            h_orig = self.cap.get(cv2.CAP_PROP_FRAME_HEIGHT)
            if w_orig > 0 and h_orig > 0:
                ratio = w_orig / h_orig
                
        w_new = self.ancho_escaner_disp
        h_new = int(w_new / ratio)
        if h_new > self.alto_escaner_disp:
            h_new = self.alto_escaner_disp
            w_new = int(h_new * ratio)
            
        self.ancho_previsualizacion = w_new
        self.alto_previsualizacion = h_new

    def detener_camara(self):
        """
        Detiene la captura de vídeo, libera el dispositivo de hardware y limpia la interfaz gráfica.
        
        Apaga las banderas de lectura del bucle, libera el recurso cv2.VideoCapture y devuelve
        los botones de control de cámara a su estado habilitado/deshabilitado inicial.
        """
        self.leyendo = False
        self.cooldown_escaner = False
        if self.cap:
            self.cap.release()
            self.cap = None
        self.lbl_video.config(image='')
        self.btn_cam.config(state="normal")
        self.btn_stop.config(state="disabled")

    def actualizar_frame(self):
        """
        Ciclo de captura asíncrono y en tiempo real de los frames de la cámara web.
        
        Lee el flujo del dispositivo, redimensiona el frame al espacio disponible, detecta y
        decodifica la presencia de códigos QR (dibujando un borde verde sobre el QR encontrado),
        convierte la imagen al formato compatible con Tkinter y, si se descodifica un código,
        detiene la cámara momentáneamente y lanza el registro de asistencia correspondiente.
        Vuelve a programar su llamada recursiva en 15ms.
        """
        if not self.leyendo or self.cap is None:
            return
            
        ret, frame = self.cap.read()
        if ret:
            w_new = getattr(self, 'ancho_previsualizacion', 400)
            h_new = getattr(self, 'alto_previsualizacion', 300)
            
            if w_new > 50 and h_new > 50:
                frame_disp = cv2.resize(frame, (w_new, h_new))
            else:
                frame_disp = frame

            valor_qr = None
            try:
                v_qr, puntos, _ = self.detector.detectAndDecode(frame_disp)
                valor_qr = v_qr
                if puntos is not None and len(puntos) > 0:
                    puntos = np.int32(puntos).reshape(-1, 1, 2)
                    cv2.polylines(frame_disp, [puntos], True, (0, 255, 0), 3)
            except cv2.error:
                valor_qr = None
            except Exception:
                valor_qr = None

            frame_rgb = cv2.cvtColor(frame_disp, cv2.COLOR_BGR2RGB)
            img_pil = Image.fromarray(frame_rgb)
            img_tk = ImageTk.PhotoImage(image=img_pil)
            
            self.lbl_video.img_tk = img_tk
            self.lbl_video.configure(image=img_tk)
            
            if valor_qr and not self.cooldown_escaner:
                self.cooldown_escaner = True
                self.leyendo = False
                
                self.procesar_lectura_qr(valor_qr)
                
                self.leyendo = True
                self.actualizar_frame()
                
                self.root.after(2500, self.resetear_cooldown)
                return 
                
        self.root.after(15, self.actualizar_frame)

    def resetear_cooldown(self):
        """
        Desbloquea el lector de la cámara permitiendo detectar códigos QR de nuevo.
        
        Esta función es invocada de manera asíncrona tras un retraso establecido (2.5 segundos)
        para evitar múltiples lecturas continuas del mismo código QR.
        """
        self.cooldown_escaner = False

    def registrar_asistente_en_excel(self, datos_invitado, es_manual=False):
        """
        Registra la asistencia del usuario actualizando el archivo de registros 'response.xlsx'.
        
        Carga el archivo Excel de respuestas y localiza el contacto mediante su correo electrónico.
        Si el registro ya existe, actualiza los datos y suma uno al contador de escaneos (si es
        un registro QR). Si el asistente no existe en respuestas, lo añade al final del archivo.
        
        Args:
            datos_invitado (dict): Datos del asistente (ID, Nombre, Apellidos, Empresa, Correo).
            es_manual (bool): Si es True, fija la columna de escaneos en 0; si es False, la incrementa en 1.
        """
        archivo_resp = ARCHIVO_RESPUESTAS
        
        if os.path.exists(archivo_resp):
            try:
                wb = openpyxl.load_workbook(archivo_resp)
                sheet = wb.active
            except Exception:
                wb = openpyxl.Workbook()
                sheet = wb.active
                sheet.title = "Respuestas"
                sheet.append(["Numero", "Nombre", "Apellidos", "Empresa", "Correo", "Escaneos"])
        else:
            wb = openpyxl.Workbook()
            sheet = wb.active
            sheet.title = "Respuestas"
            sheet.append(["Numero", "Nombre", "Apellidos", "Empresa", "Correo", "Escaneos"])
        
        filas = list(sheet.iter_rows(values_only=False))
        headers = [str(cell.value).strip() if cell.value is not None else "" for cell in filas[0]]
        
        col_num = 0
        col_nom = 1
        col_ape = 2
        col_emp = 3
        col_cor = 4
        col_esc = 5
        
        for idx, h in enumerate(headers):
            if h == "Numero": col_num = idx
            elif h == "Nombre": col_nom = idx
            elif h == "Apellidos": col_ape = idx
            elif h == "Empresa": col_emp = idx
            elif h == "Correo": col_cor = idx
            elif h == "Escaneos": col_esc = idx

        encontrado_en_resp = False
        correo_buscar = datos_invitado["Correo"].lower().strip()
        
        for row_idx in range(1, len(filas)):
            row = filas[row_idx]
            if len(row) > max(col_num, col_nom, col_ape, col_emp, col_cor, col_esc):
                celda_correo = row[col_cor]
                val_correo = str(celda_correo.value).strip().lower() if celda_correo.value is not None else ""                                                                                                                                                                                                                                                      
                
                
                if val_correo == correo_buscar:
                    encontrado_en_resp = True
                    row[col_num].value = datos_invitado["Numero"]
                    row[col_nom].value = datos_invitado["Nombre"]
                    row[col_ape].value = datos_invitado["Apellidos"]
                    row[col_emp].value = datos_invitado["Empresa"]
                    
                    celda_escaneos = row[col_esc]
                    if es_manual:
                        celda_escaneos.value = 0
                    else:
                        try:
                            escaneos_act = int(celda_escaneos.value) if celda_escaneos.value is not None else 0
                        except ValueError:
                            escaneos_act = 0
                        celda_escaneos.value = escaneos_act + 1
                    break
        
        if not encontrado_en_resp:
            escaneos_val = 0 if es_manual else 1
            sheet.append([
                datos_invitado["Numero"],
                datos_invitado["Nombre"],
                datos_invitado["Apellidos"],
                datos_invitado["Empresa"],
                datos_invitado["Correo"],
                escaneos_val
            ])
            
        wb.save(archivo_resp)

    def procesar_lectura_qr(self, valor_qr):
        """
        Valida el hash decodificado del código QR escaneado frente a la base de datos activa.
        
        Calcula el hash SHA-256 de los correos de la base activa y compara los primeros 15 caracteres
        con el código leído. Si coincide, muestra los datos en un diálogo emergente de confirmación
        y registra la asistencia del asistente de forma automática en el Excel de respuestas.
        
        Args:
            valor_qr (str): Código extraído tras la decodificación del QR.
        """
        encontrado = False
        datos_invitado = None
        
        if os.path.exists(self.ruta_bd_actual):
            try:
                contactos = self.leer_contactos_de_ruta(self.ruta_bd_actual)
                for c in contactos:
                    correo = c.get("Correo", "").lower().strip()
                    hash_correo = hashlib.sha256(correo.encode('utf-8')).hexdigest()[:15]
                    if hash_correo == str(valor_qr):
                        encontrado = True
                        datos_invitado = {
                            "Numero": c.get("N", ""),
                            "Nombre": c.get("Nombre", ""),
                            "Apellidos": c.get("Apellido", ""),
                            "Empresa": c.get("Empresa", ""),
                            "Correo": c.get("Correo", "")
                        }
                        break
            except Exception as e:
                print("Error en procesar_lectura_qr leyendo archivo:", e)
                        
        if encontrado:
            msg = f"Asistente detectado:\n\nNúmero: {datos_invitado['Numero']}\nNombre: {datos_invitado['Nombre']}\nApellidos: {datos_invitado['Apellidos']}\nEmpresa: {datos_invitado['Empresa']}"
            messagebox.showinfo("¡Lectura Correcta!", msg)
            
            try:
                self.registrar_asistente_en_excel(datos_invitado, es_manual=False)
            except Exception as e:
                messagebox.showerror("Error de guardado", f"No se pudo guardar en {ARCHIVO_RESPUESTAS}:\n{e}")
        else:
            messagebox.showwarning("QR Desconocido", f"Este QR no coincide con nadie en la base de datos actual ({self.nombre_bd_actual}).")

    def montar_registro_manual(self):
        """
        Configura y posiciona los campos del formulario de registro manual de asistencia.
        
        Añade las entradas de texto (Nombre, Apellidos, Cargo, Empresa, Correo) organizadas en una
        rejilla grid y los botones correspondientes para realizar el registro manual o limpiar campos.
        """
        frame = ttk.LabelFrame(self.tab_registro_manual, text="Registrar Asistente de forma Manual", padding=[20, 15])
        frame.pack(padx=25, pady=20, fill="both", expand=True)
        
        frame.columnconfigure(1, weight=1)
        
        ttk.Label(frame, text="Nombre:").grid(row=0, column=0, pady=6, padx=10, sticky="e")
        self.reg_nombre = ttk.Entry(frame, width=40)
        self.reg_nombre.grid(row=0, column=1, pady=6, padx=10, sticky="ew")

        ttk.Label(frame, text="Apellidos:").grid(row=1, column=0, pady=6, padx=10, sticky="e")
        self.reg_apellidos = ttk.Entry(frame, width=40)
        self.reg_apellidos.grid(row=1, column=1, pady=6, padx=10, sticky="ew")

        ttk.Label(frame, text="Cargo (Opcional):").grid(row=2, column=0, pady=6, padx=10, sticky="e")
        self.reg_cargo = ttk.Entry(frame, width=40)
        self.reg_cargo.grid(row=2, column=1, pady=6, padx=10, sticky="ew")

        ttk.Label(frame, text="Empresa:").grid(row=3, column=0, pady=6, padx=10, sticky="e")
        self.reg_empresa = ttk.Entry(frame, width=40)
        self.reg_empresa.grid(row=3, column=1, pady=6, padx=10, sticky="ew")

        ttk.Label(frame, text="Correo:").grid(row=4, column=0, pady=6, padx=10, sticky="e")
        self.reg_correo = ttk.Entry(frame, width=40)
        self.reg_correo.grid(row=4, column=1, pady=6, padx=10, sticky="ew") 
        
        frame_btn = ttk.Frame(self.tab_registro_manual)
        frame_btn.pack(pady=20)
        
        btn_registrar = ttk.Button(frame_btn, text="Registrar Asistente", command=self.registrar_manual_asistente)
        btn_registrar.pack(side="left", padx=10)
        
        btn_limpiar = ttk.Button(frame_btn, text="Limpiar Campos", command=self.limpiar_campos_registro, style="Secondary.TButton")
        btn_limpiar.pack(side="left", padx=10)

    def registrar_manual_asistente(self):
        """
        Extrae, valida y guarda los datos de una entrada registrada de forma manual.
        
        Realiza comprobaciones de validez de campos y del formato del correo electrónico.
        Intenta buscar el ID/Número de invitación del contacto en la base activa y en el maestro global.
        Si no es hallado, registra la entrada con ID provisional '0' en el Excel de respuestas.
        """
        nombre = self.reg_nombre.get().strip()
        apellidos = self.reg_apellidos.get().strip()
        cargo = self.reg_cargo.get().strip()
        empresa = self.reg_empresa.get().strip()
        correo = self.reg_correo.get().strip()

        if not nombre or not apellidos or not correo or not empresa:
            messagebox.showwarning("Error Formulario", "Por favor, rellene Nombre, Apellidos, Empresa y Correo.")
            return

        if "@" not in correo or "." not in correo:
            messagebox.showwarning("Error Formulario", "Por favor, introduzca un correo electrónico válido.")
            return

        numero = "0"
        if os.path.exists(self.ruta_bd_actual):
            try:
                contactos = self.leer_contactos_de_ruta(self.ruta_bd_actual)
                for c in contactos:
                    if c.get("Correo", "").lower().strip() == correo.lower().strip():
                        numero = c.get("N", "0")
                        break
            except Exception as e:
                print("Error leyendo archivo activo en registrar_manual_asistente:", e)
                
        if numero == "0" and self.ruta_bd_actual != ARCHIVO_EMAILS and os.path.exists(ARCHIVO_EMAILS):
            try:
                contactos_maestros = self.leer_contactos_de_ruta(ARCHIVO_EMAILS)
                for c in contactos_maestros:
                    if c.get("Correo", "").lower().strip() == correo.lower().strip():
                        numero = c.get("N", "0")
                        break
            except Exception as e:
                print("Error leyendo archivo maestro en registrar_manual_asistente:", e)

        datos_invitado = {
            "Numero": numero,
            "Nombre": nombre,
            "Apellidos": apellidos,
            "Empresa": empresa,
            "Correo": correo
        }
        
        try:
            self.registrar_asistente_en_excel(datos_invitado, es_manual=True)
            messagebox.showinfo("Registro Exitoso", f"Asistente {nombre} {apellidos} registrado y fichado con éxito.")
            self.limpiar_campos_registro()
        except Exception as e:
            messagebox.showerror("Error de registro", f"Se guardó en base de datos pero no se pudo registrar asistencia:\n{e}")

    def limpiar_campos_registro(self):
        """
        Borra los textos del formulario de registro de entrada manual.
        """
        self.reg_nombre.delete(0, tk.END)
        self.reg_apellidos.delete(0, tk.END)
        self.reg_cargo.delete(0, tk.END)
        self.reg_empresa.delete(0, tk.END)
        self.reg_correo.delete(0, tk.END)

    def montar_justificante(self):
        """
        Configura los controles y etiquetas para el formulario de solicitudes de justificantes.
        
        Estructura campos de texto para capturar los datos (Nombre, Apellidos, Empresa/Escuela, Correo)
        y los botones para guardar la solicitud a un archivo Excel específico o limpiar el formulario.
        """
        lbl_titulo = ttk.Label(self.tab_justificante, text="Justificantes", font=("Segoe UI", 24, "bold"), foreground="#2563EB")
        lbl_titulo.pack(pady=20)
        
        frame = ttk.LabelFrame(self.tab_justificante, text="Solicitud de Justificante", padding=[20, 15])
        frame.pack(padx=25, pady=10, fill="both", expand=True)
        
        frame.columnconfigure(1, weight=1)
        
        ttk.Label(frame, text="Nombre:").grid(row=0, column=0, pady=6, padx=10, sticky="e")
        self.just_nombre = ttk.Entry(frame, width=40)
        self.just_nombre.grid(row=0, column=1, pady=6, padx=10, sticky="ew")

        ttk.Label(frame, text="Apellidos:").grid(row=1, column=0, pady=6, padx=10, sticky="e")
        self.just_apellidos = ttk.Entry(frame, width=40)
        self.just_apellidos.grid(row=1, column=1, pady=6, padx=10, sticky="ew")

        ttk.Label(frame, text="Empresa/Escuela:").grid(row=2, column=0, pady=6, padx=10, sticky="e")
        self.just_empresa = ttk.Entry(frame, width=40)
        self.just_empresa.grid(row=2, column=1, pady=6, padx=10, sticky="ew")

        ttk.Label(frame, text="Email:").grid(row=3, column=0, pady=6, padx=10, sticky="e")
        self.just_email = ttk.Entry(frame, width=40)
        self.just_email.grid(row=3, column=1, pady=6, padx=10, sticky="ew") 
        
        frame_btn = ttk.Frame(self.tab_justificante)
        frame_btn.pack(pady=20)
        
        btn_guardar = ttk.Button(frame_btn, text="Guardar en el Excel", command=self.guardar_justificante)
        btn_guardar.pack(side="left", padx=10)
        
        btn_limpiar = ttk.Button(frame_btn, text="Limpiar Campos", command=self.limpiar_campos_justificante, style="Secondary.TButton")
        btn_limpiar.pack(side="left", padx=10)

    def guardar_justificante(self):
        """
        Guarda los datos del formulario de justificantes en 'Justificantes_pendientes.xlsx'.
        
        Comprueba que todos los campos estén rellenos y contengan un correo válido. Carga el Excel
        de destino, inserta la nueva solicitud y guarda los cambios de forma síncrona en el archivo.
        """
        email = self.just_email.get().strip()
        nombre = self.just_nombre.get().strip()
        apellidos = self.just_apellidos.get().strip()
        empresa_escuela = self.just_empresa.get().strip()

        if not email or not nombre or not apellidos or not empresa_escuela:
            messagebox.showwarning("Error Formulario", "Por favor, rellene todos los campos.")
            return

        if "@" not in email or "." not in email:
            messagebox.showwarning("Error Formulario", "Por favor, introduzca un correo electrónico válido.")
            return

        archivo_just = os.path.join(SCRIPT_DIR, "Justificantes_pendientes.xlsx")
        
        try:
            if os.path.exists(archivo_just):
                wb = openpyxl.load_workbook(archivo_just)
                sheet = wb.active
            else:
                wb = openpyxl.Workbook()
                sheet = wb.active
                sheet.title = "Justificantes"
                sheet.append(["Email", "Nombre", "Apellidos", "Empresa/Escuela"])
            
            sheet.append([email, nombre, apellidos, empresa_escuela])
            wb.save(archivo_just)
            
            messagebox.showinfo("Éxito", "Justificante guardado correctamente en 'Justificantes_pendientes.xlsx'.")
            self.limpiar_campos_justificante()
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo guardar el justificante:\n{e}")

    def limpiar_campos_justificante(self):
        """
        Borra los datos de entrada del formulario de la pestaña de justificantes.
        """
        self.just_email.delete(0, tk.END)
        self.just_nombre.delete(0, tk.END)
        self.just_apellidos.delete(0, tk.END)
        self.just_empresa.delete(0, tk.END)

    def montar_pestana_copia(self):
        """
        Configura la pestaña de selección de copia carbón (CC) de correos electrónicos.
        
        Crea un contenedor con scrollbar para manejar listas largas de remitentes, un checkbox
        maestro para marcar/desmarcar todos a la vez, y puebla las opciones leyendo el archivo 'ini.xlsx'.
        """
        lbl_info = ttk.Label(self.tab_copia, text="Seleccione los usuarios a poner en copia (CC) en los correos enviados:", style="Subtitle.TLabel")
        lbl_info.pack(anchor="w", padx=20, pady=15)
        
        frame_acciones = ttk.Frame(self.tab_copia)
        frame_acciones.pack(fill="x", padx=20, pady=5)
        
        self.var_seleccionar_todos = tk.BooleanVar(value=False)
        self.chk_todos = ttk.Checkbutton(frame_acciones, text="Seleccionar todos", variable=self.var_seleccionar_todos, command=self.toggle_seleccionar_todos)
        self.chk_todos.pack(side="left")

        frame_lista_outer = ttk.Frame(self.tab_copia, style="TLabelframe")
        frame_lista_outer.pack(fill="both", expand=True, padx=20, pady=15)
        
        canvas = tk.Canvas(frame_lista_outer, borderwidth=0, highlightthickness=0, bg="#F8FAFC")
        scrollbar = ttk.Scrollbar(frame_lista_outer, orient="vertical", command=canvas.yview)
        self.frame_scrollable = ttk.Frame(canvas)
        
        self.frame_scrollable.bind(
            "<Configure>",
            lambda e: canvas.configure(
                scrollregion=canvas.bbox("all")
            )
        )
        
        canvas.create_window((0, 0), window=self.frame_scrollable, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        self.cargar_check_usuarios()

    def cargar_usuarios_ini(self):
        """
        Parsea el archivo 'ini.xlsx' y extrae el listado completo de nombres y correos configurados.
        
        Retorna:
            list of tuple: Lista de elementos de tipo (Nombre, Correo) de los usuarios disponibles.
        """
        usuarios_ini = []
        archivo_ini = os.path.join(SCRIPT_DIR, "ini.xlsx")
        if os.path.exists(archivo_ini):
            try:
                wb = openpyxl.load_workbook(archivo_ini)
                sheet = wb.active
                rows = list(sheet.iter_rows(values_only=True))
                if len(rows) > 1:
                    headers = [str(h).strip().lower() if h else "" for h in rows[0]]
                    col_nombre = None
                    col_correo = None
                    for idx, header in enumerate(headers):
                        if "nombre" in header:
                            col_nombre = idx
                        elif "correo" in header or "email" in header:
                            col_correo = idx
                    
                    if col_nombre is not None and col_correo is not None:
                        for row in rows[1:]:
                            max_col = max(col_nombre, col_correo)
                            if len(row) > max_col:
                                name = str(row[col_nombre]).strip() if row[col_nombre] is not None else ""
                                email = str(row[col_correo]).strip() if row[col_correo] is not None else ""
                                if name and email:
                                    usuarios_ini.append((name, email))
            except Exception as e:
                print("Error cargando usuarios en pestaña Copia:", e)
        return usuarios_ini

    def cargar_check_usuarios(self):
        """
        Genera y actualiza la lista visual de casillas de verificación para copia CC.
        
        Filtra y omite al usuario activo de la sesión actual (remitente) para que no se ponga
        en copia a sí mismo en los correos y asocia una variable booleana a cada control dinámico.
        """
        for widget in self.frame_scrollable.winfo_children():
            widget.destroy()
            
        self.lista_checkbox_vars.clear()
        
        usuarios = self.cargar_usuarios_ini()
        if not usuarios:
            lbl_vacio = ttk.Label(self.frame_scrollable, text="No se encontraron usuarios en 'ini.xlsx'.", font=("", 10, "italic"))
            lbl_vacio.pack(padx=10, pady=10)
            return
            
        remitente_lower = self.email_remitente.lower().strip() if self.email_remitente else ""
        
        for name, email in usuarios:
            email_lower = email.lower().strip() if email else ""
            if email_lower == remitente_lower:
                continue
                
            var = tk.BooleanVar(value=False)
            self.lista_checkbox_vars[email] = var
            
            frame_row = ttk.Frame(self.frame_scrollable)
            frame_row.pack(fill="x", anchor="w", pady=3, padx=10)
            
            chk = ttk.Checkbutton(frame_row, text=f"{name} ({email})", variable=var)
            chk.pack(side="left")

    def toggle_seleccionar_todos(self):
        """
        Marca o desmarca todos los checkbuttons de la lista de copia (CC).
        
        Establece el estado de todas las variables booleanas asociadas al valor actual del
        checkbox maestro 'Seleccionar todos'.
        """
        val = self.var_seleccionar_todos.get()
        for var in self.lista_checkbox_vars.values():
            var.set(val)

    def obtener_emails_cc(self):
        """
        Devuelve la lista de correos electrónicos de copia (CC) que han sido seleccionados.
        
        Recorre las variables de control de los checkbuttons de la pestaña Copia y extrae las
        direcciones de correo que se encuentran marcadas con valor True.
        
        Returns:
            list of str: Direcciones de correo electrónico en copia.
        """
        emails_cc = []
        for email, var in self.lista_checkbox_vars.items():
            if var.get():
                emails_cc.append(email)
        return emails_cc

    def cargar_plantilla_usuario(self):
        """
        Carga el asunto, cuerpo y firma de correo guardados para el remitente activo.
        
        Busca en el archivo JSON de configuración ('plantilla_email.json') la plantilla configurada
        bajo la clave de correo del usuario activo (normalizada en minúsculas) y actualiza los
        editores de formulario correspondientes (entry_asunto, text_cuerpo y text_firma).
        Si no existe plantilla previa para dicho usuario, carga textos y firma vacía por defecto.
        """
        asunto_defecto = "Tu Invitación al Congreso"
        cuerpo_defecto = "Adjuntamos tu código QR de acceso."
        firma_defecto = ""

        if os.path.exists(ARCHIVO_PLANTILLA) and self.email_remitente:
            try:
                with open(ARCHIVO_PLANTILLA, "r", encoding="utf-8") as f:
                    datos_totales = json.load(f)
                    user_key = self.email_remitente.lower().strip()
                    if user_key in datos_totales:
                        datos_user = datos_totales[user_key]
                        asunto_defecto = datos_user.get("asunto", asunto_defecto)
                        cuerpo_defecto = datos_user.get("cuerpo", cuerpo_defecto)
                        firma_defecto = datos_user.get("firma", firma_defecto)
                    elif "asunto" in datos_totales and "cuerpo" in datos_totales:
                        asunto_defecto = datos_totales.get("asunto", asunto_defecto)
                        cuerpo_defecto = datos_totales.get("cuerpo", cuerpo_defecto)
                        firma_defecto = datos_totales.get("firma", firma_defecto)
            except Exception as e:
                print("Error al cargar plantilla por usuario:", e)

        if hasattr(self, 'entry_asunto') and self.entry_asunto.winfo_exists():
            self.entry_asunto.delete(0, tk.END)
            self.entry_asunto.insert(0, asunto_defecto)
            
        if hasattr(self, 'text_cuerpo') and self.text_cuerpo.winfo_exists():
            self.text_cuerpo.delete("1.0", tk.END)
            self.text_cuerpo.insert("1.0", cuerpo_defecto)

        if hasattr(self, 'text_firma') and self.text_firma.winfo_exists():
            self.text_firma.delete("1.0", tk.END)
            self.text_firma.insert("1.0", firma_defecto)

    def guardar_plantilla_actual(self):
        """
        Guarda los textos de asunto, cuerpo y firma actuales para el remitente activo en 'plantilla_email.json'.
        
        Serializa la información de los cuadros de texto del formulario y la guarda asociada al correo
        único del usuario actual. Esto evita sobrescribir las plantillas personalizadas de otros remitentes
        que utilicen la misma aplicación.
        """
        asunto = self.entry_asunto.get()
        cuerpo = self.text_cuerpo.get("1.0", tk.END).strip()
        firma = self.text_firma.get("1.0", tk.END).strip() if hasattr(self, 'text_firma') else ""
        try:
            datos_totales = {}
            if os.path.exists(ARCHIVO_PLANTILLA):
                try:
                    with open(ARCHIVO_PLANTILLA, "r", encoding="utf-8") as f:
                        datos_totales = json.load(f)
                        if "asunto" in datos_totales and "cuerpo" in datos_totales:
                            datos_totales = {}
                except Exception:
                    pass
            
            if self.email_remitente:
                user_key = self.email_remitente.lower().strip()
                datos_totales[user_key] = {
                    "asunto": asunto,
                    "cuerpo": cuerpo,
                    "firma": firma
                }
                with open(ARCHIVO_PLANTILLA, "w", encoding="utf-8") as f:
                    json.dump(datos_totales, f, ensure_ascii=False, indent=4)
        except Exception as e:
            print("Error al guardar plantilla por usuario:", e)

    def guardar_plantilla_y_cerrar(self):
        """
        Guarda la plantilla actual, detiene el flujo de la cámara si estaba abierta y cierra la app.
        
        Asegura la liberación de los recursos y del hardware de captura de vídeo para evitar
        cuelgues o procesos huérfanos en el sistema operativo antes de cerrar la ventana principal.
        """
        self.guardar_plantilla_actual()
        
        self.detener_camara()
        
        self.root.destroy()

    def cambiar_de_cuenta(self):
        """
        Permite cerrar la sesión del remitente activo e iniciar sesión con otro usuario.
        
        Guarda el estado de la plantilla actual, detiene la captura de vídeo, oculta la ventana principal
        y vuelve a mostrar de forma modal el diálogo de inicio de sesión. Si el cambio se completa,
        actualiza las variables de credenciales, pie de página, plantilla y checks del panel de CC.
        """
        self.guardar_plantilla_actual()
        
        self.detener_camara()
        
        self.root.withdraw()
        
        login = VentanaLogin(self.root, es_cambio=True)
        self.root.wait_window(login.ventana)
        
        if login.email_usuario:
            self.email_remitente = login.email_usuario
            self.passwd_remitente = login.passwd_usuario
            self.host_remitente = login.host_usuario
            self.user_remitente = login.user_usuario
            
            self.lbl_usuario_activo.config(text=f"Conectado como: {self.email_remitente}")
            
            self.cargar_plantilla_usuario()
            self.cargar_check_usuarios()
            
        self.root.deiconify()


if __name__ == "__main__":
    root = tk.Tk()
    
    configurar_tema_moderno(root)
    
    root.withdraw()  

    icon_path = os.path.join(getattr(sys, '_MEIPASS', SCRIPT_DIR), "logoQr.ico")
    if os.path.exists(icon_path):
        try:
            root.iconbitmap(icon_path)
        except Exception:
            try:
                img = Image.open(icon_path)
                photo = ImageTk.PhotoImage(img)
                root.iconphoto(True, photo)
            except Exception:
                pass

    login = VentanaLogin(root)

    root.wait_window(login.ventana)

    if login.email_usuario:
        root.deiconify()
        app = AppCongresos(
            root,
            email_login=login.email_usuario,
            passwd_login=login.passwd_usuario,
            host_login=login.host_usuario,
            user_login=login.user_usuario
        )
        root.mainloop()
