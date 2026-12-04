import os
import time
import subprocess
import pandas as pd
import pyodbc
import pyautogui
from pywinauto import Application
import win32gui
import win32con
import tkinter as tk
from tkinter import ttk, messagebox
import ctypes
import sys
import threading
from queue import Queue
import pyperclip
import warnings
from pathlib import Path
from functools import lru_cache
import keyboard
from pynput import mouse
import logging
from datetime import datetime
import traceback
import win32event
import win32api
import winerror
import json
from dataclasses import dataclass
from typing import Optional, Tuple
import win32process
warnings.filterwarnings('ignore')

# ================= ROOT GLOBAL PARA TKINTER =================

_tk_root_global = None
_imagenes_referencias = []  # ← NUEVO: Evita que las imágenes se liberen de memoria

def obtener_root_tk():
    """Obtiene o crea el root global de tkinter (solo uno por proceso)"""
    global _tk_root_global
    if _tk_root_global is None or not _tk_root_global.winfo_exists():
        _tk_root_global = tk.Tk()
        _tk_root_global.withdraw()
    return _tk_root_global

# ================= CONFIGURACIÓN DE LOGGING =================
LOG_DIR = Path("logs")
LOG_DIR.mkdir(exist_ok=True)
LOG_FILE = LOG_DIR / f"nicelabel_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(LOG_FILE, encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

# ================= CONFIGURACIÓN =================
CONN_STR = (
    "DRIVER={ODBC Driver 18 for SQL Server};"
    "SERVER=10.20.10.6;"
    "DATABASE=PVLSAP;"
    "UID=NicelabelDB;"
    "PWD=Papal0apan;"
    "Encrypt=yes;"
    "TrustServerCertificate=yes;"
    "Connection Timeout=30;"
)

COLUMNA_SAP_XLS = ["Codigo SAP", "Código SAP", "SAP Code", "CODIGO SAP", "NUMERO SAP"]
NICE_LABEL_PRINT = r"C:\Program Files\NiceLabel\NiceLabel 10\bin.net\NiceLabelPrint.exe"

# ===== NUEVAS CONFIGURACIONES DE LÍMITES =====
MAX_ETIQUETAS_POR_LOTE = 60
MIN_ETIQUETAS_POR_LOTE = 1
LIMITE_DIARIO_ETIQUETAS = None
LIMITE_SEMANAL_ETIQUETAS = None

# ===== COORDENADAS =====
COORD_X = 230
COORD_Y = 1007
COORD_X_ALBARAN = 1350
COORD_Y_ALBARAN = 1007

# ===== TIEMPOS DE BLOQUEO =====
TIEMPO_CARGA_NICELABEL = 25 #¡¡¡¡¡¡¡¡   CAMBIAR A 60 !!!!!!!!!!
TIEMPO_BLOQUEO_ESCRITURA = 1.5
TIEMPO_BLOQUEO_TAB = 1.0
TIEMPO_BLOQUEO_ENTER = 1.0

pyautogui.FAILSAFE = False
pyautogui.PAUSE = 0.3

# ================= CONFIGURACIÓN DE RUTAS EXCLUIDAS Y PROTEGIDAS (DESDE JSON) =================
def obtener_ruta_base():
    """Obtiene la ruta donde está el ejecutable o script"""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    else:
        return os.path.dirname(os.path.abspath(__file__))

# Variables globales para configuración
CARPETAS_EXCLUIDAS = []
RUTAS_COMPLETAS_EXCLUIDAS = []
MOSTRAR_ADVERTENCIA_RUTA_EXCLUIDA = True

# ===== PROTECCIÓN CON CONTRASEÑA =====
RUTAS_PROTEGIDAS = set()            # Lista negra (modo clásico)
RUTAS_SIN_CONTRASENA = set()        # ← NUEVO: lista blanca
PROTEGER_TODAS_POR_DEFECTO = False  # ← NUEVO: flag principal
CONTRASENA_PROTECCION = None
MAX_INTENTOS_CONTRASENA = 3
MENSAJE_BLOQUEO_PROTECCION = "RUTA PROTEGIDA"

# ===== Configuración de tipo de etiqueta permitida =====
ALBARAN_PERMITIDO = 0          # 1 = AZUL, 0 = BLANCA
COLOR_PERMITIDO = "BLANCA"
COLOR_BLOQUEADO = "AZUL1064|"

CONFIG_VENTANA_BLOQUEADA = {
    "titulo": "ETIQUETA NO PERMITIDA EN ESTA ESTACIÓN",
    "color_borde": "#FF5252",
    "grosor_borde": 3,
    "imagen_azul": "imagenes/rollo_azul.png",
    "imagen_blanca": "imagenes/rollo_blanco.png",
    "icono_incorrecto": "imagenes/icono_x.png",
    "icono_correcto": "imagenes/icono_check.png",
    "ancho_rollo": 130,
    "alto_rollo": 110,
    "ancho_icono": 50,
    "alto_icono": 50
}

def cargar_configuracion_completa():
    global CARPETAS_EXCLUIDAS, RUTAS_COMPLETAS_EXCLUIDAS, MOSTRAR_ADVERTENCIA_RUTA_EXCLUIDA
    global RUTAS_PROTEGIDAS, CONTRASENA_PROTECCION, MAX_INTENTOS_CONTRASENA, MENSAJE_BLOQUEO_PROTECCION
    global ALBARAN_PERMITIDO, COLOR_PERMITIDO, COLOR_BLOQUEADO
    global RUTAS_SIN_CONTRASENA, PROTEGER_TODAS_POR_DEFECTO   # ← NUEVO

    ruta_base = obtener_ruta_base()
    json_path = os.path.join(ruta_base, "configuracion.json")

    config_default = {
        "carpetas_excluidas": [],
        "rutas_completas_excluidas": [],
        "mostrar_advertencia": True,
        "tipo_etiqueta_permitido": {
            "albaran_permitido": 1,
            "color_permitido": "AZUL",
            "color_bloqueado": "BLANCA"
        },
        "rutas_protegidas": {
            "proteger_todas_por_defecto": False,      # ← NUEVO
            "contraseña": "Admin123",
            "max_intentos": 3,
            "mensaje_bloqueo": "ACCESO DENEGADO - RUTA PROTEGIDA",
            "rutas": [],
            "rutas_sin_contrasena": []                # ← NUEVO
        }
    }

    if os.path.exists(json_path):
        try:
            with open(json_path, 'r', encoding='utf-8') as f:
                data = json.load(f)

            print(f"✅ Configuración cargada desde: {json_path}")

            CARPETAS_EXCLUIDAS = data.get("carpetas_excluidas", config_default["carpetas_excluidas"])
            RUTAS_COMPLETAS_EXCLUIDAS = data.get("rutas_completas_excluidas", config_default["rutas_completas_excluidas"])
            MOSTRAR_ADVERTENCIA_RUTA_EXCLUIDA = data.get("mostrar_advertencia", True)

            tipo_etiqueta = data.get("tipo_etiqueta_permitido", config_default["tipo_etiqueta_permitido"])
            ALBARAN_PERMITIDO = tipo_etiqueta.get("albaran_permitido", 1)
            COLOR_PERMITIDO = tipo_etiqueta.get("color_permitido", "AZUL")
            COLOR_BLOQUEADO = tipo_etiqueta.get("color_bloqueado", "BLANCA")

            rutas_protegidas_config = data.get("rutas_protegidas", config_default["rutas_protegidas"])
            CONTRASENA_PROTECCION = rutas_protegidas_config.get("contraseña", "Admin123")
            MAX_INTENTOS_CONTRASENA = rutas_protegidas_config.get("max_intentos", 3)
            MENSAJE_BLOQUEO_PROTECCION = rutas_protegidas_config.get("mensaje_bloqueo", "ACCESO DENEGADO - RUTA PROTEGIDA")

            rutas_lista = rutas_protegidas_config.get("rutas", [])
            RUTAS_PROTEGIDAS = set([ruta.lower().replace('\\', '/') for ruta in rutas_lista])

            # ← NUEVO: protección total + lista blanca
            PROTEGER_TODAS_POR_DEFECTO = rutas_protegidas_config.get("proteger_todas_por_defecto", False)
            rutas_libres_lista = rutas_protegidas_config.get("rutas_sin_contrasena", [])
            RUTAS_SIN_CONTRASENA = set([ruta.lower().replace('\\', '/') for ruta in rutas_libres_lista])

            print(f"✅ Configuración cargada:")
            print(f"   • Carpetas excluidas: {len(CARPETAS_EXCLUIDAS)}")
            print(f"   • Rutas completas excluidas: {len(RUTAS_COMPLETAS_EXCLUIDAS)}")
            print(f"   • Rutas protegidas (lista negra): {len(RUTAS_PROTEGIDAS)}")
            print(f"   • Máx intentos contraseña: {MAX_INTENTOS_CONTRASENA}")
            print(f"   • 🔐 Proteger TODAS por defecto: {PROTEGER_TODAS_POR_DEFECTO}")   # ← NUEVO
            print(f"   • ✅ Rutas sin contraseña: {len(RUTAS_SIN_CONTRASENA)}")         # ← NUEVO
            print(f"   • 🎨 ALBARAN PERMITIDO: {ALBARAN_PERMITIDO} ({COLOR_PERMITIDO})")
            print(f"   • 🚫 ALBARAN BLOQUEADO: {1 - ALBARAN_PERMITIDO} ({COLOR_BLOQUEADO})")
            return

        except Exception as e:
            print(f"⚠️ Error cargando configuracion.json: {e}")
            print(f"   Usando valores por defecto")
    else:
        try:
            with open(json_path, 'w', encoding='utf-8') as f:
                json.dump(config_default, f, indent=4, ensure_ascii=False)
            print(f"✅ Archivo 'configuracion.json' creado en: {json_path}")
        except Exception as e:
            print(f"⚠️ No se pudo crear archivo de configuración: {e}")

    CARPETAS_EXCLUIDAS = config_default["carpetas_excluidas"]
    RUTAS_COMPLETAS_EXCLUIDAS = config_default["rutas_completas_excluidas"]
    MOSTRAR_ADVERTENCIA_RUTA_EXCLUIDA = config_default["mostrar_advertencia"]

    tipo_etiqueta_default = config_default["tipo_etiqueta_permitido"]
    ALBARAN_PERMITIDO = tipo_etiqueta_default["albaran_permitido"]
    COLOR_PERMITIDO = tipo_etiqueta_default["color_permitido"]
    COLOR_BLOQUEADO = tipo_etiqueta_default["color_bloqueado"]

    rutas_protegidas_default = config_default["rutas_protegidas"]
    CONTRASENA_PROTECCION = rutas_protegidas_default["contraseña"]
    MAX_INTENTOS_CONTRASENA = rutas_protegidas_default["max_intentos"]
    MENSAJE_BLOQUEO_PROTECCION = rutas_protegidas_default["mensaje_bloqueo"]
    RUTAS_PROTEGIDAS = set()
    PROTEGER_TODAS_POR_DEFECTO = False      # ← NUEVO
    RUTAS_SIN_CONTRASENA = set()            # ← NUEVO

# Función modificada para verificar rutas excluidas
def es_ruta_excluida(ruta_base):
    """
    Verifica si una ruta está en la lista de exclusión.
    Retorna (bool, str) - (está_excluida, razón)
    """
    if not ruta_base:
        return False, ""

    ruta_normalizada = str(ruta_base).lower().replace('\\', '/')

    for ruta_excluida in RUTAS_COMPLETAS_EXCLUIDAS:
        ruta_excluida_norm = str(ruta_excluida).lower().replace('\\', '/')

        if ruta_normalizada == ruta_excluida_norm or ruta_normalizada.startswith(ruta_excluida_norm + '/'):
            return True, f"La ruta está excluida: {ruta_excluida}"

    partes_ruta = ruta_normalizada.split('/')
    for carpeta_excluida in CARPETAS_EXCLUIDAS:
        carpeta_excluida_norm = carpeta_excluida.lower()
        if carpeta_excluida_norm in partes_ruta:
            return True, f"La carpeta '{carpeta_excluida}' está en la lista de exclusión"

    return False, ""

# ================= FUNCIÓN MODIFICADA: es_ruta_protegida =================
def es_ruta_protegida(ruta_base):
    """
    Verifica si una ruta requiere contraseña.

    - Si PROTEGER_TODAS_POR_DEFECTO = False → solo las rutas en RUTAS_PROTEGIDAS
    - Si PROTEGER_TODAS_POR_DEFECTO = True  → TODAS, excepto las de RUTAS_SIN_CONTRASENA
    """
    if not ruta_base:
        return False

    ruta_normalizada = str(ruta_base).lower().replace('\\', '/')

    # ===== MODO PROTECCIÓN TOTAL =====
    if PROTEGER_TODAS_POR_DEFECTO:
        # 1. ¿Está en la lista blanca? → NO pide contraseña
        for ruta_libre in RUTAS_SIN_CONTRASENA:
            if ruta_normalizada == ruta_libre or ruta_normalizada.startswith(ruta_libre + '/'):
                logger.info(f"Ruta en lista blanca (sin contraseña): {ruta_base}")
                return False
        # 2. Todo lo demás pide contraseña
        return True

    # ===== MODO LISTA NEGRA (comportamiento original) =====
    if not RUTAS_PROTEGIDAS:
        return False

    for ruta_protegida in RUTAS_PROTEGIDAS:
        if ruta_normalizada == ruta_protegida or ruta_normalizada.startswith(ruta_protegida + '/'):
            return True

    return False

# NUEVA FUNCIÓN: Solicitar contraseña con ventana de diálogo
def solicitar_contraseña(ruta, intento_actual=1, max_intentos=3):
    """
    Muestra una ventana para solicitar contraseña
    Retorna: True si contraseña correcta, False si no
    """
    resultado = {"correcto": False, "cancelado": False}

    root = tk.Tk()
    root.withdraw()

    ventana = tk.Toplevel(root)
    ventana.geometry("600x450")
    ventana.configure(bg=COLORES["fondo_principal"])
    ventana.resizable(False, False)
    ventana.attributes('-topmost', True)
    ventana.overrideredirect(True)

    ventana.update_idletasks()
    x = (ventana.winfo_screenwidth() // 2) - 275
    y = (ventana.winfo_screenheight() // 2) - 175
    ventana.geometry(f"+{x}+{y}")

    marco = tk.Frame(
        ventana,
        bg=COLORES["fondo_secundario"],
        bd=3,
        relief="groove"
    )
    marco.pack(fill="both", expand=True, padx=20, pady=20)

    tk.Label(
        marco,
        text="🔒 ETIQUETAS PROTEGIDAS",
        bg=COLORES["fondo_secundario"],
        fg=COLORES["acento_rojo"],
        font=("Arial", 20, "bold"),
        pady=10
    ).pack()

    tk.Label(
        marco,
        text=f"📂 ETIQUETAS DE CONTENEDOR:",
        bg=COLORES["fondo_secundario"],
        fg=COLORES["acento_amarillo"],
        font=("Arial", 12, "bold")
    ).pack(pady=(10, 0))

    ruta_mostrar = ruta
    if len(ruta_mostrar) > 60:
        ruta_mostrar = "..." + ruta_mostrar[-57:]

    tk.Label(
        marco,
        text="CLIENTES",
        bg=COLORES["fondo_terciario"],
        fg=COLORES["info"],
        font=("Consolas", 25),
        wraplength=450,
        pady=8,
        padx=10
    ).pack(fill="x", padx=20, pady=5)

    tk.Label(
        marco,
        text=f"⚠️ Estas Etiquetas requieren contraseña para acceder",
        bg=COLORES["fondo_secundario"],
        fg=COLORES["alerta"],
        font=("Arial", 12, "bold"),
        pady=5
    ).pack()

    frame_pass = tk.Frame(marco, bg=COLORES["fondo_secundario"])
    frame_pass.pack(pady=20)

    tk.Label(
        frame_pass,
        text="🔐 CONTRASEÑA:",
        bg=COLORES["fondo_secundario"],
        fg=COLORES["texto_claro"],
        font=("Arial", 14, "bold")
    ).pack(side="left", padx=10)

    entry_pass = tk.Entry(
        frame_pass,
        font=("Consolas", 16),
        show="•",
        width=20,
        bd=2
    )
    entry_pass.pack(side="left", padx=10)
    entry_pass.focus_set()

    lbl_error = tk.Label(
        marco,
        text="",
        bg=COLORES["fondo_secundario"],
        fg=COLORES["error"],
        font=("Arial", 11, "bold"),
        wraplength=450
    )
    lbl_error.pack(pady=5)

    def verificar():
        contraseña = entry_pass.get().strip()

        if contraseña == CONTRASENA_PROTECCION:
            resultado["correcto"] = True
            ventana.destroy()
        else:
            lbl_error.config(text="❌ CONTRASEÑA INCORRECTA")
            entry_pass.delete(0, tk.END)
            entry_pass.focus_set()

    def cancelar():
        resultado["correcto"] = False
        resultado["cancelado"] = True
        ventana.destroy()

    frame_btn = tk.Frame(marco, bg=COLORES["fondo_secundario"])
    frame_btn.pack(pady=20)

    tk.Button(
        frame_btn,
        text="✅ VERIFICAR",
        bg=COLORES["acento_verde"],
        fg="white",
        font=("Arial", 14, "bold"),
        width=12,
        command=verificar
    ).pack(side="left", padx=10)

    tk.Button(
        frame_btn,
        text="❌ CANCELAR",
        bg=COLORES["acento_rojo"],
        fg="white",
        font=("Arial", 14, "bold"),
        width=12,
        command=cancelar
    ).pack(side="right", padx=10)

    ventana.bind("<Return>", lambda e: verificar())
    ventana.bind("<Escape>", lambda e: cancelar())
    ventana.protocol("WM_DELETE_WINDOW", cancelar)

    ventana.after(300, lambda: centrar_cursor_en_ventana(ventana))

    ventana.grab_set()
    ventana.focus_set()
    root.wait_window(ventana)
    root.destroy()

    return resultado["correcto"], resultado["cancelado"]

# NUEVA FUNCIÓN: Validar ruta protegida con intentos limitados
def validar_ruta_protegida(ruta):
    """
    Valida si una ruta está protegida y solicita contraseña
    """
    if not es_ruta_protegida(ruta):
        logger.info(f"Ruta no protegida: {ruta}")
        return True

    logger.warning(f"🔒 Ruta protegida detectada: {ruta}")

    for intento in range(1, MAX_INTENTOS_CONTRASENA + 1):
        logger.info(f"Intento {intento} de {MAX_INTENTOS_CONTRASENA} para ruta protegida")
        correcta, cancelada = solicitar_contraseña(ruta, intento, MAX_INTENTOS_CONTRASENA)

        if correcta:
            logger.info(f"✅ Contraseña correcta - Acceso permitido")
            return True

        if cancelada:
            logger.warning(f"❌ Usuario canceló - Acceso denegado")
            return False

        logger.warning(f"⚠️ Contraseña incorrecta - Intento {intento} de {MAX_INTENTOS_CONTRASENA}")

        if intento == MAX_INTENTOS_CONTRASENA:
            logger.error(f"🔒 {MENSAJE_BLOQUEO_PROTECCION} - Máximos intentos alcanzados ({MAX_INTENTOS_CONTRASENA})")
            messagebox.showwarning(
                "Acceso Denegado",
                f"{MENSAJE_BLOQUEO_PROTECCION}\n\n"
                f"Ha alcanzado el máximo de {MAX_INTENTOS_CONTRASENA} intentos.\n\n"
                f"Será regresado al inicio para ingresar otra orden de producción."
            )
            return False

    return False

# ================= NUEVA FUNCIÓN: VALIDAR TIPO DE ETIQUETA =================
def validar_tipo_etiqueta(albaran_valor):
    try:
        albaran_int = int(albaran_valor)
    except (ValueError, TypeError):
        albaran_int = 0

    color_actual = "AZUL" if albaran_int == 1 else "BLANCA"

    print("\n" + "=" * 70)
    print("🎨 VALIDACIÓN DE TIPO DE ETIQUETA")
    print("=" * 70)
    print(f"   • Albaran detectado: {albaran_int}")
    print(f"   • Color de esta etiqueta: {color_actual}")
    print(f"   • Color permitido en esta estación: {COLOR_PERMITIDO} (Albaran={ALBARAN_PERMITIDO})")

    if albaran_int == ALBARAN_PERMITIDO:
        print(f"   ✅ PERMITIDO - Se puede imprimir en esta estación")
        print("=" * 70 + "\n")
        return True, f"Etiqueta {color_actual} permitida"
    else:
        print(f"   ❌ BLOQUEADO - Esta etiqueta NO se imprime aquí")
        print("=" * 70 + "\n")
        return False, f"Etiqueta {color_actual} bloqueada en esta estación"

def cargar_imagen_config(clave_config, ancho_clave, alto_clave, descripcion=""):
    try:
        from PIL import Image, ImageTk

        ruta_relativa = CONFIG_VENTANA_BLOQUEADA.get(clave_config, "")
        if not ruta_relativa:
            print(f"   ⚠️ No hay ruta para '{clave_config}'")
            return None

        ruta_base = obtener_ruta_base()
        if not os.path.isabs(ruta_relativa):
            ruta_completa = os.path.join(ruta_base, ruta_relativa)
        else:
            ruta_completa = ruta_relativa

        if not os.path.exists(ruta_completa):
            print(f"   ⚠️ Imagen no encontrada: {ruta_completa}")
            return None

        imagen = Image.open(ruta_completa).convert("RGBA")

        ancho = CONFIG_VENTANA_BLOQUEADA.get(ancho_clave, 130)
        alto = CONFIG_VENTANA_BLOQUEADA.get(alto_clave, 110)

        imagen = imagen.resize((ancho, alto), Image.LANCZOS)

        foto = ImageTk.PhotoImage(imagen)

        _imagenes_referencias.append(foto)

        print(f"   ✅ Imagen '{clave_config}' cargada: {ancho}x{alto} {descripcion}")
        return foto

    except ImportError:
        print(f"   ⚠️ PIL/Pillow no instalado. Ejecuta: pip install Pillow")
        return None
    except Exception as e:
        print(f"   ❌ Error cargando '{clave_config}': {e}")
        return None

# ================= NUEVA FUNCIÓN: MOSTRAR VENTANA DE ETIQUETA BLOQUEADA =================
def mostrar_etiqueta_bloqueada_por_color(color_etiqueta, color_permitido, aufnr, sap_material):
    root = obtener_root_tk()

    ventana = tk.Toplevel(root)
    ventana.geometry("750x620")
    ventana.configure(bg=COLORES["fondo_principal"])
    ventana.resizable(False, False)
    ventana.attributes('-topmost', True)
    ventana.overrideredirect(True)

    ventana.update_idletasks()
    x = (ventana.winfo_screenwidth() // 2) - 375
    y = (ventana.winfo_screenheight() // 2) - 310
    ventana.geometry(f"+{x}+{y}")

    color_borde = CONFIG_VENTANA_BLOQUEADA.get("color_borde", COLORES["acento_rojo"])
    grosor_borde = CONFIG_VENTANA_BLOQUEADA.get("grosor_borde", 3)

    marco = tk.Frame(
        ventana,
        bg=COLORES["fondo_secundario"],
        bd=0,
        relief="flat",
        highlightbackground=color_borde,
        highlightthickness=grosor_borde
    )
    marco.pack(fill="both", expand=True, padx=15, pady=15)

    titulo_texto = CONFIG_VENTANA_BLOQUEADA.get(
        "titulo",
        "ETIQUETA NO PERMITIDA EN ESTA ESTACIÓN"
    )

    tk.Label(
        marco,
        text=f"🚫 {titulo_texto}",
        bg=COLORES["fondo_secundario"],
        fg=COLORES["acento_rojo"],
        font=("Arial", 20, "bold"),
        pady=15,
        wraplength=680
    ).pack()

    frame_rollos = tk.Frame(marco, bg=COLORES["fondo_secundario"])
    frame_rollos.pack(pady=15)

    frame_izq = tk.Frame(frame_rollos, bg=COLORES["fondo_secundario"])
    frame_izq.pack(side="left", padx=25)

    if color_etiqueta == "AZUL":
        img_detectado = cargar_imagen_config("imagen_azul", "ancho_rollo", "alto_rollo", "(detectado)")
    else:
        img_detectado = cargar_imagen_config("imagen_blanca", "ancho_rollo", "alto_rollo", "(detectado)")

    if img_detectado:
        lbl_rollo_izq = tk.Label(
            frame_izq,
            image=img_detectado,
            bg=COLORES["fondo_secundario"]
        )
        lbl_rollo_izq.image = img_detectado
        lbl_rollo_izq.pack(side="left")
    else:
        icono_fallback = "🔵" if color_etiqueta == "AZUL" else "⚪"
        tk.Label(
            frame_izq,
            text=icono_fallback,
            bg=COLORES["fondo_secundario"],
            fg=COLORES["texto_claro"],
            font=("Arial", 60, "bold")
        ).pack(side="left")

    img_x = cargar_imagen_config("icono_incorrecto", "ancho_icono", "alto_icono", "(incorrecto)")

    if img_x:
        lbl_x = tk.Label(
            frame_izq,
            image=img_x,
            bg=COLORES["fondo_secundario"]
        )
        lbl_x.image = img_x
        lbl_x.pack(side="left", padx=10)
    else:
        tk.Label(
            frame_izq,
            text="❌",
            bg=COLORES["fondo_secundario"],
            fg=COLORES["acento_rojo"],
            font=("Arial", 40, "bold")
        ).pack(side="left", padx=10)

    frame_der = tk.Frame(frame_rollos, bg=COLORES["fondo_secundario"])
    frame_der.pack(side="left", padx=25)

    if color_permitido == "AZUL":
        img_permitido = cargar_imagen_config("imagen_azul", "ancho_rollo", "alto_rollo", "(permitido)")
    else:
        img_permitido = cargar_imagen_config("imagen_blanca", "ancho_rollo", "alto_rollo", "(permitido)")

    if img_permitido:
        lbl_rollo_der = tk.Label(
            frame_der,
            image=img_permitido,
            bg=COLORES["fondo_secundario"]
        )
        lbl_rollo_der.image = img_permitido
        lbl_rollo_der.pack(side="left")
    else:
        icono_fallback = "🔵" if color_permitido == "AZUL" else "⚪"
        tk.Label(
            frame_der,
            text=icono_fallback,
            bg=COLORES["fondo_secundario"],
            fg=COLORES["texto_claro"],
            font=("Arial", 60, "bold")
        ).pack(side="left")

    img_check = cargar_imagen_config("icono_correcto", "ancho_icono", "alto_icono", "(correcto)")

    if img_check:
        lbl_check = tk.Label(
            frame_der,
            image=img_check,
            bg=COLORES["fondo_secundario"]
        )
        lbl_check.image = img_check
        lbl_check.pack(side="left", padx=10)
    else:
        tk.Label(
            frame_der,
            text="✅",
            bg=COLORES["fondo_secundario"],
            fg=COLORES["exito"],
            font=("Arial", 40, "bold")
        ).pack(side="left", padx=10)

    tk.Label(
        marco,
        text=f"Esta etiqueta es de color: {color_etiqueta}",
        bg=COLORES["fondo_terciario"],
        fg=COLORES["acento_amarillo"],
        font=("Arial", 18, "bold"),
        pady=12,
        padx=20,
        relief="ridge",
        bd=2
    ).pack(fill="x", padx=40, pady=10)

    tk.Label(
        marco,
        text=f"Esta estación SOLO imprime etiquetas: {color_permitido}",
        bg=COLORES["fondo_terciario"],
        fg=COLORES["exito"],
        font=("Arial", 14, "bold"),
        pady=8,
        padx=20,
        relief="ridge",
        bd=2
    ).pack(fill="x", padx=40, pady=5)

    tk.Label(
        marco,
        text=f"📋 Orden: {aufnr}   |   📦 SAP: {sap_material}",
        bg=COLORES["fondo_secundario"],
        fg=COLORES["info"],
        font=("Consolas", 12, "bold"),
        pady=10
    ).pack()

    tk.Label(
        marco,
        text="⚠️  Esta etiqueta NO se imprimirá en esta estación.\n"
             "Use la estación correspondiente para este tipo de etiqueta.",
        bg=COLORES["fondo_secundario"],
        fg=COLORES["texto_claro"],
        font=("Arial", 11),
        wraplength=650,
        justify="center",
        pady=10
    ).pack()

    def cerrar():
        ventana.destroy()

    tk.Button(
        marco,
        text="🏠 REGRESAR AL INICIO",
        bg=COLORES["acento_rojo"],
        fg="white",
        font=("Arial", 14, "bold"),
        width=30,
        height=2,
        command=cerrar
    ).pack(pady=20)

    ventana.protocol("WM_DELETE_WINDOW", cerrar)
    ventana.grab_set()
    ventana.focus_set()
    root.wait_window(ventana)

# Cargar rutas excluidas al inicio
cargar_configuracion_completa()

# ================= PALETA DE COLORES =================
COLORES = {
    "fondo_principal": "#1a1a2e",
    "fondo_secundario": "#16213e",
    "fondo_terciario": "#0f3460",
    "fondo_alerta": "#4a1a2e",
    "acento_verde": "#4CAF50",
    "acento_rojo": "#FF5252",
    "acento_amarillo": "#FFC107",
    "acento_azul": "#2196F3",
    "texto_claro": "#FFFFFF",
    "texto_oscuro": "#333333",
    "borde": "#00BCD4",
    "exito": "#00E676",
    "alerta": "#FF9800",
    "error": "#F44336",
    "info": "#29B6F6"
}

# ═══════════════════════════════════════════════════════════════
# ↓↓↓ A PARTIR DE AQUÍ ES TODO TU CÓDIGO ORIGINAL SIN CAMBIOS ↓↓↓
# (SelectorOrdenesVisual, SingleInstanceController, EtiquetaLimits, BloqueadorSeparado,
#  VentanasBloqueoSimplificadas, LocationManager, ExcelSearcher, etc.)
# ═══════════════════════════════════════════════════════════════

class SelectorOrdenesVisual:
    """Selector visual de órdenes de producción con TRES paneles: Máquinas | Órdenes | Detalles"""

    def __init__(self, parent):
        self.parent = parent
        self.ventana = None
        self.orden_seleccionada = None
        self.loading_label = None
        self.machine_frame = None
        self.orders_frame = None
        self.details_frame = None
        self.machine_canvas = None
        self.orders_canvas = None
        self.details_canvas = None
        self.current_machine_orders = []
        self.columns = []
        self.current_order = None
        self.selected_machine_key = None
        self.selected_order_aufnr = None
        self.machine_cards = {}
        self.order_cards = {}

    def get_all_machines_with_orders(self):
        try:
            conn = pyodbc.connect(CONN_STR)
            cursor = conn.cursor()

            query_machines = """
            SELECT DISTINCT
                ISNULL(MachineDescription, 'SIN DESCRIPCIÓN') as MachineDescription,
                ISNULL(MACHINE, 'SIN CÓDIGO') as MACHINE
            FROM dbo.Z_ProdOrder
            WHERE MachineDescription IS NOT NULL OR MACHINE IS NOT NULL
            ORDER BY MachineDescription
            """

            cursor.execute(query_machines)
            machines = cursor.fetchall()

            query_orders = """
            WITH UbicacionesUnicas AS (
                SELECT 
                    SAPMaterialNo,
                    MAX(SerialEtiqueta) as SerialEtiqueta,
                    MAX(Cliente) as UbicacionCliente
                FROM dbo.Z_NLLocations
                GROUP BY SAPMaterialNo
            )
            SELECT 
                p.AUFNR,
                p.SAPMaterialNo,
                p.NoPartCliente,
                ISNULL(p.MachineDescription, 'SIN DESCRIPCIÓN') as MachineDescription,
                ISNULL(p.MACHINE, 'SIN CÓDIGO') as MACHINE,
                ISNULL(uu.SerialEtiqueta, '') as SerialEtiqueta,
                ISNULL(uu.UbicacionCliente, '') as UbicacionCliente,
                p.StartDate,
                p.EndDate,
                p.ReleasedQty
            FROM dbo.Z_ProdOrder p
            LEFT JOIN UbicacionesUnicas uu 
                ON LTRIM(RTRIM(uu.SAPMaterialNo)) = LTRIM(RTRIM(p.SAPMaterialNo))
            WHERE (ISNULL(p.MachineDescription, 'SIN DESCRIPCIÓN') = ? OR ISNULL(p.MACHINE, 'SIN CÓDIGO') = ?)
            ORDER BY p.AUFNR
            """

            machines_data = []
            first_order = True

            for machine in machines:
                machine_desc = machine[0] if machine[0] else 'SIN DESCRIPCIÓN'
                machine_code = machine[1] if machine[1] else 'SIN CÓDIGO'

                cursor.execute(query_orders, (machine_desc, machine_code))
                orders = cursor.fetchall()

                if orders:
                    if first_order and cursor.description:
                        self.columns = [column[0] for column in cursor.description]
                        first_order = False

                    machines_data.append({
                        'machine_description': machine_desc,
                        'machine_code': machine_code,
                        'orders': orders,
                        'total_orders': len(orders)
                    })

            conn.close()

            logger.info(f"Máquinas encontradas: {len(machines_data)}")
            total_ordenes = sum(m['total_orders'] for m in machines_data)
            logger.info(f"Total órdenes: {total_ordenes}")

            return machines_data

        except Exception as e:
            logger.error(f"Error al obtener máquinas: {e}")
            import traceback
            traceback.print_exc()
            return []

    def cargar_datos_async(self, callback):
        def worker():
            logger.info("Iniciando carga asíncrona de máquinas...")
            machines_data = self.get_all_machines_with_orders()

            if self.ventana and self.ventana.winfo_exists():
                self.ventana.after(0, lambda: callback(machines_data))
            else:
                logger.warning("La ventana ya no existe, no se puede ejecutar callback")

        thread = threading.Thread(target=worker, daemon=True)
        thread.start()
        logger.info("Hilo de carga de máquinas iniciado")

    def select_order(self, order, order_key):
        if self.selected_order_aufnr and self.selected_order_aufnr in self.order_cards:
            old_card = self.order_cards[self.selected_order_aufnr]
            old_card.config(bg=COLORES["fondo_terciario"], relief="ridge", bd=2)
            for child in old_card.winfo_children():
                if isinstance(child, (tk.Frame, tk.Label)):
                    child.config(bg=COLORES["fondo_terciario"])
                    for grandchild in child.winfo_children():
                        if isinstance(grandchild, (tk.Frame, tk.Label)):
                            grandchild.config(bg=COLORES["fondo_terciario"])

        self.selected_order_aufnr = order_key
        if order_key in self.order_cards:
            new_card = self.order_cards[order_key]
            new_card.config(bg=COLORES["acento_verde"], relief="solid", bd=3)
            for child in new_card.winfo_children():
                if isinstance(child, (tk.Frame, tk.Label)):
                    child.config(bg=COLORES["acento_verde"])
                    for grandchild in child.winfo_children():
                        if isinstance(grandchild, (tk.Frame, tk.Label)):
                            grandchild.config(bg=COLORES["acento_verde"])

        self.orden_seleccionada = order[0]
        logger.info(f"Orden seleccionada: {order[0]}")
        if self.ventana:
            self.ventana.destroy()

    def seleccionar_orden(self, aufnr):
        self.orden_seleccionada = aufnr
        logger.info(f"Orden seleccionada: {aufnr}")
        if self.ventana:
            self.ventana.destroy()

    def on_machine_selected(self, machine_data, machine_key=None):
        if self.selected_machine_key and self.selected_machine_key in self.machine_cards:
            old_card = self.machine_cards[self.selected_machine_key]
            old_card.config(bg=COLORES["fondo_terciario"], relief="ridge", bd=2)
            for child in old_card.winfo_children():
                if isinstance(child, tk.Label):
                    child.config(bg=COLORES["fondo_terciario"])

        self.selected_machine_key = machine_key
        if machine_key and machine_key in self.machine_cards:
            new_card = self.machine_cards[machine_key]
            new_card.config(bg=COLORES["acento_azul"], relief="solid", bd=3)
            for child in new_card.winfo_children():
                if isinstance(child, tk.Label):
                    child.config(bg=COLORES["acento_azul"])

        self.current_machine_orders = machine_data['orders']
        self.render_orders_panel(machine_data)
        self.selected_order_aufnr = None
        self.render_details_panel(None)

    def render_machines_panel(self, machines_data):
        for widget in self.machine_frame.winfo_children():
            widget.destroy()

        self.machine_cards = {}

        if not machines_data:
            tk.Label(
                self.machine_frame,
                text="❌ No hay máquinas disponibles",
                bg=COLORES["fondo_principal"],
                fg=COLORES["error"],
                font=("Arial", 14, "bold")
            ).pack(pady=50)
            return

        tk.Label(
            self.machine_frame,
            text="🏭 MÁQUINAS",
            bg=COLORES["fondo_principal"],
            fg=COLORES["acento_verde"],
            font=("Arial", 16, "bold"),
            pady=10
        ).pack()

        container = tk.Frame(self.machine_frame, bg=COLORES["fondo_principal"])
        container.pack(fill="both", expand=True)

        machine_canvas = tk.Canvas(container, bg=COLORES["fondo_principal"], highlightthickness=0)
        machine_scrollbar = tk.Scrollbar(container, orient="vertical", command=machine_canvas.yview)
        machine_scrollable = tk.Frame(machine_canvas, bg=COLORES["fondo_principal"])

        machine_scrollable.bind(
            "<Configure>",
            lambda e: machine_canvas.configure(scrollregion=machine_canvas.bbox("all"))
        )

        canvas_window = machine_canvas.create_window((0, 0), window=machine_scrollable, anchor="nw")
        machine_canvas.configure(yscrollcommand=machine_scrollbar.set)

        for machine in machines_data:
            machine_key = f"{machine['machine_description']}||{machine['machine_code']}"

            machine_card = tk.Frame(
                machine_scrollable,
                bg=COLORES["fondo_terciario"],
                relief="ridge",
                bd=2,
                cursor="hand2"
            )
            machine_card.pack(fill="x", padx=10, pady=8)

            self.machine_cards[machine_key] = machine_card

            if self.selected_machine_key == machine_key:
                machine_card.config(bg=COLORES["acento_azul"], relief="solid", bd=3)
                bg_color_card = COLORES["acento_azul"]
            else:
                bg_color_card = COLORES["fondo_terciario"]

            tk.Label(
                machine_card,
                text=f"🏭 {machine['machine_description']}",
                bg=bg_color_card,
                fg=COLORES["acento_verde"],
                font=("Arial", 13, "bold"),
                anchor="w",
                pady=8,
                padx=10
            ).pack(fill="x")

            tk.Label(
                machine_card,
                text=f"🔧 {machine['machine_code']}",
                bg=bg_color_card,
                fg=COLORES["info"],
                font=("Consolas", 10),
                anchor="w",
                padx=10
            ).pack(fill="x")

            tk.Label(
                machine_card,
                text=f"📋 {machine['total_orders']} órdenes",
                bg=bg_color_card,
                fg=COLORES["acento_amarillo"],
                font=("Arial", 10),
                anchor="w",
                pady=5,
                padx=10
            ).pack(fill="x")

            tk.Button(
                machine_card,
                text="📂 VER ÓRDENES",
                bg=COLORES["acento_azul"],
                fg="white",
                font=("Arial", 10, "bold"),
                command=lambda m=machine, k=machine_key: self.on_machine_selected(m, k),
                relief="flat",
                pady=5
            ).pack(pady=(5, 8), padx=10, fill="x")

            machine_card.bind("<Button-1>", lambda e, m=machine, k=machine_key: self.on_machine_selected(m, k))

            for child in machine_card.winfo_children():
                if not isinstance(child, tk.Button):
                    child.bind("<Button-1>", lambda e, m=machine, k=machine_key: self.on_machine_selected(m, k))

        machine_canvas.pack(side="left", fill="both", expand=True)
        machine_scrollbar.pack(side="right", fill="y")

        def _on_mousewheel(event):
            machine_canvas.yview_scroll(int(-1*(event.delta/120)), "units")

        machine_canvas.bind("<MouseWheel>", _on_mousewheel)

        def _configure_canvas(event):
            machine_canvas.itemconfig(canvas_window, width=event.width)

        machine_canvas.bind("<Configure>", _configure_canvas)

        self.machine_canvas = machine_canvas

    def render_orders_panel(self, machine_data):
        for widget in self.orders_frame.winfo_children():
            widget.destroy()

        self.order_cards = {}

        machine_desc = machine_data['machine_description']
        machine_code = machine_data['machine_code']
        orders = machine_data['orders']

        released_qty_idx = None
        start_date_idx = None
        end_date_idx = None
        ubicacion_cliente_idx = None

        if 'ReleasedQty' in self.columns:
            released_qty_idx = self.columns.index('ReleasedQty')
        if 'StartDate' in self.columns:
            start_date_idx = self.columns.index('StartDate')
        if 'EndDate' in self.columns:
            end_date_idx = self.columns.index('EndDate')
        if 'UbicacionCliente' in self.columns:
            ubicacion_cliente_idx = self.columns.index('UbicacionCliente')

        title_frame = tk.Frame(self.orders_frame, bg=COLORES["fondo_principal"])
        title_frame.pack(fill="x", pady=10)

        tk.Label(
            title_frame,
            text=f"🏭 {machine_desc}",
            bg=COLORES["fondo_principal"],
            fg=COLORES["acento_verde"],
            font=("Arial", 18, "bold")
        ).pack()

        tk.Label(
            title_frame,
            text=f"🔧 {machine_code}",
            bg=COLORES["fondo_principal"],
            fg=COLORES["info"],
            font=("Consolas", 12)
        ).pack()

        tk.Label(
            title_frame,
            text=f"📋 ÓRDENES DE PRODUCCIÓN ({len(orders)})",
            bg=COLORES["fondo_principal"],
            fg=COLORES["acento_amarillo"],
            font=("Arial", 14, "bold"),
            pady=5
        ).pack()

        tk.Frame(self.orders_frame, bg=COLORES["borde"], height=2).pack(fill="x", padx=20, pady=5)

        orders_canvas = tk.Canvas(self.orders_frame, bg=COLORES["fondo_principal"], highlightthickness=0)
        orders_scrollbar = tk.Scrollbar(self.orders_frame, orient="vertical", command=orders_canvas.yview)
        orders_scrollable = tk.Frame(orders_canvas, bg=COLORES["fondo_principal"])

        orders_scrollable.bind(
            "<Configure>",
            lambda e: orders_canvas.configure(scrollregion=orders_canvas.bbox("all"))
        )

        canvas_window = orders_canvas.create_window((0, 0), window=orders_scrollable, anchor="nw")
        orders_canvas.configure(yscrollcommand=orders_scrollbar.set)

        for order in orders:
            aufnr = str(order[0]) if order[0] else "N/A"
            sap_material = str(order[1]) if order[1] else "N/A"

            cliente_ubicacion = "Sin cliente"
            if ubicacion_cliente_idx is not None and ubicacion_cliente_idx < len(order) and order[ubicacion_cliente_idx]:
                cliente_ubicacion = str(order[ubicacion_cliente_idx])

            start_date = ""
            end_date = ""
            released_qty = "0"

            if start_date_idx is not None and start_date_idx < len(order) and order[start_date_idx]:
                try:
                    if hasattr(order[start_date_idx], 'strftime'):
                        start_date = order[start_date_idx].strftime("%d/%m/%Y")
                    else:
                        start_date = str(order[start_date_idx])
                except:
                    start_date = str(order[start_date_idx])

            if end_date_idx is not None and end_date_idx < len(order) and order[end_date_idx]:
                try:
                    if hasattr(order[end_date_idx], 'strftime'):
                        end_date = order[end_date_idx].strftime("%d/%m/%Y")
                    else:
                        end_date = str(order[end_date_idx])
                except:
                    end_date = str(order[end_date_idx])

            if released_qty_idx is not None and released_qty_idx < len(order) and order[released_qty_idx]:
                released_qty = str(order[released_qty_idx])

            order_key = aufnr

            order_card = tk.Frame(
                orders_scrollable,
                bg=COLORES["fondo_terciario"],
                relief="ridge",
                bd=2
            )
            order_card.pack(fill="x", padx=10, pady=8)

            self.order_cards[order_key] = order_card

            if self.selected_order_aufnr == order_key:
                order_card.config(bg=COLORES["acento_verde"], relief="solid", bd=3)
                bg_color_card = COLORES["acento_verde"]
            else:
                bg_color_card = COLORES["fondo_terciario"]

            order_card.config(bg=bg_color_card)

            for child in order_card.winfo_children():
                if isinstance(child, (tk.Frame, tk.Label)):
                    child.config(bg=bg_color_card)
                    for grandchild in child.winfo_children():
                        if isinstance(grandchild, (tk.Frame, tk.Label)):
                            grandchild.config(bg=bg_color_card)

            header_frame = tk.Frame(order_card, bg=bg_color_card)
            header_frame.pack(fill="x", padx=10, pady=5)

            tk.Label(
                header_frame,
                text=f"📋 ORDEN:",
                bg=bg_color_card,
                fg=COLORES["acento_amarillo"],
                font=("Arial", 12, "bold")
            ).pack(side="left")

            tk.Label(
                header_frame,
                text=aufnr,
                bg=bg_color_card,
                fg=COLORES["exito"],
                font=("Consolas", 25, "bold")
            ).pack(side="left", padx=10)

            details_frame = tk.Frame(order_card, bg=bg_color_card)
            details_frame.pack(fill="x", padx=10, pady=5)

            tk.Label(
                details_frame,
                text="📦 MATERIAL:",
                bg=bg_color_card,
                fg=COLORES["acento_verde"],
                font=("Arial", 10, "bold"),
                width=15,
                anchor="w"
            ).grid(row=0, column=0, sticky="w", padx=5, pady=2)

            tk.Label(
                details_frame,
                text=sap_material[:25] + "..." if len(sap_material) > 25 else sap_material,
                bg=bg_color_card,
                fg=COLORES["acento_amarillo"],
                font=("Consolas", 20),
                anchor="w"
            ).grid(row=0, column=1, sticky="w", padx=5, pady=2)

            tk.Label(
                details_frame,
                text="🏢 CLIENTE:",
                bg=bg_color_card,
                fg=COLORES["acento_verde"],
                font=("Arial", 10, "bold"),
                width=15,
                anchor="w"
            ).grid(row=1, column=0, sticky="w", padx=5, pady=2)

            tk.Label(
                details_frame,
                text=cliente_ubicacion[:30] + "..." if len(cliente_ubicacion) > 30 else cliente_ubicacion,
                bg=bg_color_card,
                fg=COLORES["exito"],
                font=("Consolas", 10, "bold"),
                anchor="w"
            ).grid(row=1, column=1, sticky="w", padx=5, pady=2)

            row_counter = 2

            if start_date:
                tk.Label(
                    details_frame,
                    text="📅 ARRANQUE:",
                    bg=bg_color_card,
                    fg=COLORES["acento_verde"],
                    font=("Arial", 10, "bold"),
                    width=15,
                    anchor="w"
                ).grid(row=row_counter, column=0, sticky="w", padx=5, pady=2)

                tk.Label(
                    details_frame,
                    text=start_date,
                    bg=bg_color_card,
                    fg=COLORES["info"],
                    font=("Consolas", 9),
                    anchor="w"
                ).grid(row=row_counter, column=1, sticky="w", padx=5, pady=2)
                row_counter += 1

            if end_date:
                tk.Label(
                    details_frame,
                    text="⏰ TÉRMINO:",
                    bg=bg_color_card,
                    fg=COLORES["acento_verde"],
                    font=("Arial", 10, "bold"),
                    width=15,
                    anchor="w"
                ).grid(row=row_counter, column=0, sticky="w", padx=5, pady=2)

                tk.Label(
                    details_frame,
                    text=end_date,
                    bg=bg_color_card,
                    fg=COLORES["info"],
                    font=("Consolas", 9),
                    anchor="w"
                ).grid(row=row_counter, column=1, sticky="w", padx=5, pady=2)
                row_counter += 1

            if released_qty != "0":
                tk.Label(
                    details_frame,
                    text="🔢 PIEZAS:",
                    bg=bg_color_card,
                    fg=COLORES["acento_verde"],
                    font=("Arial", 10, "bold"),
                    width=15,
                    anchor="w"
                ).grid(row=row_counter, column=0, sticky="w", padx=5, pady=2)

                tk.Label(
                    details_frame,
                    text=released_qty,
                    bg=bg_color_card,
                    fg=COLORES["exito"],
                    font=("Consolas", 10, "bold"),
                    anchor="w"
                ).grid(row=row_counter, column=1, sticky="w", padx=5, pady=2)

            btn_frame = tk.Frame(order_card, bg=bg_color_card)
            btn_frame.pack(pady=8)

            tk.Button(
                btn_frame,
                text="✅ SELECCIONAR",
                bg=COLORES["acento_verde"],
                fg="white",
                font=("Arial", 10, "bold"),
                command=lambda o=order, k=order_key: self.select_order(o, k),
                relief="flat",
                padx=12,
                pady=4
            ).pack(side="left", padx=5)

            tk.Button(
                btn_frame,
                text="🔍 DETALLES",
                bg=COLORES["acento_azul"],
                fg="white",
                font=("Arial", 10, "bold"),
                command=lambda o=order: self.render_details_panel(o),
                relief="flat",
                padx=12,
                pady=4
            ).pack(side="right", padx=5)

        orders_canvas.pack(side="left", fill="both", expand=True)
        orders_scrollbar.pack(side="right", fill="y")

        def _on_mousewheel(event):
            orders_canvas.yview_scroll(int(-1*(event.delta/120)), "units")

        orders_canvas.bind("<MouseWheel>", _on_mousewheel)

        def _configure_canvas(event):
            orders_canvas.itemconfig(canvas_window, width=event.width)

        orders_canvas.bind("<Configure>", _configure_canvas)

        self.orders_canvas = orders_canvas

    def render_details_panel(self, order):
        for widget in self.details_frame.winfo_children():
            widget.destroy()

        if order is None:
            tk.Label(
                self.details_frame,
                text="👈 Seleccione una orden\npara ver sus detalles",
                bg=COLORES["fondo_principal"],
                fg=COLORES["info"],
                font=("Arial", 16, "bold"),
                wraplength=300
            ).pack(expand=True)
            return

        aufnr = str(order[0]) if order[0] else "N/A"

        title_frame = tk.Frame(self.details_frame, bg=COLORES["fondo_principal"])
        title_frame.pack(fill="x", pady=10)

        tk.Label(
            title_frame,
            text="📋 DETALLES DE PRODUCCIÓN",
            bg=COLORES["fondo_principal"],
            fg=COLORES["acento_verde"],
            font=("Arial", 16, "bold")
        ).pack()

        tk.Label(
            title_frame,
            text=aufnr,
            bg=COLORES["fondo_principal"],
            fg=COLORES["exito"],
            font=("Consolas", 16, "bold")
        ).pack()

        tk.Frame(self.details_frame, bg=COLORES["borde"], height=2).pack(fill="x", padx=20, pady=5)

        details_canvas = tk.Canvas(self.details_frame, bg=COLORES["fondo_secundario"], highlightthickness=0)
        details_scrollbar = tk.Scrollbar(self.details_frame, orient="vertical", command=details_canvas.yview)
        details_scrollable = tk.Frame(details_canvas, bg=COLORES["fondo_secundario"])

        details_scrollable.bind(
            "<Configure>",
            lambda e: details_canvas.configure(scrollregion=details_canvas.bbox("all"))
        )

        details_canvas.create_window((0, 0), window=details_scrollable, anchor="nw")
        details_canvas.configure(yscrollcommand=details_scrollbar.set)

        nombre_columnas = {
            "AUFNR": "📋 ORDEN DE PRODUCCIÓN",
            "SAPMaterialNo": "📦 MATERIAL SAP",
            "NoPartCliente": "👤 CLIENTE (ORDEN)",
            "MachineDescription": "🏭 MÁQUINA (DESCRIPCIÓN)",
            "MACHINE": "🔧 MÁQUINA (CÓDIGO)",
            "SerialEtiqueta": "🔢 SERIAL ETIQUETA",
            "UbicacionCliente": "🏢 CLIENTE (UBICACIÓN)",
            "StartDate": "📅 FECHA DE ARRANQUE",
            "EndDate": "⏰ FECHA DE TÉRMINO",
            "ReleasedQty": "🔢 PIEZAS A PRODUCIR"
        }

        campos_produccion = ["StartDate", "EndDate", "ReleasedQty"]
        campos_produccion_existen = [col for col in campos_produccion if col in self.columns]

        if campos_produccion_existen:
            prod_frame = tk.LabelFrame(
                details_scrollable,
                text="📊 INFORMACIÓN DE PRODUCCIÓN",
                bg=COLORES["fondo_secundario"],
                fg=COLORES["acento_verde"],
                font=("Arial", 12, "bold"),
                padx=10,
                pady=10
            )
            prod_frame.pack(fill="x", padx=15, pady=10)

            for col in campos_produccion:
                if col in self.columns:
                    idx = self.columns.index(col)
                    if idx < len(order):
                        value = order[idx]
                    else:
                        value = 'N/A'

                    frame_campo = tk.Frame(prod_frame, bg=COLORES["fondo_secundario"])
                    frame_campo.pack(fill="x", padx=10, pady=5)

                    nombre_mostrar = nombre_columnas.get(col, col)

                    tk.Label(
                        frame_campo,
                        text=f"{nombre_mostrar}:",
                        bg=COLORES["fondo_secundario"],
                        fg=COLORES["acento_amarillo"],
                        font=("Arial", 11, "bold"),
                        width=25,
                        anchor="w"
                    ).pack(side="left")

                    valor_mostrar = str(value) if value else "N/A"

                    if col in ["StartDate", "EndDate"] and value:
                        try:
                            if hasattr(value, 'strftime'):
                                valor_mostrar = value.strftime("%d/%m/%Y %H:%M")
                            else:
                                valor_mostrar = str(value)
                        except:
                            valor_mostrar = str(value)

                    if col == "ReleasedQty":
                        font_valor = ("Consolas", 14, "bold")
                        fg_valor = COLORES["exito"]
                    else:
                        font_valor = ("Consolas", 11, "bold")
                        fg_valor = COLORES["info"]

                    tk.Label(
                        frame_campo,
                        text=valor_mostrar,
                        bg=COLORES["fondo_secundario"],
                        fg=fg_valor,
                        font=font_valor,
                        anchor="w",
                        wraplength=350
                    ).pack(side="left", fill="x", expand=True)

        for idx, col in enumerate(self.columns):
            if idx < len(order):
                value = order[idx]
            else:
                value = 'N/A'

            if col in ["AUFNR"] + campos_produccion:
                continue

            frame_campo = tk.Frame(details_scrollable, bg=COLORES["fondo_secundario"])
            frame_campo.pack(fill="x", padx=15, pady=6)

            nombre_mostrar = nombre_columnas.get(col, col)

            tk.Label(
                frame_campo,
                text=f"{nombre_mostrar}:",
                bg=COLORES["fondo_secundario"],
                fg=COLORES["acento_amarillo"],
                font=("Arial", 10, "bold"),
                width=25,
                anchor="w"
            ).pack(side="left")

            valor_mostrar = str(value) if value else "N/A"

            if col in ["MachineDescription", "MACHINE"]:
                font_valor = ("Consolas", 10, "bold")
                fg_valor = COLORES["acento_azul"]
            elif col == "SerialEtiqueta":
                font_valor = ("Consolas", 10, "bold")
                fg_valor = COLORES["info"]
            elif col == "UbicacionCliente":
                font_valor = ("Consolas", 10, "bold")
                fg_valor = COLORES["exito"]
            else:
                font_valor = ("Arial", 10)
                fg_valor = COLORES["texto_claro"]

            tk.Label(
                frame_campo,
                text=valor_mostrar,
                bg=COLORES["fondo_secundario"],
                fg=fg_valor,
                font=font_valor,
                anchor="w",
                wraplength=350
            ).pack(side="left", fill="x", expand=True)

        details_canvas.pack(side="left", fill="both", expand=True)
        details_scrollbar.pack(side="right", fill="y")

        def _on_mousewheel(event):
            details_canvas.yview_scroll(int(-1*(event.delta/120)), "units")

        details_canvas.bind("<MouseWheel>", _on_mousewheel)

        btn_frame = tk.Frame(self.details_frame, bg=COLORES["fondo_principal"])
        btn_frame.pack(pady=15)

        tk.Button(
            btn_frame,
            text="✅ SELECCIONAR ESTA ORDEN",
            bg=COLORES["acento_verde"],
            fg="white",
            font=("Arial", 12, "bold"),
            command=lambda: self.select_order(order, str(order[0])),
            relief="flat",
            padx=25,
            pady=10
        ).pack()

        self.details_canvas = details_canvas

    def mostrar_selector(self):
        self.orden_seleccionada = None

        self.ventana = tk.Toplevel(self.parent)
        self.ventana.geometry("1920x1080")
        self.ventana.configure(bg=COLORES["fondo_principal"])
        self.ventana.attributes('-topmost', True)
        self.ventana.overrideredirect(True)

        top_frame = tk.Frame(self.ventana, bg=COLORES["fondo_secundario"])
        top_frame.pack(fill="x", padx=20, pady=10)

        tk.Label(
            top_frame,
            text="🏭 SELECCIONE UNA MÁQUINA → ORDEN → VER DETALLES",
            bg=COLORES["fondo_secundario"],
            fg=COLORES["acento_verde"],
            font=("Arial", 16, "bold")
        ).pack(side="left", padx=20)

        def cerrar_selector():
            self.orden_seleccionada = None
            self.ventana.destroy()

        tk.Button(
            top_frame,
            text="❌ Cerrar",
            bg=COLORES["acento_rojo"],
            fg="white",
            font=("Arial", 11, "bold"),
            command=cerrar_selector
        ).pack(side="right", padx=20)

        main_panel = tk.Frame(self.ventana, bg=COLORES["fondo_principal"])
        main_panel.pack(fill="both", expand=True, padx=20, pady=10)

        left_panel = tk.Frame(main_panel, bg=COLORES["fondo_principal"], width=400)
        left_panel.pack(side="left", fill="both", expand=False, padx=(0, 10))
        left_panel.pack_propagate(False)

        center_panel = tk.Frame(main_panel, bg=COLORES["fondo_principal"], width=600)
        center_panel.pack(side="left", fill="both", expand=False, padx=(0, 10))
        center_panel.pack_propagate(False)

        right_panel = tk.Frame(main_panel, bg=COLORES["fondo_principal"])
        right_panel.pack(side="right", fill="both", expand=True)

        self.machine_frame = left_panel
        self.orders_frame = center_panel
        self.details_frame = right_panel

        tk.Label(
            center_panel,
            text="👈 Seleccione una máquina\npara ver sus órdenes",
            bg=COLORES["fondo_principal"],
            fg=COLORES["info"],
            font=("Arial", 14, "bold"),
            wraplength=350
        ).pack(expand=True)

        tk.Label(
            right_panel,
            text="👈 Seleccione una orden\npara ver sus detalles",
            bg=COLORES["fondo_principal"],
            fg=COLORES["info"],
            font=("Arial", 14, "bold"),
            wraplength=350
        ).pack(expand=True)

        loading_machines = tk.Label(
            left_panel,
            text="⏳ Cargando máquinas...",
            bg=COLORES["fondo_principal"],
            fg=COLORES["info"],
            font=("Arial", 14, "bold")
        )
        loading_machines.pack(pady=100)

        def on_data_loaded(machines_data):
            loading_machines.destroy()
            self.render_machines_panel(machines_data)

        self.cargar_datos_async(on_data_loaded)

        self.ventana.protocol("WM_DELETE_WINDOW", cerrar_selector)
        self.ventana.grab_set()
        self.ventana.focus_set()
        self.parent.wait_window(self.ventana)

        return self.orden_seleccionada

# ================= CONTROLADOR DE INSTANCIA ÚNICA =================
class SingleInstanceController:
    def __init__(self, app_name="NiceLabelAutoPrinter"):
        self.app_name = app_name
        self.mutex = None

    def check_instance(self) -> bool:
        try:
            self.mutex = win32event.CreateMutex(None, False, self.app_name)
            last_error = win32api.GetLastError()

            if last_error == winerror.ERROR_ALREADY_EXISTS:
                logger.warning("⚠️ Ya hay una instancia del programa ejecutándose")
                self._bring_existing_to_front()
                self._show_instance_message()
                return False

            logger.info("✅ Primera instancia del programa iniciada")
            return True

        except Exception as e:
            logger.error(f"Error verificando instancia única: {e}")
            return True

    def _bring_existing_to_front(self):
        try:
            def enum_windows_callback(hwnd, windows):
                if win32gui.IsWindowVisible(hwnd):
                    window_text = win32gui.GetWindowText(hwnd)
                    if "NiceLabel AutoPrinter" in window_text or "SISTEMA NICELABEL" in window_text:
                        windows.append(hwnd)
                return True

            windows = []
            win32gui.EnumWindows(enum_windows_callback, windows)

            if windows:
                hwnd = windows[0]
                if win32gui.IsIconic(hwnd):
                    win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
                win32gui.SetForegroundWindow(hwnd)
                logger.info("✅ Ventana existente traída al frente")

        except Exception as e:
            logger.error(f"Error trayendo ventana al frente: {e}")

    def _show_instance_message(self):
        try:
            root = tk.Tk()
            root.withdraw()

            messagebox.showwarning(
                "Instancia Duplicada",
                "⚠️ EL PROGRAMA YA ESTÁ EN EJECUCIÓN\n\n"
                "No se puede abrir otra instancia.\n\n"
                "La ventana existente ha sido traída al frente."
            )

            root.destroy()
        except:
            pass

    def release(self):
        if self.mutex:
            try:
                win32api.CloseHandle(self.mutex)
                logger.info("Mutex liberado")
            except Exception as e:
                logger.error(f"Error liberando mutex: {e}")

# ================= GESTOR DE LÍMITES DE ETIQUETAS =================
@dataclass
class EtiquetaLimits:
    max_por_lote: int = MAX_ETIQUETAS_POR_LOTE
    min_por_lote: int = MIN_ETIQUETAS_POR_LOTE
    max_diario: Optional[int] = LIMITE_DIARIO_ETIQUETAS
    max_semanal: Optional[int] = LIMITE_SEMANAL_ETIQUETAS

    def validar_cantidad(self, cantidad: int) -> Tuple[bool, str]:
        if cantidad < self.min_por_lote:
            return False, f"❌ La cantidad mínima es {self.min_por_lote} etiqueta(s)"

        if cantidad > self.max_por_lote:
            return False, f"❌ La cantidad máxima por lote es {self.max_por_lote} etiquetas"

        return True, ""

class EtiquetaCounter:
    def __init__(self, limits: EtiquetaLimits):
        self.limits = limits
        self.counter_file = Path("etiquetas_counter.json")
        self.daily_count = 0
        self.weekly_count = 0
        self.last_reset = datetime.now().date()
        self._load_counter()

    def _load_counter(self):
        try:
            if self.counter_file.exists():
                with open(self.counter_file, 'r') as f:
                    data = json.load(f)

                last_date = datetime.strptime(data.get('last_date', '2000-01-01'), '%Y-%m-%d').date()
                today = datetime.now().date()

                if today > last_date:
                    self.daily_count = 0
                else:
                    self.daily_count = data.get('daily_count', 0)

                last_week = last_date.isocalendar()[1]
                current_week = today.isocalendar()[1]
                last_year = last_date.year
                current_year = today.year

                if current_year > last_year or (current_year == last_year and current_week > last_week):
                    self.weekly_count = 0
                else:
                    self.weekly_count = data.get('weekly_count', 0)

                self.last_reset = today

        except Exception as e:
            logger.error(f"Error cargando contador: {e}")
            self.daily_count = 0
            self.weekly_count = 0
            self.last_reset = datetime.now().date()

    def _save_counter(self):
        try:
            data = {
                'daily_count': self.daily_count,
                'weekly_count': self.weekly_count,
                'last_date': self.last_reset.strftime('%Y-%m-%d')
            }
            with open(self.counter_file, 'w') as f:
                json.dump(data, f)
        except Exception as e:
            logger.error(f"Error guardando contador: {e}")

    def validar_y_registrar(self, cantidad: int) -> Tuple[bool, str]:
        valido, msg = self.limits.validar_cantidad(cantidad)
        if not valido:
            return False, msg

        self.daily_count += cantidad
        self.weekly_count += cantidad
        self._save_counter()

        return True, f"✅ Cantidad válida: {cantidad} etiquetas"

    def get_stats(self) -> dict:
        return {
            'daily_count': self.daily_count,
            'weekly_count': self.weekly_count,
            'daily_limit': self.limits.max_diario,
            'weekly_limit': self.limits.max_semanal,
            'last_reset': self.last_reset
        }

# ================= BLOQUEADOR =================
class BloqueadorSeparado:
    def __init__(self):
        self.teclas_bloqueadas = [
            'a', 'b', 'c', 'd', 'e', 'f', 'g', 'h', 'i', 'j', 'k', 'l', 'm',
            'n','ñ', 'o', 'p', 'q', 'r', 's', 't', 'u', 'v', 'w', 'x', 'y', 'z',
            '0', '1', '2', '3', '4', '5', '6', '7', '8', '9','|','¿','*', '+',
            'f1', 'f2', 'f3', 'f4', 'f5', 'f6', 'f7', 'f8', 'f9', 'f10', 'f11', 'f12',
            'space', 'enter', 'tab', 'esc', 'backspace', 'delete', 'insert',
            'home', 'end', 'page up', 'page down',
            'up', 'down', 'left', 'right',
            'shift', 'ctrl', 'alt', 'windows', 'caps lock', 'num lock', 'scroll lock',
            'print screen', 'pause', 'menu',
            '`', '-', '=', '[', ']', '\\', ';', "'", ',', '.', '/',
            'numpad 0', 'numpad 1', 'numpad 2', 'numpad 3', 'numpad 4',
            'numpad 5', 'numpad 6', 'numpad 7', 'numpad 8', 'numpad 9',
            'numpad divide', 'numpad multiply', 'numpad subtract', 
            'numpad add', 'numpad decimal', 'numpad enter', 'windows izquierda', '<', '>'
        ]

        self.combinaciones_peligrosas = [
            'windows izquierda',
            'ctrl+alt+del',
            'alt+f4',
            'alt+tab',
            'ctrl+shift+esc',
            'windows+d',
            'windows+r',
            'windows+e',
            'windows+l',
            'ctrl+c',
            'ctrl+v',
            'ctrl+x',
            'ctrl+z',
            'ctrl+y',
            'ctrl+a',
            'tab',
            'alt+tab',
            'windows+tab',
            'windows izquierda+tab',
            'Copilot',
            'win+c',
            'Copilot key',
            'alt+enter+intro',
            'alt+enter+enter'
        ]

        self.mouse_listener = None
        self.teclado_bloqueado = False
        self.mouse_bloqueado = False

    def _on_click(self, x, y, button, pressed):
        if self.mouse_bloqueado:
            if button in (mouse.Button.left, mouse.Button.right, mouse.Button.middle):
                return True
        return False

    def _on_scroll(self, x, y, dx, dy):
        if self.mouse_bloqueado:
            return True
        return False

    def activar_bloqueo_teclado(self):
        if self.teclado_bloqueado:
            return

        print("🔒 ACTIVANDO BLOQUEO DE TECLADO...")
        self.teclado_bloqueado = True

        for tecla in self.teclas_bloqueadas:
            try:
                keyboard.block_key(tecla)
            except:
                pass

        for combo in self.combinaciones_peligrosas:
            try:
                keyboard.add_hotkey(combo, lambda: None, suppress=True)
            except:
                pass

        print("✅ BLOQUEO DE TECLADO ACTIVADO")

    def desactivar_bloqueo_teclado(self):
        if not self.teclado_bloqueado:
            return

        print("🔓 DESACTIVANDO BLOQUEO DE TECLADO...")
        self.teclado_bloqueado = False

        try:
            keyboard.unhook_all()
        except:
            pass

        print("✅ BLOQUEO DE TECLADO DESACTIVADO")

    def activar_bloqueo_mouse(self):
        if self.mouse_bloqueado:
            return

        print("🖱️ ACTIVANDO BLOQUEO DE MOUSE...")
        self.mouse_bloqueado = True

        try:
            self.mouse_listener = mouse.Listener(
                on_click=self._on_click,
                on_scroll=self._on_scroll,
                suppress=True
            )
            self.mouse_listener.start()
        except Exception as e:
            print(f"⚠️ Error al activar bloqueo de mouse: {e}")

        print("✅ BLOQUEO DE MOUSE ACTIVADO")

    def desactivar_bloqueo_mouse(self):
        if not self.mouse_bloqueado:
            return

        print("🖱️ DESACTIVANDO BLOQUEO DE MOUSE...")
        self.mouse_bloqueado = False

        if self.mouse_listener:
            try:
                self.mouse_listener.stop()
            except:
                pass
            self.mouse_listener = None

        print("✅ BLOQUEO DE MOUSE DESACTIVADO")

    def activar_bloqueo_completo(self):
        self.activar_bloqueo_teclado()
        self.activar_bloqueo_mouse()

    def desactivar_bloqueo_completo(self):
        self.desactivar_bloqueo_teclado()
        self.desactivar_bloqueo_mouse()

bloqueador = BloqueadorSeparado()

# ================= VENTANAS DE BLOQUEO =================
class VentanasBloqueoSimplificadas:
    def __init__(self):
        self.ventanas = []
        self.root = obtener_root_tk()
        self.root.withdraw()
        self.root.attributes('-topmost', False)
        self.animaciones_activas = False
        self.label_alerta = None
        self.ventana_espere = None
        self.label_espere1 = None
        self.alerta_activa = False
        self.espere_activa = False

    def mostrar(self, codigo_cliente, sap_material_no, aufnr_db, cantidad_etiquetas, albaran_valor=0, nombre_cliente=None):
        try:
            self.cerrar()
            self.animaciones_activas = True
            self.alerta_activa = True
            self.espere_activa = True

            try:
                ctypes.windll.user32.SetCursor(ctypes.windll.user32.LoadCursorW(0, 32514))
            except:
                pass

            ventana1 = tk.Toplevel(self.root)
            ventana1.overrideredirect(True)
            ventana1.attributes('-topmost', True)
            ventana1.configure(bg=COLORES["fondo_principal"])
            ventana1.geometry("790x480+0+0")

            marco1 = tk.Frame(ventana1, bg=COLORES["borde"], bd=3, relief="raised")
            marco1.place(relx=0.5, rely=0.5, anchor="center", width=770, height=460)

            contenido1 = tk.Frame(marco1, bg=COLORES["fondo_secundario"])
            contenido1.pack(fill="both", expand=True, padx=5, pady=5)

            tk.Label(
                contenido1,
                text="📋 INFORMACIÓN DEL PRODUCTO",
                bg=COLORES["fondo_secundario"],
                fg=COLORES["acento_verde"],
                font=("Arial", 20, "bold"),
                pady=10
            ).pack()

            if nombre_cliente:
                tk.Label(
                    contenido1,
                    text=f"🏢 CLIENTE (UBICACIÓN):",
                    bg=COLORES["fondo_secundario"],
                    fg=COLORES["acento_amarillo"],
                    font=("Arial", 14, "bold"),
                    pady=5
                ).pack()

                tk.Label(
                    contenido1,
                    text=nombre_cliente,
                    bg=COLORES["fondo_terciario"],
                    fg=COLORES["exito"],
                    font=("Consolas", 14, "bold"),
                    pady=8,
                    padx=20,
                    relief="sunken",
                    wraplength=700
                ).pack(fill="x", padx=20)

            tk.Label(
                contenido1,
                text=f"👤 CLIENTE:",
                bg=COLORES["fondo_secundario"],
                fg=COLORES["texto_claro"],
                font=("Arial", 16, "bold"),
                pady=5
            ).pack()

            tk.Label(
                contenido1,
                text=codigo_cliente,
                bg=COLORES["fondo_terciario"],
                fg=COLORES["acento_amarillo"],
                font=("Consolas", 18, "bold"),
                pady=10,
                padx=20,
                relief="sunken"
            ).pack(fill="x", padx=20)

            tk.Label(
                contenido1,
                text=f"📦 MATERIAL SAP:",
                bg=COLORES["fondo_secundario"],
                fg=COLORES["texto_claro"],
                font=("Arial", 16, "bold"),
                pady=5
            ).pack()

            tk.Label(
                contenido1,
                text=sap_material_no,
                bg=COLORES["fondo_terciario"],
                fg=COLORES["acento_azul"],
                font=("Consolas", 18, "bold"),
                pady=10,
                padx=20,
                relief="sunken"
            ).pack(fill="x", padx=20)

            hwnd1 = ctypes.windll.user32.GetParent(ventana1.winfo_id())
            exstyle1 = ctypes.windll.user32.GetWindowLongW(hwnd1, -20)
            ctypes.windll.user32.SetWindowLongW(hwnd1, -20, exstyle1 | 0x80000 | 0x20)

            self.ventanas.append(ventana1)

            ventana2 = tk.Toplevel(self.root)
            ventana2.overrideredirect(True)
            ventana2.attributes('-topmost', True)
            ventana2.configure(bg=COLORES["fondo_secundario"])
            ventana2.geometry("1220x200+700+0")

            frame_cols = tk.Frame(ventana2, bg=COLORES["fondo_secundario"])
            frame_cols.pack(fill="both", expand=True, padx=20, pady=20)

            col_izq = tk.Frame(frame_cols, bg=COLORES["fondo_terciario"])
            col_izq.pack(side="left", fill="both", expand=True, padx=(0, 10))

            tk.Label(
                col_izq,
                text="🔧 ORDEN DE TRABAJO",
                bg=COLORES["fondo_terciario"],
                fg=COLORES["acento_amarillo"],
                font=("Arial", 16, "bold"),
                pady=10
            ).pack()

            tk.Label(
                col_izq,
                text=aufnr_db,
                bg=COLORES["fondo_principal"],
                fg=COLORES["texto_claro"],
                font=("Consolas", 20, "bold"),
                pady=15,
                padx=10
            ).pack(fill="both", expand=True)

            col_der = tk.Frame(frame_cols, bg=COLORES["fondo_terciario"])
            col_der.pack(side="right", fill="both", expand=True, padx=(10, 0))

            tk.Label(
                col_der,
                text="🖨️  ETIQUETAS",
                bg=COLORES["fondo_terciario"],
                fg=COLORES["acento_verde"],
                font=("Arial", 16, "bold"),
                pady=10
            ).pack()

            tk.Label(
                col_der,
                text=str(cantidad_etiquetas),
                bg=COLORES["fondo_principal"],
                fg=COLORES["texto_claro"],
                font=("Consolas", 20, "bold"),
                pady=15,
                padx=10
            ).pack(fill="both", expand=True)

            hwnd2 = ctypes.windll.user32.GetParent(ventana2.winfo_id())
            exstyle2 = ctypes.windll.user32.GetWindowLongW(hwnd2, -20)
            ctypes.windll.user32.SetWindowLongW(hwnd2, -20, exstyle2 | 0x80000 | 0x20)

            self.ventanas.append(ventana2)

            ventana3 = tk.Toplevel(self.root)
            ventana3.overrideredirect(True)
            ventana3.attributes('-topmost', True)
            ventana3.geometry("1920x50+0+1030")

            self.label_alerta = tk.Label(
                ventana3,
                text="⛔ ¡NO TOQUE EL COMPUTADOR! - IMPRESIÓN EN PROGRESO ⛔",
                font=("Arial", 20, "bold"),
                pady=10
            )
            self.label_alerta.pack(expand=True)

            hwnd3 = ctypes.windll.user32.GetParent(ventana3.winfo_id())
            exstyle3 = ctypes.windll.user32.GetWindowLongW(hwnd3, -20)
            ctypes.windll.user32.SetWindowLongW(hwnd3, -20, exstyle3 | 0x80000 | 0x20)

            self.ventanas.append(ventana3)

            self.ventana_espere = tk.Toplevel(self.root)
            self.ventana_espere.overrideredirect(True)
            self.ventana_espere.attributes('-topmost', True)
            self.ventana_espere.geometry("790x560+0+430")

            contenido4 = tk.Frame(self.ventana_espere)
            contenido4.pack(fill="both", expand=True)

            self.label_espere1 = tk.Label(
                contenido4,
                text="🔄 POR FAVOR ESPERE 🔄",
                font=("Arial", 32, "bold"),
                pady=50
            )
            self.label_espere1.pack(expand=True)

            tk.Label(
                contenido4,
                text="No mueva el mouse ni toque el teclado",
                font=("Arial", 18),
                pady=10
            ).pack()

            hwnd4 = ctypes.windll.user32.GetParent(self.ventana_espere.winfo_id())
            exstyle4 = ctypes.windll.user32.GetWindowLongW(hwnd4, -20)
            ctypes.windll.user32.SetWindowLongW(hwnd4, -20, exstyle4 | 0x80000 | 0x20)

            self.ventanas.append(self.ventana_espere)

            self._iniciar_animaciones()

            for ventana in self.ventanas:
                ventana.update()
                ventana.update_idletasks()

            print("✅ Ventanas de bloqueo visuales activadas")
            return True

        except Exception as e:
            print(f"❌ Error creando ventanas: {e}")
            return False

    def _iniciar_animaciones(self):
        if not self.animaciones_activas:
            return

        try:
            if self.alerta_activa and hasattr(self, 'label_alerta') and self.label_alerta and self.label_alerta.winfo_exists():
                color_actual = self.label_alerta.cget("bg")
                if color_actual == COLORES["error"]:
                    nuevo_color = COLORES["acento_amarillo"]
                    self.label_alerta.config(bg=nuevo_color, fg=COLORES["texto_oscuro"])
                    self.label_alerta.master.configure(bg=nuevo_color)
                else:
                    self.label_alerta.config(bg=COLORES["error"], fg=COLORES["texto_claro"])
                    self.label_alerta.master.configure(bg=COLORES["error"])

            if self.espere_activa and hasattr(self, 'ventana_espere') and self.ventana_espere and self.ventana_espere.winfo_exists():
                colores = [COLORES["acento_azul"], COLORES["info"], COLORES["acento_verde"]]

                if not hasattr(self, '_color_index_espere'):
                    self._color_index_espere = 0
                else:
                    self._color_index_espere = (self._color_index_espere + 1) % len(colores)

                color_actual = colores[self._color_index_espere]
                self.ventana_espere.configure(bg=color_actual)

                if hasattr(self, 'label_espere1') and self.label_espere1 and self.label_espere1.winfo_exists():
                    self.label_espere1.configure(bg=color_actual)

                    if color_actual in [COLORES["acento_azul"], COLORES["info"], COLORES["error"]]:
                        self.label_espere1.configure(fg=COLORES["texto_claro"])
                    else:
                        self.label_espere1.configure(fg=COLORES["texto_oscuro"])

                    if self.label_espere1.master:
                        self.label_espere1.master.configure(bg=color_actual)

            if self.animaciones_activas:
                self.root.after(300, self._iniciar_animaciones)

        except Exception as e:
            print(f"⚠️ Error en animación: {e}")

    def actualizar_durante_pausa(self, segundos):
        fin = time.time() + segundos
        while time.time() < fin and self.animaciones_activas:
            try:
                self.root.update()
                time.sleep(0.05)
            except:
                break

    def cerrar(self):
        self.animaciones_activas = False
        self.alerta_activa = False
        self.espere_activa = False

        for ventana in self.ventanas:
            try:
                ventana.destroy()
            except:
                pass

        self.ventanas = []
        self.label_alerta = None
        self.ventana_espere = None
        self.label_espere1 = None

        if hasattr(self, '_color_index_espere'):
            del self._color_index_espere

        try:
            ctypes.windll.user32.SetCursor(ctypes.windll.user32.LoadCursorW(0, 32512))
        except:
            pass

# ================= LOCATION MANAGER =================
class LocationManager:
    def __init__(self):
        self.conn_str = CONN_STR
        self.conn = None
        self.cursor = None
        self._is_connected = False

    def connect(self):
        try:
            if self._is_connected:
                self.disconnect()

            self.conn = pyodbc.connect(self.conn_str)
            self.cursor = self.conn.cursor()
            self._is_connected = True
            print("✅ Conexión exitosa a la base de datos")
            return True
        except Exception as e:
            print(f"❌ Error al conectar: {e}")
            self._is_connected = False
            return False

    def disconnect(self):
        try:
            if self.cursor:
                try:
                    self.cursor.close()
                except (pyodbc.ProgrammingError, pyodbc.Error) as e:
                    print(f"⚠️  Advertencia al cerrar cursor: {e}")
                self.cursor = None
        except Exception as e:
            print(f"⚠️  Error al cerrar cursor: {e}")

        try:
            if self.conn:
                self.conn.close()
                self.conn = None
        except Exception as e:
            print(f"⚠️  Error al cerrar conexión: {e}")

        self._is_connected = False

    def get_locations_by_sap(self, sap_code):
        try:
            if not self._is_connected:
                if not self.connect():
                    return []

            query = """
            WITH TodosLosRegistros AS (
                SELECT 
                    SAPMaterialNo,
                    FileLocation,
                    SerialEtiqueta,
                    CEtiquetas,
                    Albaran,
                    Cliente,
                    ROW_NUMBER() OVER (ORDER BY (SELECT NULL)) as FilaReal
                FROM dbo.Z_NLLocations
                WHERE FileLocation IS NOT NULL 
                    AND SAPMaterialNo IS NOT NULL 
                    AND SAPMaterialNo != ''
            )
            SELECT 
                tr.FilaReal,
                p.NoPartCliente,
                p.SAPMaterialNo,
                tr.FileLocation,
                ISNULL(tr.SerialEtiqueta, '0') as SerialEtiqueta,
                ISNULL(tr.CEtiquetas, 0) as CEtiquetas,
                ISNULL(tr.Albaran, 0) as Albaran,
                ISNULL(tr.Cliente, '') as ClienteUbicacion
            FROM dbo.Z_ProdOrder p
            LEFT JOIN TodosLosRegistros tr
                ON LTRIM(RTRIM(tr.SAPMaterialNo)) = LTRIM(RTRIM(p.SAPMaterialNo))
            WHERE p.SAPMaterialNo = ?
            ORDER BY tr.FilaReal ASC
            """

            print(f"🔍 Buscando posición REAL (COUNT secuencial) para SAP: {sap_code}")
            self.cursor.execute(query, sap_code)
            results = self.cursor.fetchall()

            records = []
            for row in results:
                record = {
                    'FilaNumero': row[0],
                    'No Part Cliente': row[1],
                    'SAP Material No': row[2],
                    'File Location': row[3],
                    'Serial Etiqueta': row[4],
                    'CEtiquetas': row[5],
                    'Albaran': row[6],
                    'Cliente': row[7]
                }
                records.append(record)

            if records:
                print(f"✅ Encontrado en FILA REAL: {records[0]['FilaNumero']}")
                print(f"   • Serial Etiqueta: {records[0]['Serial Etiqueta']}")
                print(f"   • CEtiquetas: {records[0]['CEtiquetas']}")
                print(f"   • Albaran: {records[0]['Albaran']}")
                print(f"   • Total registros para este SAP: {len(records)}")

                if len(records) > 1:
                    print(f"\n⚠️ Este SAP aparece en {len(records)} posiciones diferentes:")
                    for i, rec in enumerate(records, 1):
                        print(f"      {i}. Fila {rec['FilaNumero']} - Serial: {rec['Serial Etiqueta']} - CEtiquetas: {rec['CEtiquetas']}")

                    rutas = [rec['File Location'] for rec in records]
                    todas_iguales = all(ruta == rutas[0] for ruta in rutas)

                    if todas_iguales:
                        print(f"\n🎯 Todas las rutas son IGUALES - Usando la primera ocurrencia (Fila {records[0]['FilaNumero']})")
                        return [records[0]]
                    else:
                        print(f"\n🔀 Las rutas son DIFERENTES - Se preguntará al usuario cuál elegir")
            else:
                print(f"⚠️ SAP encontrado en Z_ProdOrder pero sin ubicación en Z_NLLocations")

            return records

        except Exception as e:
            print(f"❌ Error en la consulta: {e}")
            import traceback
            traceback.print_exc()
            self.disconnect()
            return []

    def get_all_locations_with_fila(self):
        try:
            if not self._is_connected:
                if not self.connect():
                    return []

            query = """
            SELECT 
                ROW_NUMBER() OVER (ORDER BY (SELECT NULL)) as FilaReal,
                SAPMaterialNo,
                SerialEtiqueta,
                FileLocation,
                Albaran,
                Cliente
            FROM dbo.Z_NLLocations
            WHERE FileLocation IS NOT NULL 
                AND SAPMaterialNo IS NOT NULL 
                AND SAPMaterialNo != ''
            ORDER BY FilaReal
            """

            self.cursor.execute(query)
            results = self.cursor.fetchall()

            records = []
            for row in results:
                record = {
                    'FilaZNL': row[0],
                    'SAPMaterialNo': row[1],
                    'SerialEtiqueta': row[2],
                    'FileLocation': row[3],
                    'Albaran': row[4],
                    'Cliente': row[5]
                }
                records.append(record)

            print(f"✅ Total de registros en Z_NLLocations: {len(records)}")
            return records

        except Exception as e:
            print(f"❌ Error obteniendo todos los registros: {e}")
            return []

    def get_folder_name(self, file_path):
        if not file_path:
            return "Sin nombre"

        path = Path(str(file_path).replace('\\', '/'))

        if path.suffix:
            folder_name = path.parent.name
        else:
            folder_name = path.name

        return folder_name if folder_name else "Sin nombre"

    def get_suggested_location(self, records):
        if not records:
            return None

        try:
            sorted_records = sorted(records, key=lambda x: x['FilaNumero'])
            return sorted_records[0]
        except:
            return records[0] if records else None

def seleccion_automatica_ubicacion(records):
    if not records:
        return None, None

    manager = LocationManager()
    suggested = manager.get_suggested_location(records)

    if suggested:
        print(f"✅ SELECCIÓN AUTOMÁTICA DE RUTA - Usando ubicación sugerida:")
        print(f"   • Serial: {suggested['Serial Etiqueta']}")
        print(f"   • CEtiquetas: {suggested.get('CEtiquetas', 0)}")
        print(f"   • Ruta: {suggested['File Location']}")
        print(f"   • Fila ZNL: {suggested['FilaNumero']}")
        print(f"   • Albaran: {suggested.get('Albaran', 0)}")
        return suggested, suggested['FilaNumero']

    print(f"⚠️ No hay sugerencia clara, usando primera ubicación")
    return records[0], records[0]['FilaNumero']

# ================= EXCEL SEARCHER =================
class ExcelSearcher:
    @staticmethod
    def buscar_codigo_sap(df, codigo_sap):
        print(f"\n{'='*70}")
        print(f"🔍 INICIO BÚSQUEDA EXCEL: '{codigo_sap}'")
        print(f"{'='*70}")

        df_busqueda = df.copy()

        for col in df_busqueda.columns:
            df_busqueda[col] = df_busqueda[col].astype(str).str.strip()

        print(f"📊 DATOS DEL ARCHIVO EXCEL:")
        print(f"  • Total de filas: {len(df_busqueda)}")
        print(f"  • Total de columnas: {len(df_busqueda.columns)}")
        print(f"  • Columnas: {list(df_busqueda.columns)}")

        print(f"\n📍 BUSCANDO EN COLUMNA 'NUMERO SAP':")

        if 'NUMERO SAP' not in df_busqueda.columns:
            print(f"  ❌ Columna 'NUMERO SAP' no existe")
            columnas_con_sap = [col for col in df_busqueda.columns if 'SAP' in col.upper()]
            print(f"  🔍 Columnas con 'SAP': {columnas_con_sap}")

            if columnas_con_sap:
                columna_busqueda = columnas_con_sap[0]
                print(f"  ✅ Usando columna alternativa: '{columna_busqueda}'")
            else:
                columna_busqueda = df_busqueda.columns[0]
                print(f"  ⚠️  Usando primera columna: '{columna_busqueda}'")
        else:
            columna_busqueda = 'NUMERO SAP'
            print(f"  ✅ Columna encontrada: 'NUMERO SAP'")

            valores_unicos = df_busqueda['NUMERO SAP'].unique()
            print(f"  📋 Valores únicos en 'NUMERO SAP' ({len(valores_unicos)}):")
            for i, valor in enumerate(valores_unicos[:10]):
                print(f"    [{i+1:2d}] '{valor}'")
            if len(valores_unicos) > 10:
                print(f"    ... y {len(valores_unicos) - 10} más")

        print(f"\n🎯 BUSCANDO CÓDIGO: '{codigo_sap}'")

        mask_exacta = df_busqueda[columna_busqueda] == codigo_sap
        resultados_exactos = df_busqueda[mask_exacta]

        if not resultados_exactos.empty:
            print(f"  ✅ ENCONTRADO EXACTO: {len(resultados_exactos)} registro(s)")
            print(f"  📍 Fila(s) encontrada(s): {resultados_exactos.index.tolist()}")

            resultados_exactos = resultados_exactos.copy()
            resultados_exactos['FilaExcel'] = resultados_exactos.index + 1

            print(f"✅ BÚSQUEDA COMPLETADA EXITOSAMENTE")
            print(f"{'='*70}")
            return resultados_exactos, columna_busqueda

        print(f"  ⚠️  No encontrado exactamente. Buscando variaciones...")

        if '-' in codigo_sap:
            partes = codigo_sap.split('-')
            if len(partes) >= 2:
                parte_media = partes[1]
                print(f"  🔍 Buscando parte media: '{parte_media}'")

                mask_media = df_busqueda[columna_busqueda].str.contains(parte_media, na=False)
                resultados_media = df_busqueda[mask_media]

                if not resultados_media.empty:
                    print(f"  ✅ ENCONTRADO POR PARTE MEDIA: {len(resultados_media)} registro(s)")
                    print(f"  📍 Fila(s): {resultados_media.index.tolist()}")

                    resultados_media = resultados_media.copy()
                    resultados_media['FilaExcel'] = resultados_media.index + 2

                    print(f"✅ BÚSQUEDA COMPLETADA (por parte media)")
                    print(f"{'='*70}")
                    return resultados_media, columna_busqueda

        print(f"  🔍 Último intento: buscando en TODAS las columnas...")

        for col in df_busqueda.columns:
            if col != columna_busqueda:
                try:
                    mask = df_busqueda[col].str.contains(codigo_sap.replace('-', ''), na=False)
                    resultados = df_busqueda[mask]

                    if not resultados.empty:
                        print(f"  ⚠️  Encontrado en columna alternativa: '{col}'")
                        print(f"  📍 Fila(s): {resultados.index.tolist()}")

                        resultados = resultados.copy()
                        resultados['FilaExcel'] = resultados.index + 2

                        print(f"⚠️  BÚSQUEDA COMPLETADA (en columna alternativa)")
                        print(f"{'='*70}")
                        return resultados, col
                except:
                    continue

        print(f"\n❌ NO SE ENCONTRÓ EL CÓDIGO '{codigo_sap}'")
        print(f"{'='*70}")
        return None, f"No se encontró el código SAP: {codigo_sap}"

    @staticmethod
    def encontrar_diferencias_completas(resultados):
        diferencias = {}

        if len(resultados) <= 1:
            return diferencias

        for col in resultados.columns:
            if col == 'FilaExcel':
                continue

            valores_originales = []
            valores_por_fila = {}

            for idx, row in resultados.iterrows():
                fila_num = row['FilaExcel'] if 'FilaExcel' in row else idx + 1
                valor = row[col] if pd.notna(row[col]) else ''

                valor_str = str(valor).strip()

                valores_por_fila[fila_num] = valor_str
                valores_originales.append(valor_str)

            valores_unicos = []
            for v in valores_originales:
                if v not in valores_unicos:
                    v_normalizado = 'nan' if v.lower() == 'nan' else v
                    if v_normalizado not in [vu.lower() if vu.lower() == 'nan' else vu for vu in valores_unicos]:
                        valores_unicos.append(v)

            valores_unicos_mostrar = [v for v in valores_unicos if v and v.lower() != 'nan']

            tiene_diferencia = False

            if len(set([v for v in valores_originales if v and v.lower() != 'nan'])) > 1:
                tiene_diferencia = True

            tiene_vacios = any(not v or v.lower() == 'nan' for v in valores_originales)
            tiene_datos = any(v and v.lower() != 'nan' for v in valores_originales)

            if tiene_vacios and tiene_datos:
                tiene_diferencia = True

            if tiene_diferencia:
                valores_por_fila_mostrar = {}
                for fila, valor in valores_por_fila.items():
                    if not valor or valor.lower() == 'nan':
                        valores_por_fila_mostrar[fila] = '(vacío)'
                    else:
                        valores_por_fila_mostrar[fila] = valor

                diferencias[col] = {
                    'valores_unicos': valores_unicos_mostrar if valores_unicos_mostrar else ['(vacío)'],
                    'valores_por_fila': valores_por_fila_mostrar
                }

        return diferencias

def seleccionar_fila_excel(resultados, codigo_sap, ruta_base=None, window_title="Seleccionar Registro Excel"):
    resultado = {"seleccion": None, "fila_excel": None}

    root = tk.Tk()
    root.withdraw()
    ventana = tk.Toplevel(root)
    ventana.geometry("1920x1080")
    ventana.configure(bg=COLORES["fondo_principal"])
    ventana.resizable(False, False)
    ventana.overrideredirect(True)

    main_frame = tk.Frame(ventana, bg=COLORES["fondo_principal"], padx=20, pady=20)
    main_frame.pack(fill="both", expand=True)

    if ruta_base:
        ruta_obj = Path(str(ruta_base).replace('\\', '/'))
        nombre_carpeta = ruta_obj.name if ruta_obj.name else "Raíz"

        ruta_frame = tk.Frame(
            main_frame, 
            bg=COLORES["acento_azul"],
            relief="ridge",
            bd=2
        )
        ruta_frame.pack(fill="x", padx=10, pady=(0, 15))

        ruta_completa_frame = tk.Frame(ruta_frame, bg=COLORES["fondo_secundario"])
        ruta_completa_frame.pack(fill="x", padx=10, pady=10)

        canvas_ruta = tk.Canvas(
            ruta_completa_frame, 
            bg=COLORES["fondo_secundario"],
            height=50,
            highlightthickness=0
        )
        scrollbar_ruta = tk.Scrollbar(
            ruta_completa_frame, 
            orient="horizontal", 
            command=canvas_ruta.xview
        )

        ruta_text_frame = tk.Frame(canvas_ruta, bg=COLORES["fondo_secundario"])

        tk.Label(
            ruta_text_frame,
            bg=COLORES["fondo_secundario"],
            fg=COLORES["acento_amarillo"],
            font=("Consolas", 20),
            anchor="w"
        ).pack()

        canvas_ruta.create_window((0, 0), window=ruta_text_frame, anchor="nw")
        canvas_ruta.configure(xscrollcommand=scrollbar_ruta.set)

        def update_scrollregion():
            canvas_ruta.update_idletasks()
            bbox = canvas_ruta.bbox("all")
            if bbox:
                canvas_ruta.configure(scrollregion=bbox)

        ventana.after(100, update_scrollregion)

        canvas_ruta.pack(side="top", fill="x", expand=True)
        scrollbar_ruta.pack(side="bottom", fill="x")

        carpeta_frame = tk.Frame(ruta_frame, bg=COLORES["fondo_terciario"])
        carpeta_frame.pack(fill="x", padx=10, pady=(0, 10))

        tk.Label(
            carpeta_frame,
            text=f"📌 CARPETA: {nombre_carpeta}",
            bg=COLORES["fondo_terciario"],
            fg=COLORES["exito"],
            font=("Arial", 28, "bold"),
            pady=8
        ).pack()

    tk.Label(
        main_frame,
        text="📊 SELECCIONE UN REGISTRO DEL EXCEL",
        bg=COLORES["fondo_principal"],
        fg=COLORES["acento_verde"],
        font=("Arial", 28, "bold"),
        pady=10
    ).pack()

    tk.Label(
        main_frame,
        text=f"Código SAP: {codigo_sap} | Registros encontrados: {len(resultados)}",
        bg=COLORES["fondo_principal"],
        fg=COLORES["texto_claro"],
        font=("Arial", 24),
        pady=5
    ).pack()

    columnas_diferentes = []
    columnas_iguales = []
    diferencias = {}

    for col in resultados.columns:
        if col == 'FilaExcel':
            continue

        valores_por_fila = {}
        valores_lista = []

        for idx, row in resultados.iterrows():
            fila_num = row['FilaExcel'] if 'FilaExcel' in row else idx + 1
            valor = row[col] if pd.notna(row[col]) else ''
            valor_str = str(valor).strip()
            if valor_str.lower() == 'nan' or valor_str == '':
                valor_str = '(VACÍO)'

            valores_por_fila[fila_num] = valor_str
            valores_lista.append(valor_str)

        valores_unicos = list(set(valores_lista))
        if len(valores_unicos) > 1:
            columnas_diferentes.append(col)
            diferencias[col] = {
                'valores_unicos': valores_unicos,
                'valores_por_fila': valores_por_fila
            }
        else:
            columnas_iguales.append(col)

    canvas = tk.Canvas(main_frame, bg=COLORES["fondo_secundario"])
    scrollbar = tk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
    scrollable_frame = tk.Frame(canvas, bg=COLORES["fondo_secundario"])

    scrollable_frame.bind(
        "<Configure>",
        lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
    )

    canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
    canvas.configure(yscrollcommand=scrollbar.set)

    canvas.pack(side="left", fill="both", expand=True, padx=(0, 5))
    scrollbar.pack(side="right", fill="y")

    seleccion_hecha = False

    def seleccionar_registro(fila, fila_excel):
        nonlocal seleccion_hecha
        if not seleccion_hecha:
            seleccion_hecha = True
            resultado["seleccion"] = fila
            resultado["fila_excel"] = fila_excel
            ventana.quit()
            ventana.destroy()

    def cancelar_seleccion():
        nonlocal seleccion_hecha
        if not seleccion_hecha:
            seleccion_hecha = True
            resultado["seleccion"] = None
            resultado["fila_excel"] = None
            ventana.quit()
            ventana.destroy()

    for idx, (index, fila) in enumerate(resultados.iterrows()):
        fila_excel = fila['FilaExcel']

        diferencias_registro = []
        for col in columnas_diferentes:
            if col in fila:
                valor_actual = str(fila[col]) if pd.notna(fila[col]) else ''
                if valor_actual.lower() == 'nan' or valor_actual == '':
                    valor_actual = '(VACÍO)'
                else:
                    valor_actual = valor_actual.strip()

                diff_info = diferencias[col]
                otros_valores = [v for f, v in diff_info['valores_por_fila'].items() if f != fila_excel]
                if otros_valores and valor_actual not in otros_valores:
                    diferencias_registro.append(col)

        tiene_diferencias = len(diferencias_registro) > 0

        bg_color = "#3a1a2e" if tiene_diferencias else COLORES["fondo_terciario"]

        option_frame = tk.Frame(
            scrollable_frame,
            bg=bg_color,
            relief="ridge",
            bd=2 if tiene_diferencias else 1,
            padx=15,
            pady=10
        )
        option_frame.pack(fill="x", padx=10, pady=8)

        title_text = f"📄 REGISTRO {idx + 1}"
        if tiene_diferencias:
            title_text += f" ⚠️ DIFERENCIAS en {len(diferencias_registro)} columna(s)"

        tk.Label(
            option_frame,
            text=title_text,
            bg=bg_color,
            fg=COLORES["acento_amarillo"] if tiene_diferencias else COLORES["acento_verde"],
            font=("Arial", 20, "bold"),
            anchor="w"
        ).pack(fill="x")

        if columnas_diferentes:
            if diferencias_registro:
                tk.Label(
                    option_frame,
                    text="   🔴 VALORES QUE DIFIEREN DE OTROS REGISTROS:",
                    bg=bg_color,
                    fg=COLORES["error"],
                    font=("Arial", 16, "bold"),
                    anchor="w"
                ).pack(fill="x", padx=10, pady=(5, 0))

                for col in diferencias_registro:
                    valor = fila[col] if pd.notna(fila[col]) else ''
                    valor_str = str(valor).strip()
                    if valor_str.lower() == 'nan' or valor_str == '':
                        valor_str = '(VACÍO)'

                    if len(valor_str) > 60:
                        valor_str = valor_str[:57] + "..."

                    diff_info = diferencias[col]
                    otros_valores = [v for f, v in diff_info['valores_por_fila'].items() if f != fila_excel]

                    tk.Label(
                        option_frame,
                        text=f"   ⚠️ {col}: {valor_str}  ",
                        bg=bg_color,
                        fg=COLORES["acento_amarillo"],
                        font=("Consolas", 20, "bold"),
                        anchor="w"
                    ).pack(fill="x", padx=20, pady=2)

            otras_diferentes = [col for col in columnas_diferentes if col not in diferencias_registro]
            if otras_diferentes:
                if diferencias_registro:
                    tk.Label(
                        option_frame,
                        text="   📊 OTRAS COLUMNAS CON DIFERENCIAS (este registro coincide con algún otro):",
                        bg=bg_color,
                        fg=COLORES["info"],
                        font=("Arial", 14, "bold"),
                        anchor="w"
                    ).pack(fill="x", padx=10, pady=(10, 0))

                for col in otras_diferentes:
                    valor = fila[col] if pd.notna(fila[col]) else ''
                    valor_str = str(valor).strip()
                    if valor_str.lower() == 'nan' or valor_str == '':
                        valor_str = '(VACÍO)'

                    if len(valor_str) > 60:
                        valor_str = valor_str[:57] + "..."

                    tk.Label(
                        option_frame,
                        text=f"   • {col}: {valor_str}",
                        bg=bg_color,
                        fg=COLORES["texto_claro"],
                        font=("Consolas", 14),
                        anchor="w"
                    ).pack(fill="x", padx=20, pady=2)
        else:
            tk.Label(
                option_frame,
                text="   ✅ Todos los valores son idénticos en todos los registros",
                bg=bg_color,
                fg=COLORES["exito"],
                font=("Arial", 14),
                anchor="w"
            ).pack(fill="x", padx=10, pady=5)

        tk.Button(
            option_frame,
            text=f"✅ SELECCIONAR ESTE REGISTRO",
            bg=COLORES["acento_verde"],
            fg="white",
            font=("Arial", 16, "bold"),
            command=lambda f=fila, fe=fila_excel: seleccionar_registro(f, fe)
        ).pack(pady=10)

    cancel_frame = tk.Frame(main_frame, bg=COLORES["fondo_principal"])
    cancel_frame.pack(fill="x", pady=20)

    tk.Button(
        cancel_frame,
        text="❌ CANCELAR OPERACIÓN",
        bg=COLORES["acento_rojo"],
        fg="white",
        font=("Arial", 20, "bold"),
        command=cancelar_seleccion
    ).pack()

    ventana.protocol("WM_DELETE_WINDOW", cancelar_seleccion)
    ventana.focus_set()
    ventana.grab_set()
    ventana.mainloop()

    return resultado["seleccion"], resultado["fila_excel"]

# ================= FUNCIÓN: pedir_cantidad_etiquetas CON LÍMITES =================
def pedir_cantidad_etiquetas_con_limite(aufnr, material, counter: EtiquetaCounter):
    resultado = {"valor": None}

    root = tk.Tk()
    root.withdraw()

    ventana = tk.Toplevel(root)
    ventana.geometry("700x500")
    ventana.configure(bg=COLORES["fondo_principal"])
    ventana.resizable(False, False)
    ventana.overrideredirect(True)
    ventana.after(300, lambda: centrar_cursor_en_ventana(ventana))

    ventana.update_idletasks()
    x = (ventana.winfo_screenwidth() // 2) - 350
    y = (ventana.winfo_screenheight() // 2) - 250
    ventana.geometry(f"+{x}+{y}")

    marco = tk.Frame(
        ventana,
        bg=COLORES["fondo_secundario"],
        bd=3,
        relief="groove"
    )
    marco.pack(fill="both", expand=True, padx=20, pady=20)

    tk.Label(
        marco,
        text="🖨️ CANTIDAD DE ETIQUETAS A IMPRIMIR",
        bg=COLORES["fondo_secundario"],
        fg=COLORES["acento_verde"],
        font=("Arial", 18, "bold"),
        pady=10
    ).pack()

    tk.Label(
        marco,
        text=f"📋 Orden: {aufnr} | Material: {material}",
        bg=COLORES["fondo_secundario"],
        fg=COLORES["texto_claro"],
        font=("Arial", 14)
    ).pack(pady=(0, 10))

    stats = counter.get_stats()

    frame_limites = tk.Frame(marco, bg=COLORES["fondo_terciario"], relief="ridge", bd=2)
    frame_limites.pack(fill="x", padx=20, pady=10)

    tk.Label(
        frame_limites,
        text="📊 LÍMITE DE COPIAS POR ORDEN DE PRODUCCION:",
        bg=COLORES["fondo_terciario"],
        fg=COLORES["acento_amarillo"],
        font=("Arial", 14, "bold")
    ).pack(pady=5)

    tk.Label(
        frame_limites,
        text=f"   • Máximo por orden: {counter.limits.max_por_lote} copias",
        bg=COLORES["fondo_terciario"],
        fg=COLORES["texto_claro"],
        font=("Arial", 12)
    ).pack()

    tk.Label(
        marco,
        text="CADA COPIA GENERA 2 ETIQUETAS IGUALES",
        bg=COLORES["fondo_secundario"],
        fg=COLORES["acento_amarillo"],
        font=("Arial", 14)
    ).pack(pady=(0, 5))

    entry = tk.Entry(
        marco,
        font=("Consolas", 22),
        justify="center",
        bd=2
    )
    entry.insert(0, "1")
    entry.pack(pady=10, ipadx=10, ipady=6)
    entry.focus_set()

    lbl_error = tk.Label(
        marco,
        text="",
        bg=COLORES["fondo_secundario"],
        fg=COLORES["error"],
        font=("Arial", 11, "bold"),
        wraplength=500
    )
    lbl_error.pack()

    def aceptar():
        valor = entry.get().strip()
        if not valor.isdigit() or int(valor) <= 0:
            lbl_error.config(text="⚠️ Ingresa un número válido mayor que 0")
            return

        cantidad = int(valor)

        valido, mensaje = counter.validar_y_registrar(cantidad)

        if not valido:
            lbl_error.config(text=mensaje)
            return

        resultado["valor"] = cantidad
        ventana.destroy()

    def cancelar():
        resultado["valor"] = None
        ventana.destroy()

    frame_btn = tk.Frame(marco, bg=COLORES["fondo_secundario"])
    frame_btn.pack(pady=15)

    tk.Button(
        frame_btn,
        text="✅ Aceptar",
        bg=COLORES["acento_verde"],
        fg="white",
        font=("Arial", 18, "bold"),
        width=12,
        command=aceptar
    ).pack(side="left", padx=10)

    tk.Button(
        frame_btn,
        text="❌ Cancelar",
        bg=COLORES["acento_rojo"],
        fg="white",
        font=("Arial", 18, "bold"),
        width=12,
        command=cancelar
    ).pack(side="right", padx=10)

    ventana.bind("<Return>", lambda e: aceptar())
    ventana.bind("<Escape>", lambda e: cancelar())
    ventana.protocol("WM_DELETE_WINDOW", cancelar)

    root.wait_window(ventana)
    root.destroy()

    return resultado["valor"]

# ================= FUNCIÓN: pedir_aufnr_con_boton_visual =================
def pedir_aufnr_con_boton_visual():
    resultado = {"valor": None}

    ventana = tk.Tk()
    ventana.geometry("600x320")
    ventana.configure(bg=COLORES["fondo_principal"])
    ventana.resizable(False, False)
    ventana.attributes('-topmost', True)
    ventana.overrideredirect(True)

    ventana.update_idletasks()
    x = (ventana.winfo_screenwidth() // 2) - 300
    y = (ventana.winfo_screenheight() // 2) - 160
    ventana.geometry(f"+{x}+{y}")

    marco = tk.Frame(
        ventana,
        bg=COLORES["fondo_secundario"],
        bd=3,
        relief="groove"
    )
    marco.pack(fill="both", expand=True, padx=20, pady=20)

    tk.Label(
        marco,
        text="🔢 SISTEMA DE IMPRESIÓN NICELABEL",
        bg=COLORES["fondo_secundario"],
        fg=COLORES["acento_verde"],
        font=("Arial", 18, "bold"),
        pady=10
    ).pack()

    tk.Label(
        marco,
        text="Ingrese el número de orden de producción",
        bg=COLORES["fondo_secundario"],
        fg=COLORES["texto_claro"],
        font=("Arial", 12)
    ).pack(pady=(0, 10))

    entry_frame = tk.Frame(marco, bg=COLORES["fondo_secundario"])
    entry_frame.pack(pady=10)

    entry = tk.Entry(
        entry_frame,
        font=("Consolas", 18),
        justify="center",
        bd=2,
        width=20
    )
    entry.pack(side="left", padx=5)
    entry.focus_set()

    frame_btn = tk.Frame(marco, bg=COLORES["fondo_secundario"])
    frame_btn.pack(pady=20)

    def aceptar():
        valor = entry.get().strip()
        if not valor:
            messagebox.showwarning("Advertencia", "Por favor ingrese una orden de producción")
            return
        resultado["valor"] = valor
        ventana.quit()
        ventana.destroy()

    def visualizar_ordenes():
        selector = SelectorOrdenesVisual(ventana)
        orden_seleccionada = selector.mostrar_selector()

        if orden_seleccionada:
            entry.delete(0, tk.END)
            entry.insert(0, orden_seleccionada)
            entry.focus_set()
            logger.info(f"Orden {orden_seleccionada} insertada en el campo de entrada")

    def salir():
        resultado["valor"] = "salir"
        ventana.quit()
        ventana.destroy()

    btn_ok = tk.Button(
        frame_btn,
        text="✅ Aceptar",
        bg=COLORES["acento_verde"],
        fg="white",
        font=("Arial", 12, "bold"),
        width=12,
        command=aceptar
    )
    btn_ok.pack(side="left", padx=5)

    btn_visual = tk.Button(
        frame_btn,
        text="👁️ Visualizar Órdenes",
        bg=COLORES["acento_azul"],
        fg="white",
        font=("Arial", 12, "bold"),
        width=18,
        command=visualizar_ordenes
    )
    btn_visual.pack(side="left", padx=5)

    btn_salir = tk.Button(
        frame_btn,
        text="❌ Salir",
        bg=COLORES["acento_rojo"],
        fg="white",
        font=("Arial", 12, "bold"),
        width=12,
        command=salir
    )
    btn_salir.pack(side="left", padx=5)

    tk.Label(
        marco,
        text="💡 También puede hacer clic en 'Visualizar Órdenes' para ver todas las órdenes disponibles",
        bg=COLORES["fondo_secundario"],
        fg=COLORES["info"],
        font=("Arial", 9),
        wraplength=500
    ).pack(pady=(10, 0))

    ventana.bind("<Return>", lambda e: aceptar())
    ventana.bind("<Escape>", lambda e: salir())
    ventana.protocol("WM_DELETE_WINDOW", salir)

    ventana.after(300, lambda: centrar_cursor_en_ventana(ventana))

    ventana.mainloop()

    logger.info(f"pedir_aufnr_con_boton_visual retornando: {resultado['valor']}")
    return resultado["valor"]

def centrar_cursor_en_ventana(ventana):
    try:
        x = ventana.winfo_rootx() + ventana.winfo_width()//2
        y = ventana.winfo_rooty() + ventana.winfo_height()//2
        pyautogui.moveTo(x, y, duration=0.3)
        pyautogui.click(clicks=2)
        time.sleep(0.1)
    except:
        pass

# ================= FUNCIONES DE IMPRESIÓN =================
def ejecutar_secuencia_nicelabel_con_bloqueo(ventanas, fila_excel, fila_znl, fila_sql, cantidad_copias, albaran_valor=0, cetichetas_valor=0):
    PAUSA_ENTRE_ACCIONES = 0.4
    PAUSA_DESPUES_DE_TECLA = 0.2
    PAUSA_DESPUES_DE_ESCRIBIR = 0.5

    print(f"\n🎬 INICIANDO SECUENCIA NICELABEL CON BLOQUEO SEPARADO:")
    print(f"  • Fila Excel: {fila_excel}")
    print(f"  • Fila ZNL: {fila_znl}")
    print(f"  • Fila SQL: {fila_sql}")
    print(f"  • Copias (Alt+I): {cantidad_copias}")
    print(f"  • Albaran: {albaran_valor}")
    print(f"  • CEtiquetas: {cetichetas_valor}")

    print("\n🔒 ASEGURANDO ENFOQUE DE NICELABEL ANTES DE COMENZAR...")

    enfocado = False
    for i in range(3):
        print(f"   Intento de enfoque {i+1}/3...")
        if verificar_y_enfocar_nicelabel():
            enfocado = True
            print("   ✅ NiceLabel enfocado correctamente")
            break
        time.sleep(0.5)

    if not enfocado:
        print("   ⚠️ No se pudo enfocar NiceLabel, continuando de todos modos...")

    time.sleep(1)

    def presionar_tab():
        bloqueador.activar_bloqueo_mouse()
        print(f"  ↪️  TAB")
        try:
            pyautogui.press("tab")
            time.sleep(PAUSA_DESPUES_DE_TECLA)
            ventanas.actualizar_durante_pausa(TIEMPO_BLOQUEO_TAB)
        finally:
            ventanas.actualizar_durante_pausa(0.1)

    def presionar_alt_n():
        bloqueador.activar_bloqueo_mouse()
        print(f"  🔽 Alt+N - Siguiente campo")
        try:
            pyautogui.hotkey("alt", "n")
            time.sleep(PAUSA_ENTRE_ACCIONES)
            ventanas.actualizar_durante_pausa(TIEMPO_BLOQUEO_TAB)
        finally:
            ventanas.actualizar_durante_pausa(0.1)

    def presionar_alt_p():
        bloqueador.activar_bloqueo_mouse()
        print(f"  🔽 Alt+P - Siguiente campo")
        try:
            pyautogui.hotkey("alt", "p")
            time.sleep(PAUSA_ENTRE_ACCIONES)
            ventanas.actualizar_durante_pausa(TIEMPO_BLOQUEO_TAB)
        finally:
            ventanas.actualizar_durante_pausa(0.1)

    def presionar_alt_c():
        bloqueador.activar_bloqueo_mouse()
        print(f"  🔽 Alt+C - Campo cliente")
        try:
            pyautogui.hotkey("alt", "c")
            time.sleep(PAUSA_ENTRE_ACCIONES)
            ventanas.actualizar_durante_pausa(TIEMPO_BLOQUEO_TAB)
        finally:
            ventanas.actualizar_durante_pausa(0.1)

    def presionar_alt_i_repetido(cantidad):
        bloqueador.activar_bloqueo_mouse()
        print(f"  ⏎ F10 (x{cantidad}) - Copias")
        try:
            for i in range(cantidad):
                print(f"    F10 {i+1}/{cantidad}")
                pyautogui.hotkey("f10")
                time.sleep(PAUSA_ENTRE_ACCIONES)
                ventanas.actualizar_durante_pausa(TIEMPO_BLOQUEO_ENTER)
        finally:
            time.sleep(5)
            ventanas.actualizar_durante_pausa(0.1)

    def escribir_duplicado_sin_click(valor):
        print(f"  📝 Escribiendo: {valor} (doble escritura)")
        for i in range(2):
            print(f"    📝 Escritura {i+1}/2")
            pyautogui.hotkey("ctrl", "a")
            time.sleep(PAUSA_DESPUES_DE_TECLA)
            pyautogui.press("delete")
            time.sleep(PAUSA_DESPUES_DE_TECLA)
            pyperclip.copy(str(valor))
            pyautogui.hotkey("ctrl", "v")
            time.sleep(PAUSA_DESPUES_DE_ESCRIBIR)
        ventanas.actualizar_durante_pausa(TIEMPO_BLOQUEO_ESCRITURA)

    print(f"\n📍 PASO 1: Alt+C")
    presionar_alt_c()
    print(f"   ⏳ Esperando 2 segundos después de Alt+C...")
    time.sleep(2)

    print(f"\n📍 PASO 2: TAB")
    presionar_tab()

    print(f"\n📍 PASO 3: Escribir fila Excel (doble escritura)")
    bloqueador.activar_bloqueo_mouse()
    try:
        escribir_duplicado_sin_click(fila_excel)
        escribir_duplicado_sin_click(fila_excel)
    finally:
        time.sleep(0.5)

    print(f"\n📍 PASO 4: Alt+N")
    presionar_alt_n()
    print(f"   ⏳ Esperando 2 segundos después de Alt+N...")
    time.sleep(2)

    print(f"\n📍 PASO 5: TAB")
    presionar_tab()

    print(f"\n📍 PASO 6: Escribir fila ZNL (doble escritura)")
    bloqueador.activar_bloqueo_mouse()
    try:
        escribir_duplicado_sin_click(fila_znl)
        escribir_duplicado_sin_click(fila_znl)
    finally:
        time.sleep(0.5)

    print(f"\n📍 PASO 7: Alt+P")
    presionar_alt_p()
    print(f"   ⏳ Esperando 2 segundos después de Alt+P...")
    time.sleep(2)

    print(f"\n📍 PASO 8: TAB")
    presionar_tab()

    print(f"\n📍 PASO 9: Escribir fila AUFNR (doble escritura)")
    bloqueador.activar_bloqueo_mouse()
    try:
        escribir_duplicado_sin_click(fila_sql)
        escribir_duplicado_sin_click(fila_sql)
    finally:
        time.sleep(0.5)

    print(f"\n📍 PASO 10: TAB final")
    presionar_tab()

    print(f"\n🖨️ Ejecutando impresión ({cantidad_copias} copias)")
    presionar_alt_i_repetido(cantidad_copias)

    print(f"\n✅ Secuencia completada exitosamente")

def reenfocar_nicelabel_durante_secuencia():
    print("   🔄 Re-enfocando NiceLabel durante secuencia...")
    try:
        hwnd_actual = ctypes.windll.user32.GetForegroundWindow()

        titulo = win32gui.GetWindowText(hwnd_actual) if hwnd_actual else ""

        if "nicelabel" not in titulo.lower() and "print" not in titulo.lower():
            hwnd_nice = None
            def callback(hwnd, _):
                nonlocal hwnd_nice
                if hwnd_nice:
                    return
                try:
                    if win32gui.IsWindowVisible(hwnd):
                        titulo_win = win32gui.GetWindowText(hwnd)
                        if "nicelabel" in titulo_win.lower() or "print" in titulo_win.lower():
                            hwnd_nice = hwnd
                except:
                    pass

            win32gui.EnumWindows(callback, None)

            if hwnd_nice:
                enfocar_nicelabel_forzado(hwnd_nice, intentos_maximos=3)
    except Exception as e:
        print(f"   ⚠️ Error re-enfocando: {e}")

def esperar_ventana_nicelabel_print(timeout=60):
    inicio = time.time()
    hwnd_encontrado = None

    print(f"⏳ Esperando ventana de NiceLabel Print (timeout: {timeout}s)...")

    while time.time() - inicio < timeout:
        try:
            app = Application(backend="win32").connect(path=NICE_LABEL_PRINT)
            for w in app.windows():
                titulo = w.window_text()
                if w.is_visible() and "GDI" not in titulo and w.handle != 0 and win32gui.IsWindow(w.handle):
                    print(f"✅ Ventana encontrada: {titulo}")
                    hwnd_encontrado = w.handle

                    print(f"🎯 Enfocando ventana de NiceLabel...")
                    if verificar_y_enfocar_nicelabel():
                        print("✅ NiceLabel enfocado correctamente")
                    else:
                        print("⚠️ No se pudo enfocar NiceLabel, continuando...")

                    maximizar_por_hwnd(w)

                    return w
        except Exception as e:
            if time.time() - inicio > 10:
                print(f"⚠️ Buscando ventana... ({int(time.time() - inicio)}s)")
        time.sleep(0.5)

    print("❌ Timeout esperando ventana")
    return None

def maximizar_por_hwnd(ventana):
    try:
        hwnd = ventana.handle
        if win32gui.IsWindow(hwnd):
            if win32gui.IsIconic(hwnd):
                win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
                time.sleep(0.5)

            win32gui.ShowWindow(hwnd, win32con.SW_MAXIMIZE)
            time.sleep(0.5)

            print("🎯 Enfoque adicional después de maximizar...")
            if enfocar_nicelabel_forzado(hwnd, intentos_maximos=3):
                print("   ✅ Enfoque adicional exitoso")
            else:
                print("   ⚠️ No se pudo enfocar adicionalmente")

            print("✅ Ventana maximizada")
            return True
    except Exception as e:
        print(f"⚠️ Error al maximizar: {e}")
    return False

def cerrar_ventana(ventana):
    try:
        hwnd = ventana.handle
        if win32gui.IsWindow(hwnd):
            win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
            time.sleep(2)
            print("✅ Ventana cerrada")

    except Exception as e:
        print(f"⚠️ Error al cerrar: {e}")

# ================= FUNCIONES DE ENFOQUE FORZADO =================
import ctypes
from ctypes import wintypes

SW_RESTORE = 9
SW_SHOW = 5
HWND_TOPMOST = -1
HWND_NOTOPMOST = -2
SWP_NOMOVE = 0x0002
SWP_NOSIZE = 0x0001
SWP_SHOWWINDOW = 0x0040

def enfocar_nicelabel_forzado(hwnd, intentos_maximos=5):
    if not hwnd:
        print("❌ No se proporcionó HWND de NiceLabel")
        return False

    print(f"🎯 ENFOCANDO NICELABEL FORZADAMENTE (HWND: {hwnd})...")

    print("  📌 PASO 1: Traendo nuestra ventana al frente para ganar permisos...")
    try:
        our_hwnd = None
        def find_our_window(hwnd, _):
            nonlocal our_hwnd
            if our_hwnd:
                return
            if win32gui.IsWindowVisible(hwnd):
                title = win32gui.GetWindowText(hwnd)
                if "NiceLabel AutoPrinter" in title or "SISTEMA NICELABEL" in title:
                    our_hwnd = hwnd
                    return

        win32gui.EnumWindows(find_our_window, None)

        if our_hwnd:
            if win32gui.IsIconic(our_hwnd):
                win32gui.ShowWindow(our_hwnd, win32con.SW_RESTORE)
                time.sleep(0.2)
            win32gui.SetForegroundWindow(our_hwnd)
            win32gui.BringWindowToTop(our_hwnd)
            time.sleep(0.3)
            print(f"     ✅ Nuestra ventana traída al frente (HWND: {our_hwnd})")
        else:
            print("     ⚠️ No se encontró nuestra ventana, continuando...")
    except Exception as e:
        print(f"     ⚠️ Error trayendo nuestra ventana: {e}")

    thread_id_nicelabel = ctypes.windll.user32.GetWindowThreadProcessId(hwnd, None)
    current_thread_id = ctypes.windll.kernel32.GetCurrentThreadId()

    if thread_id_nicelabel and current_thread_id:
        ctypes.windll.user32.AttachThreadInput(current_thread_id, thread_id_nicelabel, True)
        print(f"     🔗 Threads adjuntados (NiceLabel: {thread_id_nicelabel})")

    enfocado = False

    for i in range(intentos_maximos):
        print(f"  🔄 Intento {i+1}/{intentos_maximos}...")

        try:
            if ctypes.windll.user32.IsIconic(hwnd):
                print("     ↪️ Restaurando ventana minimizada...")
                ctypes.windll.user32.ShowWindow(hwnd, SW_RESTORE)
                time.sleep(0.3)

            ctypes.windll.user32.ShowWindow(hwnd, SW_SHOW)
            ctypes.windll.user32.BringWindowToTop(hwnd)
            time.sleep(0.1)
            ctypes.windll.user32.SetForegroundWindow(hwnd)
            time.sleep(0.1)

            if ctypes.windll.user32.GetForegroundWindow() == hwnd:
                enfocado = True
                print("     ✅ Enfocado exitosamente")
                break

            if i >= 2:
                print("     🔥 Técnica avanzada: Alt+Tab simulado...")
                ctypes.windll.user32.keybd_event(0x12, 0, 0, 0)
                time.sleep(0.03)
                ctypes.windll.user32.keybd_event(0x09, 0, 0, 0)
                time.sleep(0.03)
                ctypes.windll.user32.keybd_event(0x09, 0, 0x0002, 0)
                time.sleep(0.03)
                ctypes.windll.user32.keybd_event(0x12, 0, 0x0002, 0)
                time.sleep(0.2)

                ctypes.windll.user32.SetForegroundWindow(hwnd)
                if ctypes.windll.user32.GetForegroundWindow() == hwnd:
                    enfocado = True
                    print("     ✅ Enfocado con Alt+Tab")
                    break

            if i >= 3:
                print("     🔥 Usando TOPMOST...")
                ctypes.windll.user32.SetWindowPos(
                    hwnd, HWND_TOPMOST, 0, 0, 0, 0,
                    SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW
                )
                time.sleep(0.2)
                ctypes.windll.user32.SetWindowPos(
                    hwnd, HWND_NOTOPMOST, 0, 0, 0, 0,
                    SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW
                )
                time.sleep(0.1)
                ctypes.windll.user32.SetForegroundWindow(hwnd)
                if ctypes.windll.user32.GetForegroundWindow() == hwnd:
                    enfocado = True
                    break

            if i >= 4:
                print("     ⚡ Último recurso: FlashWindow repetido...")
                for _ in range(3):
                    ctypes.windll.user32.FlashWindow(hwnd, True)
                    time.sleep(0.15)
                    ctypes.windll.user32.SetForegroundWindow(hwnd)
                    time.sleep(0.15)
                    if ctypes.windll.user32.GetForegroundWindow() == hwnd:
                        enfocado = True
                        print("     ✅ Enfocado con FlashWindow")
                        break
                if enfocado:
                    break

            time.sleep(0.3)

        except Exception as e:
            print(f"     ⚠️ Error en intento {i+1}: {e}")
            time.sleep(0.3)

    try:
        if thread_id_nicelabel and current_thread_id:
            ctypes.windll.user32.AttachThreadInput(current_thread_id, thread_id_nicelabel, False)
            print("     🔗 Threads desadjuntados")
    except:
        pass

    if enfocado:
        print("   ✅ NICELABEL ENFOCADO EXITOSAMENTE")
        return True
    else:
        print("   ❌ No se pudo enfocar NiceLabel")
        return False

def verificar_y_enfocar_nicelabel():
    print("\n🔍 BUSCANDO Y ENFOCANDO NICELABEL...")

    hwnd_nice = None

    def callback(hwnd, _):
        nonlocal hwnd_nice
        if hwnd_nice:
            return
        try:
            if win32gui.IsWindowVisible(hwnd):
                titulo = win32gui.GetWindowText(hwnd)
                class_name = win32gui.GetClassName(hwnd)

                if "nicelabel" in titulo.lower() or "print" in titulo.lower():
                    if titulo and len(titulo) > 3:
                        hwnd_nice = hwnd
                        print(f"   ✅ Encontrado por patrón: '{titulo}'")
                        return

                if "nicelabel" in class_name.lower():
                    hwnd_nice = hwnd
                    print(f"   ✅ Encontrado por clase: '{titulo}'")
                    return
        except:
            pass

    win32gui.EnumWindows(callback, None)

    if not hwnd_nice:
        print("   ❌ No se encontró la ventana de NiceLabel")
        return False

    return enfocar_nicelabel_forzado(hwnd_nice)

# ================= FUNCIÓN PARA LEER EXCEL =================
def leer_excel_simple(archivo_path):
    try:
        print(f"📖 Leyendo archivo Excel con pandas estándar...")
        if archivo_path.endswith('.xlsx'):
            df = pd.read_excel(archivo_path, engine='openpyxl')
        elif archivo_path.endswith('.xls'):
            df = pd.read_excel(archivo_path, engine='xlrd')
        else:
            df = pd.read_excel(archivo_path)

        print(f"✅ Éxito: {len(df)} filas, {len(df.columns)} columnas")
        return df, None
    except ImportError as e:
        error_msg = (
            f"Falta el motor para leer Excel.\n\n"
            f"Para archivos .xlsx instale: pip install openpyxl\n"
            f"Para archivos .xls instale: pip install xlrd\n\n"
            f"Error: {str(e)}"
        )
        return None, error_msg
    except Exception as e:
        return None, f"Error leyendo Excel: {str(e)}"

import hashlib
import socket
import getpass
from pathlib import Path
from datetime import datetime, timedelta
import json

# ================= GESTOR DE BLOQUEO POR ARCHIVO =================
class FileLockManager:
    def __init__(self):
        self.station_id = f"{socket.gethostname()}_{getpass.getuser()}_{os.getpid()}"
        self.current_lock = None
        self.lock_file_path = None

    def _generate_lock_key(self, ruta_base):
        ruta_normalizada = str(ruta_base).lower().replace('\\', '/')
        ruta_hash = hashlib.md5(ruta_normalizada.encode()).hexdigest()[:12]
        nombre_carpeta = Path(ruta_base).name.replace(' ', '_')
        lock_filename = f".LOCK_{ruta_hash}_{nombre_carpeta}"
        return lock_filename

    def _is_lock_expired(self, lock_data):
        try:
            fecha_expiracion_str = lock_data.get('fecha_expiracion')
            if not fecha_expiracion_str:
                fecha_adquisicion = datetime.strptime(lock_data['fecha_adquisicion'], '%Y-%m-%d %H:%M:%S')
                fecha_expiracion = fecha_adquisicion + timedelta(minutes=5)
            else:
                fecha_expiracion = datetime.strptime(fecha_expiracion_str, '%Y-%m-%d %H:%M:%S')

            ahora = datetime.now()
            tiempo_restante = (fecha_expiracion - ahora).total_seconds()

            print(f"   📅 Validando expiración:")
            print(f"      • Fecha expiración: {fecha_expiracion.strftime('%Y-%m-%d %H:%M:%S')}")
            print(f"      • Hora actual: {ahora.strftime('%Y-%m-%d %H:%M:%S')}")
            print(f"      • Tiempo restante: {tiempo_restante:.0f} segundos")

            if tiempo_restante <= 0:
                print(f"      • Resultado: BLOQUEO EXPIRADO")
                return True
            else:
                print(f"      • Resultado: BLOQUEO VIGENTE ({tiempo_restante:.0f}s restantes)")
                return False

        except Exception as e:
            print(f"   ⚠️ Error validando expiración: {e}")
            return True

    def adquirir_bloqueo(self, ruta_base, aufnr, sap_material_no, timeout=5, minutos_expiracion=3):
        lock_filename = self._generate_lock_key(ruta_base)
        self.lock_file_path = Path(ruta_base) / lock_filename

        fecha_expiracion = datetime.now() + timedelta(minutes=minutos_expiracion)

        print(f"\n🔒 INTENTANDO ADQUIRIR BLOQUEO DE CARPETA:")
        print(f"   • Carpeta: {ruta_base}")
        print(f"   • Archivo lock: {self.lock_file_path.name}")
        print(f"   • Expiración: {fecha_expiracion.strftime('%Y-%m-%d %H:%M:%S')} (en {minutos_expiracion} minutos)")
        print(f"   • ¿Existe? {self.lock_file_path.exists()}")

        if self.lock_file_path.exists():
            try:
                with open(self.lock_file_path, 'r', encoding='utf-8') as f:
                    lock_data = json.load(f)

                if lock_data.get('station_id') == self.station_id:
                    print(f"   ⚠️ Bloqueo propio encontrado (de ejecución anterior)")
                    try:
                        self.lock_file_path.unlink()
                        print(f"   ✅ Bloqueo propio antiguo eliminado")
                    except:
                        pass
                else:
                    if self._is_lock_expired(lock_data):
                        print(f"   ⚠️ Bloqueo EXPIRADO - Eliminando y creando nuevo...")
                        try:
                            self.lock_file_path.unlink()
                            print(f"   ✅ Bloqueo expirado eliminado")
                        except Exception as e:
                            print(f"   ❌ No se pudo eliminar bloqueo expirado: {e}")
                    else:
                        fecha_expiracion_lock = lock_data.get('fecha_expiracion', 'Desconocida')
                        mensaje = (f"❌ CARPETA OCUPADA\n\n"
                                  f"Esta carpeta está siendo utilizada por:\n"
                                  f"• Computadora: {lock_data.get('hostname', 'Desconocida')}\n"
                                  f"• Usuario: {lock_data.get('username', 'Desconocido')}\n"
                                  f"• Orden: {lock_data.get('aufnr', 'Desconocida')}\n"
                                  f"• Inicio: {lock_data.get('fecha_adquisicion', 'Desconocida')}\n"
                                  f"• Expira: {fecha_expiracion_lock}\n\n"
                                  f"Por favor, espere a que termine la impresión actual.")
                        return False, mensaje, lock_data
            except Exception as e:
                print(f"   ⚠️ Error leyendo lock existente: {e}")
                try:
                    self.lock_file_path.unlink()
                    print(f"   ✅ Lock corrupto eliminado")
                except:
                    pass

        try:
            ahora = datetime.now()
            lock_data = {
                'station_id': self.station_id,
                'hostname': socket.gethostname(),
                'username': getpass.getuser(),
                'pid': os.getpid(),
                'aufnr': aufnr,
                'sap_material_no': sap_material_no,
                'ruta': ruta_base,
                'fecha_adquisicion': ahora.strftime('%Y-%m-%d %H:%M:%S'),
                'fecha_expiracion': fecha_expiracion.strftime('%Y-%m-%d %H:%M:%S'),
                'minutos_expiracion': minutos_expiracion
            }

            with open(self.lock_file_path, 'w', encoding='utf-8') as f:
                json.dump(lock_data, f, indent=5, ensure_ascii=False)

            self.current_lock = lock_filename
            print(f"   ✅ BLOQUEO DE CARPETA CREADO EXITOSAMENTE")
            print(f"   📁 Carpeta bloqueada: {ruta_base}")
            print(f"   ⏰ El bloqueo expirará a las: {fecha_expiracion.strftime('%H:%M:%S')}")
            return True, "Bloqueo de carpeta adquirido", None

        except Exception as e:
            print(f"   ❌ Error creando bloqueo: {e}")
            return False, f"Error creando bloqueo: {e}", None

    def verificar_bloqueo_activo(self, ruta_base, aufnr):
        lock_filename = self._generate_lock_key(ruta_base)
        lock_path = Path(ruta_base) / lock_filename

        print(f"\n🔍 VERIFICANDO BLOQUEO DE CARPETA:")
        print(f"   • Carpeta: {ruta_base}")
        print(f"   • Archivo lock: {lock_filename}")
        print(f"   • ¿Existe? {lock_path.exists()}")

        if not lock_path.exists():
            print(f"   • Resultado: NO HAY BLOQUEO - Carpeta libre")
            return False, None, "No hay bloqueo"

        try:
            with open(lock_path, 'r', encoding='utf-8') as f:
                lock_data = json.load(f)

            print(f"   • Station ID en lock: {lock_data.get('station_id')}")
            print(f"   • Nuestra Station ID: {self.station_id}")
            print(f"   • Orden en lock: {lock_data.get('aufnr')}")
            print(f"   • Nuestra orden: {aufnr}")

            if lock_data.get('station_id') == self.station_id:
                print(f"   • Resultado: ES NUESTRO BLOQUEO - Podemos usarlo")
                return False, None, "Es nuestro propio bloqueo"

            if self._is_lock_expired(lock_data):
                print(f"   • Resultado: BLOQUEO EXPIRADO - Se puede usar la carpeta")
                try:
                    lock_path.unlink()
                    print(f"   • Archivo lock expirado eliminado automáticamente")
                except:
                    pass
                return False, None, "Bloqueo expirado"

            print(f"   • Resultado: CARPETA OCUPADA POR OTRA PC")
            return True, lock_data, f"Carpeta ocupada por {lock_data.get('hostname')} con orden {lock_data.get('aufnr')}"

        except Exception as e:
            print(f"   • Error leyendo lock: {e}")
            return False, None, f"Error: {e}"

    def renovar_bloqueo(self, minutos_extra=5):
        if not self.lock_file_path or not self.lock_file_path.exists():
            print(f"   ⚠️ No hay bloqueo activo para renovar")
            return False

        try:
            with open(self.lock_file_path, 'r', encoding='utf-8') as f:
                lock_data = json.load(f)

            if lock_data.get('station_id') != self.station_id:
                print(f"   ⚠️ No se puede renovar bloqueo de otra estación")
                return False

            nueva_expiracion = datetime.now() + timedelta(minutes=minutos_extra)
            lock_data['fecha_expiracion'] = nueva_expiracion.strftime('%Y-%m-%d %H:%M:%S')

            with open(self.lock_file_path, 'w', encoding='utf-8') as f:
                json.dump(lock_data, f, indent=2, ensure_ascii=False)

            print(f"   ✅ Bloqueo renovado - Nueva expiración: {nueva_expiracion.strftime('%H:%M:%S')}")
            return True

        except Exception as e:
            print(f"   ❌ Error renovando bloqueo: {e}")
            return False

    def liberar_bloqueo(self):
        if self.lock_file_path and self.lock_file_path.exists():
            try:
                with open(self.lock_file_path, 'r', encoding='utf-8') as f:
                    lock_data = json.load(f)

                if lock_data.get('station_id') == self.station_id:
                    self.lock_file_path.unlink()
                    print(f"   ✅ Bloqueo de carpeta eliminado: {self.lock_file_path}")
                else:
                    print(f"   ⚠️ No se puede eliminar bloqueo de otra estación")

                self.current_lock = None
                return True
            except Exception as e:
                print(f"   ❌ Error eliminando bloqueo: {e}")
                return False
        return True

# ================= VENTANA DE CARPETA OCUPADA =================
def mostrar_etiqueta_ocupada(info_bloqueo, aufnr, ruta_base, lock_manager=None):
    resultado = {"accion": "regresar"}

    root = tk.Tk()
    root.withdraw()

    ventana = tk.Toplevel(root)
    ventana.geometry("750x600")
    ventana.configure(bg=COLORES["fondo_principal"])
    ventana.resizable(False, False)
    ventana.attributes('-topmost', True)

    ventana.update_idletasks()
    x = (ventana.winfo_screenwidth() // 2) - 375
    y = (ventana.winfo_screenheight() // 2) - 300
    ventana.geometry(f"+{x}+{y}")

    marco = tk.Frame(
        ventana,
        bg=COLORES["fondo_secundario"],
        bd=3,
        relief="groove"
    )
    marco.pack(fill="both", expand=True, padx=20, pady=20)

    tk.Label(
        marco,
        text="🔒 ETIQUETA OCUPADA POR OTRA ESTACIÓN",
        bg=COLORES["fondo_secundario"],
        fg=COLORES["acento_rojo"],
        font=("Arial", 22, "bold"),
        pady=15
    ).pack()

    tk.Label(
        marco,
        text="⚠️",
        bg=COLORES["fondo_secundario"],
        fg=COLORES["alerta"],
        font=("Arial", 48, "bold")
    ).pack()

    frame_info = tk.Frame(marco, bg=COLORES["fondo_terciario"], relief="ridge", bd=2)
    frame_info.pack(fill="x", padx=20, pady=15)

    tk.Label(
        frame_info,
        text=f"📋 Orden que está imprimiendo: {info_bloqueo.get('aufnr', 'Desconocida')}",
        bg=COLORES["fondo_terciario"],
        fg=COLORES["acento_amarillo"],
        font=("Consolas", 13, "bold"),
        anchor="w"
    ).pack(fill="x", padx=10, pady=5)

    tk.Label(
        frame_info,
        text=f"👤 Usuario: {info_bloqueo.get('username', 'Desconocido')}",
        bg=COLORES["fondo_terciario"],
        fg=COLORES["info"],
        font=("Consolas", 12),
        anchor="w"
    ).pack(fill="x", padx=10, pady=5)

    tk.Label(
        frame_info,
        text=f"📅 Inicio: {info_bloqueo.get('fecha_adquisicion', 'Desconocida')}",
        bg=COLORES["fondo_terciario"],
        fg=COLORES["info"],
        font=("Consolas", 12),
        anchor="w"
    ).pack(fill="x", padx=10, pady=5)

    lbl_tiempo_restante = tk.Label(
        frame_info,
        text="⏰ Calculando tiempo restante...",
        bg=COLORES["fondo_terciario"],
        fg=COLORES["alerta"],
        font=("Consolas", 12, "bold"),
        anchor="w"
    )
    lbl_tiempo_restante.pack(fill="x", padx=10, pady=5)

    after_id = None
    ventana_activa = True

    def actualizar_tiempo():
        nonlocal after_id

        if not ventana_activa or not ventana.winfo_exists():
            return

        try:
            ruta_hash = hashlib.md5(ruta_base.lower().replace('\\', '/').encode()).hexdigest()[:12]
            nombre_carpeta = Path(ruta_base).name.replace(' ', '_')
            lock_filename = f".LOCK_{ruta_hash}_{nombre_carpeta}"
            lock_path = Path(ruta_base) / lock_filename

            if lock_path.exists():
                with open(lock_path, 'r', encoding='utf-8') as f:
                    lock_data = json.load(f)

                fecha_expiracion = datetime.strptime(lock_data['fecha_expiracion'], '%Y-%m-%d %H:%M:%S')
                ahora = datetime.now()
                tiempo_restante = (fecha_expiracion - ahora).total_seconds()

                if tiempo_restante > 0:
                    minutos = int(tiempo_restante // 60)
                    segundos = int(tiempo_restante % 60)

                    if ventana.winfo_exists():
                        lbl_tiempo_restante.config(
                            text=f"⏰ Tiempo restante de bloqueo: {minutos} minutos {segundos} segundos",
                            fg=COLORES["alerta"]
                        )

                    if ventana_activa and ventana.winfo_exists():
                        after_id = ventana.after(1000, actualizar_tiempo)
                else:
                    if ventana.winfo_exists():
                        lbl_tiempo_restante.config(
                            text="✅ ¡BLOQUEO EXPIRADO! La carpeta ya está disponible.",
                            fg=COLORES["exito"]
                        )
            else:
                if ventana.winfo_exists():
                    lbl_tiempo_restante.config(
                        text="✅ ¡BLOQUEO ELIMINADO! La carpeta está libre.",
                        fg=COLORES["exito"]
                    )
        except Exception as e:
            if ventana_activa and ventana.winfo_exists():
                after_id = ventana.after(5000, actualizar_tiempo)

    def regresar():
        print("\n🏠 Regresando al inicio - Ingrese una nueva orden...")
        resultado["accion"] = "regresar"
        cerrar_ventana()

    def cerrar_ventana():
        nonlocal ventana_activa, after_id

        ventana_activa = False

        if after_id:
            try:
                ventana.after_cancel(after_id)
            except:
                pass

        try:
            if ventana.winfo_exists():
                ventana.destroy()
        except:
            pass

        try:
            if root.winfo_exists():
                root.destroy()
        except:
            pass

    btn_regresar = tk.Button(
        marco,
        text="🏠 REGRESAR AL INICIO",
        bg=COLORES["acento_rojo"],
        fg="white",
        font=("Arial", 18, "bold"),
        width=20,
        height=2,
        command=regresar
    )
    btn_regresar.pack(pady=20)

    tk.Label(
        marco,
        text="💡 La Etiqueta está siendo utilizada por otra estación.\n   Por favor, ingrese una orden diferente asta que la etiqueta sea liberada.",
        bg=COLORES["fondo_secundario"],
        fg=COLORES["info"],
        font=("Arial", 11),
        wraplength=650,
        justify="center"
    ).pack(pady=10)

    actualizar_tiempo()

    ventana.protocol("WM_DELETE_WINDOW", regresar)
    ventana.grab_set()
    ventana.focus_set()
    root.wait_window(ventana)

    return resultado["accion"]

def limpiar_bloqueos_expirados(ruta_base):
    try:
        lock_files = list(Path(ruta_base).glob(".LOCK_*"))
        eliminados = 0

        for lock_file in lock_files:
            try:
                with open(lock_file, 'r', encoding='utf-8') as f:
                    lock_data = json.load(f)

                fecha_expiracion = datetime.strptime(lock_data['fecha_expiracion'], '%Y-%m-%d %H:%M:%S')
                if datetime.now() > fecha_expiracion:
                    lock_file.unlink()
                    eliminados += 1
                    print(f"   🧹 Lock expirado eliminado: {lock_file.name}")

            except Exception as e:
                print(f"   ⚠️ Error procesando {lock_file.name}: {e}")

        if eliminados > 0:
            print(f"   ✅ Limpiados {eliminados} bloqueos expirados")

    except Exception as e:
        print(f"   ❌ Error limpiando bloqueos: {e}")

# ================= FUNCIÓN PRINCIPAL MAIN =================
def main():
    instance_controller = SingleInstanceController()
    if not instance_controller.check_instance():
        logger.info("Programa ya en ejecución en esta computadora. Saliendo...")
        sys.exit(0)

    limites = EtiquetaLimits(
        max_por_lote=MAX_ETIQUETAS_POR_LOTE,
        min_por_lote=MIN_ETIQUETAS_POR_LOTE,
        max_diario=LIMITE_DIARIO_ETIQUETAS,
        max_semanal=LIMITE_SEMANAL_ETIQUETAS
    )
    counter = EtiquetaCounter(limites)
    lock_manager = FileLockManager()

    print("=" * 60)
    print("   SISTEMA NICELABEL - CON BLOQUEO MULTIESTACIÓN")
    print("   Y CONTROL DE INSTANCIA ÚNICA")
    print("=" * 60)
    print(f"\n📊 LÍMITES CONFIGURADOS:")
    print(f"   • Máximo por lote: {limites.max_por_lote} etiquetas")
    print(f"   • Máximo diario: {limites.max_diario or 'Sin límite'}")
    print(f"   • Máximo semanal: {limites.max_semanal or 'Sin límite'}")
    print(f"\n🖥️ IDENTIFICADOR DE ESTA ESTACIÓN:")
    print(f"   • {lock_manager.station_id}")
    print("=" * 60)

    ventanas = VentanasBloqueoSimplificadas()
    location_manager = LocationManager()

    while True:
        try:
            aufnr = pedir_aufnr_con_boton_visual()
            logger.info(f"main() recibió aufnr: '{aufnr}'")

            if aufnr is None:
                logger.info("aufnr es None, continuando...")
                continue

            if aufnr == "salir":
                logger.info("Usuario solicitó salir")
                print("Saliendo...")
                break

            aufnr = aufnr.strip()
            logger.info(f"Procesando orden: '{aufnr}'")

            if not aufnr:
                print("AUFNR vacío, reintentando...")
                continue

            print(f"\n🔍 Buscando AUFNR: {aufnr}")

            try:
                conn = pyodbc.connect(CONN_STR)
                cursor = conn.cursor()

                cursor.execute("""
                    SELECT COUNT(*) + 0
                    FROM dbo.Z_ProdOrder
                    WHERE AUFNR <= ?
                """, (aufnr,))
                fila_sql = cursor.fetchone()[0]

                cursor.execute("""
                    SELECT 
                        p.AUFNR,
                        p.SAPMaterialNo,
                        p.NoPartCliente
                    FROM dbo.Z_ProdOrder p
                    WHERE p.AUFNR = ?
                """, (aufnr,))

                resultado = cursor.fetchone()
                cursor.close()
                conn.close()

            except Exception as e:
                print(f"❌ Error SQL: {e}")
                messagebox.showerror("Error", f"❌ Error al conectar con SQL Server: {e}")
                continue

            if not resultado:
                messagebox.showerror(
                    "Orden no encontrada",
                    f"No se encontró la orden de producción.\n\nOrden de producción: {aufnr}")
                continue

            aufnr_db, sap_material_no, codigo_cliente = resultado
            print(f"✅ AUFNR encontrado: {aufnr_db}")
            print(f"📦 Material SAP: {sap_material_no}")
            print(f"👤 Cliente: {codigo_cliente}")
            print(f"📍 Fila SQL a usar: {fila_sql}")

            cantidad_copias = pedir_cantidad_etiquetas_con_limite(aufnr_db, sap_material_no, counter)

            if cantidad_copias is None:
                continue

            cantidad_copias = int(cantidad_copias)
            print(f"🖨️ Copias a imprimir (ENTERs): {cantidad_copias}")

            stats = counter.get_stats()
            print(f"📊 Estadísticas: Diario {stats['daily_count']}/{stats['daily_limit'] or '∞'}, Semanal {stats['weekly_count']}/{stats['weekly_limit'] or '∞'}")

            print(f"\n🔍 Validando ubicaciones en Z_NLLocations...")

            if not location_manager.connect():
                messagebox.showerror("Error", "No se pudo conectar a la base de datos")
                continue

            try:
                locations = location_manager.get_locations_by_sap(sap_material_no)
                print(f"📊 Ubicaciones encontradas: {len(locations)}")

                locations_con_ruta = [loc for loc in locations if loc.get('File Location')]
                print(f"📂 Ubicaciones con ruta válida: {len(locations_con_ruta)}")

                selected_location = None
                fila_znl = None
                albaran_valor = 0
                cetichetas_valor = 0
                ruta_base = None

                ubicaciones_a_probar = []

                if len(locations_con_ruta) > 1:
                    print("⚠️ Múltiples ubicaciones encontradas - Ordenando por prioridad...")
                    ubicaciones_a_probar = sorted(locations_con_ruta, key=lambda x: x.get('FilaNumero', 0))
                elif len(locations_con_ruta) == 1:
                    ubicaciones_a_probar = [locations_con_ruta[0]]
                else:
                    messagebox.showerror("Error", 
                                    f"No se encontró ninguna ubicación para el material SAP: {sap_material_no}")
                    location_manager.disconnect()
                    continue

                ubicacion_encontrada = False
                for idx, loc in enumerate(ubicaciones_a_probar):
                    ruta_temp = loc.get('File Location', '')
                    fila_temp = loc.get('FilaNumero')

                    print(f"\n🔍 Probando ubicación {idx + 1} de {len(ubicaciones_a_probar)}:")
                    print(f"   📂 Ruta: {ruta_temp}")
                    print(f"   📍 Fila ZNL: {fila_temp}")

                    esta_excluida, razon = es_ruta_excluida(ruta_temp)

                    if esta_excluida:
                        print(f"   ❌ RUTA EXCLUIDA: {razon}")
                        print(f"   🔄 Intentando automáticamente con siguiente ubicación...")
                        continue
                    else:
                        print(f"   ✅ Ruta válida (no excluida)")
                        selected_location = loc
                        fila_znl = fila_temp
                        albaran_valor = loc.get('Albaran', 0)
                        cetichetas_valor = loc.get('CEtiquetas', 0)
                        ruta_base = ruta_temp
                        ubicacion_encontrada = True
                        break

                if not ubicacion_encontrada:
                    print("❌ No se encontró ninguna ubicación válida (todas están excluidas)")
                    messagebox.showerror(
                        "Error de Ubicación", 
                        f"No se encontró ninguna ubicación válida para el material SAP: {sap_material_no}\n\n"
                        f"Todas las {len(ubicaciones_a_probar)} ubicaciones están excluidas."
                    )
                    location_manager.disconnect()
                    continue

                if selected_location is None:
                    print("❌ Error: No se pudo obtener la ubicación seleccionada")
                    messagebox.showerror("Error", "No se encontró una ubicación válida para este material SAP")
                    location_manager.disconnect()
                    continue

                print(f"\n✅ Ubicación SELECCIONADA (no excluida):")
                print(f"   📂 Ruta: {ruta_base}")
                print(f"   📍 Fila ZNL: {fila_znl}")
                print(f"   📊 Albaran: {albaran_valor}")
                print(f"   📊 CEtiquetas: {cetichetas_valor}")

                puede_imprimir, mensaje_tipo = validar_tipo_etiqueta(albaran_valor)

                if not puede_imprimir:
                    color_detectado = "AZUL" if albaran_valor == 1 else "BLANCA"

                    print(f"\n🚫 ETIQUETA BLOQUEADA: {color_detectado}")
                    print(f"   Esta estación solo imprime: {COLOR_PERMITIDO}")

                    mostrar_etiqueta_bloqueada_por_color(
                        color_etiqueta=color_detectado,
                        color_permitido=COLOR_PERMITIDO,
                        aufnr=aufnr_db,
                        sap_material=sap_material_no
                    )

                    try:
                        lock_manager.liberar_bloqueo()
                    except:
                        pass

                    ventanas.cerrar()
                    bloqueador.desactivar_bloqueo_teclado()
                    bloqueador.desactivar_bloqueo_mouse()

                    print("\n🔄 Regresando al inicio para nueva orden...")
                    continue
                else:
                    color_ok = "AZUL" if albaran_valor == 1 else "BLANCA"
                    print("\n" + "=" * 70)
                    print(f"✅ ETIQUETA PERMITIDA: {color_ok} (Albaran={albaran_valor})")
                    if albaran_valor == 1:
                        print(f"   📍 Coordenada especial: ({COORD_X_ALBARAN}, {COORD_Y_ALBARAN})")
                    print("=" * 70 + "\n")

            except Exception as e:
                print(f"❌ Error en búsqueda ZNL: {e}")
                import traceback
                traceback.print_exc()
                location_manager.disconnect()
                continue
            finally:
                location_manager.disconnect()

            print(f"\n🔍 Verificando ruta: {ruta_base}")

            # ===== 1. PRIMERO: Verificar si la ruta está EXCLUIDA =====
            esta_excluida, razon_exclusion = es_ruta_excluida(ruta_base)

            if esta_excluida:
                print(f"❌ RUTA EXCLUIDA: {razon_exclusion}")
                if MOSTRAR_ADVERTENCIA_RUTA_EXCLUIDA:
                    messagebox.showwarning(
                        "Ruta Excluida", 
                        f"⚠️ No se puede procesar esta orden porque la ruta está excluida.\n\n"
                        f"📂 Ruta: {ruta_base}\n"
                        f"🚫 Razón: {razon_exclusion}\n\n"
                        f"La impresión no continuará."
                    )
                lock_manager.liberar_bloqueo()
                continue

            # ===== 2. DESPUÉS: Verificar si la ruta requiere CONTRASEÑA =====
            if not validar_ruta_protegida(ruta_base):
                print("🔄 Regresando al inicio para nueva orden...")
                ventanas.cerrar()
                bloqueador.desactivar_bloqueo_teclado()
                bloqueador.desactivar_bloqueo_mouse()
                lock_manager.liberar_bloqueo()
                continue

            # ===== VERIFICACIÓN DE BLOQUEO MULTIESTACIÓN =====
            print("\n" + "=" * 70)
            print("🔒 SISTEMA DE BLOQUEO MULTIESTACIÓN - POR CARPETA")
            print("=" * 70)

            esta_bloqueado, info_bloqueo, mensaje = lock_manager.verificar_bloqueo_activo(ruta_base, aufnr_db)

            if esta_bloqueado:
                print(f"\n❌ {mensaje}")
                print(f"   La carpeta {ruta_base} está siendo usada por: {info_bloqueo.get('hostname', 'Desconocida')}")
                print(f"   Orden que está imprimiendo: {info_bloqueo.get('aufnr', 'Desconocida')}")
                print(f"   Tu orden: {aufnr_db}")

                accion = mostrar_etiqueta_ocupada(info_bloqueo, aufnr_db, ruta_base, lock_manager)

                ventanas.cerrar()
                bloqueador.desactivar_bloqueo_teclado()
                bloqueador.desactivar_bloqueo_mouse()

                print("\n🏠 Regresando al inicio para nueva orden...")
                continue

            print(f"\n✅ No hay bloqueo en la carpeta - Procediendo a adquirir bloqueo...")

            exito, mensaje_bloqueo, info = lock_manager.adquirir_bloqueo(ruta_base, aufnr_db, sap_material_no, timeout=3)

            if not exito:
                print(f"\n❌ {mensaje_bloqueo}")
                messagebox.showwarning("No se pudo adquirir bloqueo", mensaje_bloqueo)

                print("\n🔄 Regresando al inicio...")
                ventanas.cerrar()
                bloqueador.desactivar_bloqueo_teclado()
                bloqueador.desactivar_bloqueo_mouse()
                continue

            print(f"\n✅ {mensaje_bloqueo}")
            print(f"   Archivo lock creado en: {lock_manager.lock_file_path}")

            time.sleep(0.5)
            if lock_manager.lock_file_path and lock_manager.lock_file_path.exists():
                print(f"   ✅ CONFIRMADO: Carpeta bloqueada exclusivamente para esta estación")
            else:
                print(f"   ❌ ERROR: No se pudo crear el archivo lock")
                continue

            if not os.path.exists(ruta_base):
                messagebox.showerror("Error", f"La ruta no existe: {ruta_base}")
                lock_manager.liberar_bloqueo()
                continue

            archivos_excel = []
            for archivo in os.listdir(ruta_base):
                if archivo.lower().endswith(('.xls', '.xlsx')):
                    archivos_excel.append(archivo)

            if not archivos_excel:
                messagebox.showerror("Error", f"No hay archivos Excel en la ruta: {ruta_base}")
                lock_manager.liberar_bloqueo()
                continue

            archivo_path = os.path.join(ruta_base, archivos_excel[0])
            if len(archivos_excel) > 1:
                print(f"⚠️ Múltiples archivos Excel, usando el primero: {archivos_excel[0]}")

            print(f"📂 Procesando archivo: {os.path.basename(archivo_path)}")

            df, error = leer_excel_simple(archivo_path)

            if error:
                print(f"❌ Error leyendo Excel: {error}")
                messagebox.showerror(
                    "Error de Excel", 
                    f"No se pudo leer el archivo.\n\n{error}\n\n"
                    f"Archivo: {os.path.basename(archivo_path)}"
                )
                lock_manager.liberar_bloqueo()
                continue

            if df is None or df.empty:
                print("❌ El archivo Excel está vacío")
                messagebox.showerror("Error", "El archivo Excel está vacío")
                lock_manager.liberar_bloqueo()
                continue

            print(f"📊 Columnas en Excel: {list(df.columns)}")
            print(f"📈 Total de filas: {len(df)}")

            searcher = ExcelSearcher()
            resultados_excel, sap_col = searcher.buscar_codigo_sap(df, sap_material_no)

            if resultados_excel is None:
                print(f"\n❌ No se encontró el código SAP '{sap_material_no}'")
                messagebox.showerror(
                    "Error en Excel", 
                    f"No se encontró el código SAP '{sap_material_no}' en el Excel.\n\n"
                    f"Archivo: {os.path.basename(archivo_path)}"
                )
                lock_manager.liberar_bloqueo()
                continue

            print(f"\n✅ Encontrados {len(resultados_excel)} registro(s)")

            registro_seleccionado = None
            fila_excel = None

            if len(resultados_excel) > 1:
                print(f"⚠️ Múltiples registros encontrados en Excel ({len(resultados_excel)}), mostrando selector...")

                registro_seleccionado, fila_excel = seleccionar_fila_excel(
                    resultados_excel, 
                    sap_material_no,
                    ruta_base,
                    f"Seleccionar registro Excel para SAP: {sap_material_no}"
                )

                if registro_seleccionado is None:
                    print("❌ Usuario canceló la selección de registro Excel")
                    lock_manager.liberar_bloqueo()
                    continue

                print(f"✅ Registro Excel seleccionado - Fila Excel: {fila_excel}")

            elif len(resultados_excel) == 1:
                registro_seleccionado = resultados_excel.iloc[0]
                fila_excel = registro_seleccionado['FilaExcel']
                print(f"✅ Único registro encontrado - Fila Excel: {fila_excel}")

            archivos_nlbl = [f for f in os.listdir(ruta_base) if f.lower().endswith(".nlbl")]
            if not archivos_nlbl:
                messagebox.showerror("Error", "⚠️ No hay archivos .nlbl en la ruta.")
                lock_manager.liberar_bloqueo()
                continue

            archivo_nlbl = os.path.join(ruta_base, archivos_nlbl[0])
            print(f"📄 Archivo .nlbl: {archivos_nlbl[0]}")

            print(f"\n📋 RESUMEN DE FILAS A USAR:")
            print(f"  • Fila Excel: {fila_excel}")
            print(f"  • Fila ZNL: {fila_znl}")
            print(f"  • Fila SQL: {fila_sql}")
            print(f"  • Copias (ENTERs): {cantidad_copias}")
            print(f"  • Albaran: {albaran_valor} {'(ACTIVO - Secuencia especial)' if albaran_valor == 1 else '(INACTIVO)'}")

            nombre_cliente = selected_location.get('Cliente', 'Sin cliente') if selected_location else 'Sin cliente'

            ventanas.mostrar(codigo_cliente, sap_material_no, aufnr_db, cantidad_copias, albaran_valor, nombre_cliente)
            for _ in range(5):
                ventanas.root.update()
                time.sleep(0.1)

            print("🚀 Abriendo NiceLabel...")
            print("🔒 ACTIVANDO BLOQUEO DE TECLADO Y MOUSE...")
            bloqueador.activar_bloqueo_teclado()
            bloqueador.activar_bloqueo_mouse()

            try:
                subprocess.Popen(f'start "" "{NICE_LABEL_PRINT}" "{archivo_nlbl}"', shell=True)

                print(f"⏳ Esperando {TIEMPO_CARGA_NICELABEL} segundos para que NiceLabel cargue...")

                for i in range(TIEMPO_CARGA_NICELABEL):
                    if i % 5 == 0:
                        print(f"   Cargando... {i}/{TIEMPO_CARGA_NICELABEL}s")
                    time.sleep(1)

            except Exception as e:
                print(f"⚠️ Error al abrir NiceLabel: {e}")

            print("🔍 Buscando ventana de NiceLabel...")
            ventana = esperar_ventana_nicelabel_print(timeout=30)

            if ventana:
                print("✅ Ventana encontrada, maximizando...")

                time.sleep(2)
                maximizar_por_hwnd(ventana)
                time.sleep(3)

                print("🎬 Ejecutando secuencia de teclas CON BLOQUEO...")
                ejecutar_secuencia_nicelabel_con_bloqueo(
                    ventanas,
                    fila_excel, 
                    fila_znl, 
                    fila_sql, 
                    cantidad_copias,
                    albaran_valor,
                    cetichetas_valor
                )

                print("🗑️ Cerrando NiceLabel...")
                time.sleep(5)
                cerrar_ventana(ventana)
                time.sleep(2)

                print("✅ Proceso completado exitosamente")

            else:
                print("❌ No se encontró la ventana de NiceLabel")
                messagebox.showerror("Error", "❌ No se pudo abrir NiceLabel")

            print("🔓 DESACTIVANDO BLOQUEOS...")
            bloqueador.desactivar_bloqueo_teclado()
            bloqueador.desactivar_bloqueo_mouse()

            print("🛡️ Cerrando ventanas de bloqueo...")
            ventanas.cerrar()

            print("\n🔓 Liberando bloqueo y eliminando archivo .lock...")
            lock_manager.liberar_bloqueo()

            print(f"\n{'='*70}")
            print(f"✅ IMPRESIÓN COMPLETADA EXITOSAMENTE")
            print(f"{'='*70}")

            print(f"📋 RESUMEN DE LA OPERACIÓN:")
            print(f"   • AUFNR procesado: {aufnr_db}")
            print(f"   • Código SAP: {sap_material_no}")
            print(f"   • Etiquetas impresas: {cantidad_copias}")
            print(f"   • Cliente: {codigo_cliente}")
            print(f"   • Albaran: {albaran_valor} {'(ACTIVO)' if albaran_valor == 1 else '(INACTIVO)'}")

            stats = counter.get_stats()
            print(f"\n📊 ESTADÍSTICAS DE ETIQUETAS:")
            print(f"   • Hoy: {stats['daily_count']}/{stats['daily_limit'] or '∞'}")
            print(f"   • Semana: {stats['weekly_count']}/{stats['weekly_limit'] or '∞'}")

            print(f"\n📊 DATOS UTILIZADOS:")
            print(f"   • Fila SQL usada: {fila_sql}")
            print(f"   • Fila Excel usada: {fila_excel}")
            print(f"   • Fila ZNL usada: {fila_znl}")
            print(f"   • Archivo Excel: {os.path.basename(archivo_path)}")
            print(f"   • Archivo .nlbl: {archivos_nlbl[0]}")

            if albaran_valor == 1:
                print(f"\n🎯 SECUENCIA ESPECIAL ALBARAN EJECUTADA:")
                print(f"   1. Coordenada: ({COORD_X_ALBARAN}, {COORD_Y_ALBARAN})")
                print(f"   2. Escritura fila Excel: {fila_excel}")
                print(f"   3. 8 TAB + Flecha derecha")

            print(f"\n🏁 OPERACIÓN FINALIZADA CORRECTAMENTE")
            print(f"{'='*70}")
            print("-" * 60)

        except KeyboardInterrupt:
            print("\n🛑 Interrumpido por el usuario")
            break

        except Exception as e:
            print(f"❌ Error crítico: {e}")
            import traceback
            traceback.print_exc()
            try:
                lock_manager.liberar_bloqueo()
            except:
                pass
            ventanas.cerrar()
            bloqueador.desactivar_bloqueo_teclado()
            bloqueador.desactivar_bloqueo_mouse()
            messagebox.showerror("Error Crítico", f"Ocurrió un error: {str(e)}")
            time.sleep(2)

    ventanas.cerrar()
    bloqueador.desactivar_bloqueo_teclado()
    bloqueador.desactivar_bloqueo_mouse()
    instance_controller.release()

    print("\n👋 Sistema finalizado")
    sys.exit(0)

# ================= EJECUCIÓN =================
if __name__ == "__main__":
    if os.name != 'nt':
        print("❌ Este script solo funciona en Windows")
        input("Presiona Enter para salir...")
        sys.exit(1)

    main()