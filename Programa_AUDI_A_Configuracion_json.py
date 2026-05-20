import atexit
import csv
import io
import json
import os
import re
import shutil
import signal
import sqlite3
import sys
import tempfile
import threading
import time
import tkinter as tk
import warnings
import zipfile
from datetime import datetime
from functools import lru_cache
from pathlib import Path
from tkinter import messagebox, ttk

import keyboard
import pandas as pd
import pyautogui
import pyodbc
import pyperclip
import win32api
import win32con
import win32event
import win32gui
import win32print
import winerror
from fuzzywuzzy import process
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from PIL import Image, ImageGrab, ImageTk
from pynput import mouse
from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import A4, letter
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas
warnings.filterwarnings('ignore')


# ================= CONFIGURACIÓN SQL (NUEVA) =================


COLUMNA_SAP_XLS = ["Codigo SAP", "Código SAP", "SAP Code", "CODIGO SAP", "NUMERO SAP"]


# ================= SISTEMA DE CONFIGURACIÓN CON JSON =================
class ConfigManager:
    """Gestor centralizado de configuración con JSON"""
    
    _instancia = None
    _config = None
    _config_path = None
    
    def __new__(cls):
        if cls._instancia is None:
            cls._instancia = super().__new__(cls)
            cls._instancia._inicializar()
        return cls._instancia
    
    def _inicializar(self):
        """Inicializa el gestor de configuración"""
        self._config_path = self._obtener_ruta_config()
        self._cargar_configuracion()
    
    def _obtener_ruta_config(self):
        """Obtiene la ruta del archivo de configuración"""
        if getattr(sys, 'frozen', False):
            # Si es ejecutable, buscar en la misma carpeta
            base_dir = os.path.dirname(sys.executable)
        else:
            base_dir = os.path.dirname(os.path.abspath(__file__))
        
        return os.path.join(base_dir, 'config.json')
    
    def _cargar_configuracion(self):
        """Carga la configuración desde el archivo JSON"""
        try:
            if os.path.exists(self._config_path):
                with open(self._config_path, 'r', encoding='utf-8') as f:
                    self._config = json.load(f)
                print(f"✅ Configuración cargada desde: {self._config_path}")
            else:
                print(f"⚠️ No se encontró config.json en: {self._config_path}")
                print("📝 Creando configuración por defecto...")
                self._crear_configuracion_defecto()
        except Exception as e:
            print(f"❌ Error cargando configuración: {e}")
            self._crear_configuracion_defecto()
    
    
    def guardar_configuracion(self):
        """Guarda la configuración actual en el archivo JSON"""
        try:
            with open(self._config_path, 'w', encoding='utf-8') as f:
                json.dump(self._config, f, indent=4, ensure_ascii=False)
            print(f"💾 Configuración guardada en: {self._config_path}")
            return True
        except Exception as e:
            print(f"❌ Error guardando configuración: {e}")
            return False
    
    def get(self, key, default=None):
        """Obtiene un valor de configuración usando notación de puntos"""
        keys = key.split('.')
        value = self._config
        try:
            for k in keys:
                value = value[k]
            return value
        except (KeyError, TypeError):
            return default
    
    def set(self, key, value):
        """Establece un valor de configuración usando notación de puntos"""
        keys = key.split('.')
        config = self._config
        for k in keys[:-1]:
            if k not in config:
                config[k] = {}
            config = config[k]
        config[keys[-1]] = value
        self.guardar_configuracion()
    
    def get_estacion_actual(self):
        """Obtiene la configuración de la estación actual"""
        estacion_id = self.get('estacion_actual')
        if estacion_id:
            return self.get(f'estaciones.{estacion_id}', {})
        return {}
    
    def get_ruta_base(self):
        """Obtiene la ruta base de la estación actual"""
        estacion = self.get_estacion_actual()
        return estacion.get('ruta_base', '')
    
    def get_archivo_nlbl(self):
        """Obtiene el nombre del archivo .nlbl para la estación actual"""
        estacion = self.get_estacion_actual()
        if estacion.get('archivo_etiqueta_nlbl'):
            return estacion['archivo_etiqueta_nlbl']
        
        # Si no hay archivo específico, usar nombre por defecto
        return "etiqueta.nlbl"
    
    def get_ruta_completa_nlbl(self):
        """Obtiene la ruta completa al archivo .nlbl"""
        ruta_base = self.get_ruta_base()
        archivo_nlbl = self.get_archivo_nlbl()
        
        if ruta_base and archivo_nlbl:
            return os.path.join(ruta_base, archivo_nlbl)
        return None
    
    def get_contrasena_admin(self):
        """Obtiene la contraseña de administrador"""
        return self.get('seguridad.contrasena_admin', 'admin123')
    
    def get_contrasena_cerrar(self):
        """Obtiene la contraseña para cerrar el programa"""
        return self.get('seguridad.contrasena_cerrar', 'Label12')
    
    def get_connection_string(self):
        """Construye la cadena de conexión SQL desde la configuración"""
        sql = self.get('sql_server', {})
        return (
            f"DRIVER={{{sql.get('driver', 'ODBC Driver 18 for SQL Server')}}};"
            f"SERVER={sql.get('server', '10.20.10.6')};"
            f"DATABASE={sql.get('database', 'PVLSAP')};"
            f"UID={sql.get('username', 'NicelabelDB')};"
            f"PWD={sql.get('password', 'Papal0apan')};"
            f"Encrypt={sql.get('encrypt', 'yes')};"
            f"TrustServerCertificate={sql.get('trust_certificate', 'yes')};"
        )


# Crear instancia global del gestor de configuración
config_manager = ConfigManager()

# Actualizar constantes globales con valores de configuración
CONTRASENA_CORRECTA = config_manager.get_contrasena_admin()
CONTRASENA_CERRAR = config_manager.get_contrasena_cerrar()
CONN_STR = config_manager.get_connection_string()
ARCHIVO_DB_PRINCIPAL = config_manager.get('base_datos_local.archivo_db_principal', 'auditek_sistema.db')
ARCHIVO_SESION = config_manager.get('base_datos_local.archivo_sesion', 'sesion_guardada.db')
TIEMPO_BLOQUEO_ESCRITURA = config_manager.get('tiempos.bloqueo_escritura', 1.5)
TIEMPO_BLOQUEO_TAB = config_manager.get('tiempos.bloqueo_tab', 1.0)
TIEMPO_BLOQUEO_ENTER = config_manager.get('tiempos.bloqueo_enter', 1.0)
COORD_X = config_manager.get('coordenadas.campo_fila_excel.x', 230)
COORD_Y = config_manager.get('coordenadas.campo_fila_excel.y', 1015)


# ================= CLASE LocationManager (COPIADA DEL PRIMER PROGRAMA) =================
class LocationManager:
    def __init__(self):
        self.conn_str = config_manager.get_connection_string()  # Usar configuración
        self.conn = None
        self.cursor = None
        self._is_connected = False
        
    def connect(self):
        """Establecer conexión con la base de datos"""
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
        """Cerrar conexión de manera segura"""
        try:
            if self.cursor:
                try:
                    self.cursor.close()
                except:
                    pass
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
        """Buscar todas las ubicaciones para un código SAP con posición REAL"""
        try:
            if not self._is_connected:
                if not self.connect():
                    return []
            
            query = """
            WITH TodasUbicacionesOrdenadas AS (
                SELECT 
                    ROW_NUMBER() OVER (
                        ORDER BY 
                            CASE 
                                WHEN ISNUMERIC(SerialEtiqueta) = 1 
                                THEN CAST(SerialEtiqueta AS INT)
                                ELSE 999999
                            END ASC
                    ) as FilaRealCompleta,
                    SAPMaterialNo,
                    FileLocation,
                    SerialEtiqueta
                FROM dbo.Z_NLLocations
                WHERE FileLocation IS NOT NULL 
                    AND SAPMaterialNo IS NOT NULL 
                    AND SAPMaterialNo != ''
            )
            SELECT 
                tua.FilaRealCompleta,
                p.NoPartCliente,
                p.SAPMaterialNo,
                tua.FileLocation,
                ISNULL(tua.SerialEtiqueta, '0') as SerialEtiqueta
            FROM dbo.Z_ProdOrder p
            LEFT JOIN TodasUbicacionesOrdenadas tua
                ON LTRIM(RTRIM(tua.SAPMaterialNo)) = LTRIM(RTRIM(p.SAPMaterialNo))
            WHERE p.SAPMaterialNo = ?
            ORDER BY tua.FilaRealCompleta ASC
            """
            
            print(f"🔍 Buscando posición REAL para SAP: {sap_code}")
            self.cursor.execute(query, sap_code)
            results = self.cursor.fetchall()
            
            records = []
            for row in results:
                record = {
                    'FilaNumero': row[0],
                    'No Part Cliente': row[1],
                    'SAP Material No': row[2],
                    'File Location': row[3],
                    'Serial Etiqueta': row[4]
                }
                records.append(record)
                
            return records
            
        except Exception as e:
            print(f"❌ Error en la consulta: {e}")
            import traceback
            traceback.print_exc()
            self.disconnect()
            return []
    
    def get_folder_name(self, file_path):
        """Obtener el nombre de la última carpeta de la ruta"""
        if not file_path:
            return "Sin nombre"
        
        path = Path(str(file_path).replace('\\', '/'))
        
        if path.suffix:
            folder_name = path.parent.name
        else:
            folder_name = path.name
            
        return folder_name if folder_name else "Sin nombre"
    
    def get_suggested_location(self, records):
        """Obtener la ubicación sugerida (menor Serial Etiqueta)"""
        if not records:
            return None
            
        try:
            sorted_records = sorted(records, 
                                  key=lambda x: int(str(x['Serial Etiqueta'])) 
                                  if str(x['Serial Etiqueta']).strip() and str(x['Serial Etiqueta']).isdigit()
                                  else float('inf'))
            return sorted_records[0]
        except:
            return records[0] if records else None
# ================= CLASE ExcelSearcher (COPIADA DEL PRIMER PROGRAMA) =================
class ExcelSearcher:
    @staticmethod
    def buscar_codigo_sap(df, codigo_sap):
        """Busca un código SAP en el DataFrame - Con información detallada"""
        print(f"\n{'='*70}")
        print(f"🔍 INICIO BÚSQUEDA EXCEL: '{codigo_sap}'")
        print(f"{'='*70}")
        
        df_busqueda = df.copy()
        
        for col in df_busqueda.columns:
            df_busqueda[col] = df_busqueda[col].astype(str).str.strip()
        
        print(f"📍 BUSCANDO EN COLUMNA 'NUMERO SAP':")
        
        if 'NUMERO SAP' not in df_busqueda.columns:
            columnas_con_sap = [col for col in df_busqueda.columns if 'SAP' in col.upper()]
            
            if columnas_con_sap:
                columna_busqueda = columnas_con_sap[0]
            else:
                columna_busqueda = df_busqueda.columns[0]
        else:
            columna_busqueda = 'NUMERO SAP'
        
        mask_exacta = df_busqueda[columna_busqueda] == codigo_sap
        resultados_exactos = df_busqueda[mask_exacta]
        
        if not resultados_exactos.empty:
            resultados_exactos = resultados_exactos.copy()
            resultados_exactos['FilaExcel'] = resultados_exactos.index + 2
            return resultados_exactos, columna_busqueda
        
        if '-' in codigo_sap:
            partes = codigo_sap.split('-')
            if len(partes) >= 2:
                parte_media = partes[1]
                mask_media = df_busqueda[columna_busqueda].str.contains(parte_media, na=False)
                resultados_media = df_busqueda[mask_media]
                
                if not resultados_media.empty:
                    resultados_media = resultados_media.copy()
                    resultados_media['FilaExcel'] = resultados_media.index + 2
                    return resultados_media, columna_busqueda
        
        return None, f"No se encontró el código SAP: {codigo_sap}"
    
    @staticmethod
    def encontrar_diferencias_completas(resultados):
        """Encuentra TODAS las diferencias entre filas duplicadas"""
        diferencias = {}
        
        if len(resultados) <= 1:
            return diferencias
        
        for col in resultados.columns:
            if col == 'FilaExcel':
                continue
                
            valores = resultados[col].fillna('').astype(str).str.strip()
            valores_unicos = valores.unique()
            valores_unicos = [v for v in valores_unicos if v != '' and v.lower() != 'nan']
            
            if len(valores_unicos) > 1:
                valores_por_fila = {}
                for idx, row in resultados.iterrows():
                    valores_por_fila[row['FilaExcel']] = row[col] if pd.notna(row[col]) else ''
                
                diferencias[col] = {
                    'valores_unicos': valores_unicos,
                    'valores_por_fila': valores_por_fila
                }
        
        return diferencias
# ================= FUNCIONES DE SELECCIÓN (COPIADAS DEL PRIMER PROGRAMA) =================
def seleccionar_ubicacion(records, window_title="Seleccionar Ubicación"):
    """Ventana para seleccionar entre múltiples ubicaciones"""
    resultado = {"seleccion": None, "fila_numero": None}
    
    ventana = tk.Tk()
    ventana.title(window_title)
    ventana.geometry("1000x650")
    ventana.configure(bg='#1a1a2e')
    ventana.resizable(True, True)
    
    x = (ventana.winfo_screenwidth() // 2) - 500
    y = (ventana.winfo_screenheight() // 2) - 325
    ventana.geometry(f"+{x}+{y}")
    
    main_frame = tk.Frame(ventana, bg='#1a1a2e', padx=20, pady=20)
    main_frame.pack(fill="both", expand=True)
    
    tk.Label(
        main_frame,
        text="📍 SELECCIONE UNA UBICACIÓN",
        bg='#1a1a2e',
        fg='#2196F3',
        font=("Arial", 16, "bold"),
        pady=10
    ).pack()
    
    tk.Label(
        main_frame,
        text=f"Se encontraron {len(records)} ubicaciones para este material",
        bg='#1a1a2e',
        fg='white',
        font=("Arial", 12),
        pady=5
    ).pack()
    
    canvas = tk.Canvas(main_frame, bg='#16213e', highlightthickness=0)
    scrollbar = tk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
    scrollable_frame = tk.Frame(canvas, bg='#16213e')
    
    scrollable_frame.bind(
        "<Configure>",
        lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
    )
    
    canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
    canvas.configure(yscrollcommand=scrollbar.set)
    
    canvas.pack(side="left", fill="both", expand=True, padx=(0, 5))
    scrollbar.pack(side="right", fill="y")
    
    manager = LocationManager()
    suggested = manager.get_suggested_location(records)
    
    seleccion_hecha = False
    
    def seleccionar_y_cerrar(record, fila_numero):
        nonlocal seleccion_hecha
        if not seleccion_hecha:
            seleccion_hecha = True
            resultado["seleccion"] = record
            resultado["fila_numero"] = fila_numero
            ventana.quit()
            ventana.destroy()
    
    def cancelar_seleccion():
        nonlocal seleccion_hecha
        if not seleccion_hecha:
            seleccion_hecha = True
            resultado["seleccion"] = None
            resultado["fila_numero"] = None
            ventana.quit()
            ventana.destroy()
    
    for i, record in enumerate(records):
        folder_name = manager.get_folder_name(record['File Location'])
        serial = record['Serial Etiqueta']
        ruta = record['File Location']
        fila_numero = record['FilaNumero']
        
        is_suggested = (record == suggested) if suggested else False
        
        bg_color = 'lightgreen' if is_suggested else '#0f3460'
        fg_color = "darkgreen" if is_suggested else "white"
        
        option_frame = tk.Frame(
            scrollable_frame,
            bg=bg_color,
            relief="groove",
            bd=2,
            padx=15,
            pady=10
        )
        option_frame.pack(fill="x", padx=10, pady=8)
        
        tk.Label(
            option_frame,
            text=f"OPCIÓN {i+1} | FILA A USAR: {fila_numero}",
            bg=bg_color,
            fg="darkgreen" if is_suggested else '#FFC107',
            font=("Arial", 12, "bold"),
            anchor="w"
        ).pack(fill="x")
        
        if is_suggested:
            tk.Label(
                option_frame,
                text="⭐ SUGERENCIA PRIORITARIA (Serial más bajo) ⭐",
                bg='lightgreen',
                fg="darkred",
                font=("Arial", 10, "bold")
            ).pack(fill="x", pady=(0, 5))
        
        info_text = f"📁 Carpeta: {folder_name}\n🔢 Serial: {serial}\n📂 Ruta: {ruta[:80]}..."
        tk.Label(
            option_frame,
            text=info_text,
            bg=bg_color,
            fg="black" if is_suggested else "white",
            font=("Consolas", 9),
            justify="left",
            anchor="w"
        ).pack(fill="x", pady=5)
        
        btn_text = "✅ SELECCIONAR ESTA UBICACIÓN" if is_suggested else f"📌 Seleccionar (Fila {fila_numero})"
        btn = tk.Button(
            option_frame,
            text=btn_text,
            bg="green" if is_suggested else '#2196F3',
            fg="white",
            font=("Arial", 10, "bold" if is_suggested else "normal"),
            command=lambda r=record, fn=fila_numero: seleccionar_y_cerrar(r, fn)
        )
        btn.pack(pady=5)
    
    cancel_frame = tk.Frame(main_frame, bg='#1a1a2e')
    cancel_frame.pack(fill="x", pady=20)
    
    tk.Button(
        cancel_frame,
        text="❌ CANCELAR",
        bg='#FF5252',
        fg="white",
        font=("Arial", 12, "bold"),
        command=cancelar_seleccion
    ).pack()
    
    ventana.protocol("WM_DELETE_WINDOW", cancelar_seleccion)
    ventana.focus_set()
    ventana.grab_set()
    ventana.mainloop()
    
    return resultado["seleccion"], resultado["fila_numero"]


def seleccionar_fila_excel(resultados, codigo_sap, window_title="Seleccionar Registro Excel"):
    """Ventana para seleccionar entre múltiples registros en Excel"""
    resultado = {"seleccion": None, "fila_excel": None}
    
    ventana = tk.Tk()
    ventana.title(window_title)
    ventana.geometry("1100x750")
    ventana.configure(bg='#1a1a2e')
    
    x = (ventana.winfo_screenwidth() // 2) - 550
    y = (ventana.winfo_screenheight() // 2) - 375
    ventana.geometry(f"+{x}+{y}")
    
    main_frame = tk.Frame(ventana, bg='#1a1a2e', padx=20, pady=20)
    main_frame.pack(fill="both", expand=True)
    
    tk.Label(
        main_frame,
        text="📊 SELECCIONE UN REGISTRO DEL EXCEL",
        bg='#1a1a2e',
        fg='#4CAF50',
        font=("Arial", 16, "bold"),
        pady=10
    ).pack()
    
    tk.Label(
        main_frame,
        text=f"Código SAP: {codigo_sap} | Registros encontrados: {len(resultados)}",
        bg='#1a1a2e',
        fg='white',
        font=("Arial", 12),
        pady=5
    ).pack()
    
    searcher = ExcelSearcher()
    diferencias = searcher.encontrar_diferencias_completas(resultados)
    
    if diferencias:
        diff_frame = tk.Frame(main_frame, bg='#0f3460', relief="ridge", bd=2)
        diff_frame.pack(fill="x", padx=10, pady=10)
        
        tk.Label(
            diff_frame,
            text="⚠️  DIFERENCIAS ENCONTRADAS ENTRE REGISTROS:",
            bg='#0f3460',
            fg='#FFC107',
            font=("Arial", 12, "bold"),
            pady=10
        ).pack()
        
        for col, diff_info in diferencias.items():
            valores_text = ", ".join(diff_info['valores_unicos'])
            
            diff_item_frame = tk.Frame(diff_frame, bg='#0f3460')
            diff_item_frame.pack(fill="x", padx=20, pady=2)
            
            tk.Label(
                diff_item_frame,
                text=f"📌 {col}:",
                bg='#0f3460',
                fg='white',
                font=("Arial", 10, "bold"),
                anchor="w"
            ).pack(fill="x")
            
            tk.Label(
                diff_item_frame,
                text=f"   Valores distintos: {valores_text}",
                bg='#0f3460',
                fg='#FFC107',
                font=("Consolas", 9),
                anchor="w"
            ).pack(fill="x")
    
    canvas = tk.Canvas(main_frame, bg='#16213e')
    scrollbar = tk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
    scrollable_frame = tk.Frame(canvas, bg='#16213e')
    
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
        
        option_frame = tk.Frame(
            scrollable_frame,
            bg='#0f3460',
            relief="ridge",
            bd=1,
            padx=15,
            pady=10
        )
        option_frame.pack(fill="x", padx=10, pady=8)
        
        tk.Label(
            option_frame,
            text=f"📄 REGISTRO {idx + 1} (Fila Excel: {fila_excel})",
            bg='#0f3460',
            fg='#FFC107',
            font=("Arial", 12, "bold"),
            anchor="w"
        ).pack(fill="x")
        
        important_cols = [col for col in fila.index if col != 'FilaExcel'][:5]
        
        for col in important_cols:
            if col in fila:
                valor = str(fila[col])
                if valor and valor.lower() != 'nan':
                    tk.Label(
                        option_frame,
                        text=f"   • {col}: {valor[:50]}{'...' if len(valor) > 50 else ''}",
                        bg='#0f3460',
                        fg='white',
                        font=("Consolas", 9),
                        anchor="w",
                        justify="left"
                    ).pack(fill="x")
        
        tk.Button(
            option_frame,
            text=f"✅ SELECCIONAR (Fila {fila_excel})",
            bg='#4CAF50',
            fg="white",
            font=("Arial", 10, "bold"),
            command=lambda f=fila, fe=fila_excel: seleccionar_registro(f, fe)
        ).pack(pady=5)
    
    cancel_frame = tk.Frame(main_frame, bg='#1a1a2e')
    cancel_frame.pack(fill="x", pady=20)
    
    tk.Button(
        cancel_frame,
        text="❌ CANCELAR OPERACIÓN",
        bg='#FF5252',
        fg="white",
        font=("Arial", 12, "bold"),
        command=cancelar_seleccion
    ).pack()
    
    ventana.protocol("WM_DELETE_WINDOW", cancelar_seleccion)
    ventana.focus_set()
    ventana.grab_set()
    ventana.mainloop()
    
    return resultado["seleccion"], resultado["fila_excel"]



# ---------- FUNCIONES PARA STD PACK PERSISTENTE ----------
def guardar_std_pack_persistente(std_pack, parte_fija):
    """Guarda el STD Pack de forma persistente para reusar"""
    try:
        config_path = recurso_absoluto("config_std_pack.json")
        config_data = {}
        
        if os.path.exists(config_path):
            with open(config_path, 'r', encoding='utf-8') as f:
                config_data = json.load(f)
        
        config_data[parte_fija] = {
            'std_pack': std_pack,
            'fecha_actualizacion': datetime.now().isoformat()
        }
        
        with open(config_path, 'w', encoding='utf-8') as f:
            json.dump(config_data, f, indent=2)
            
        print(f"💾 STD Pack guardado para {parte_fija}: {std_pack}")
        return True
    except Exception as e:
        print(f"❌ Error guardando STD Pack: {e}")
        return False

def cargar_std_pack_persistente(parte_fija):
    """Carga el STD Pack guardado para una parte fija"""
    try:
        config_path = recurso_absoluto("config_std_pack.json")
        
        if os.path.exists(config_path):
            with open(config_path, 'r', encoding='utf-8') as f:
                config_data = json.load(f)
            
            if parte_fija in config_data:
                return config_data[parte_fija]['std_pack']
        
        return 0
    except Exception as e:
        print(f"❌ Error cargando STD Pack: {e}")
        return 0


# ================= SISTEMA DE BLOQUEO SEPARADO =================
class BloqueadorSeparado:
    """Bloqueo separado: teclado siempre bloqueado, mouse controlado por separado"""
    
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
            'numpad add', 'numpad decimal', 'numpad enter', 'windows izquierda'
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
            #'ctrl+c',
            #'ctrl+v',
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
            'Copilot key'
        ]
        
        self.mouse_listener = None
        self.teclado_bloqueado = False
        self.mouse_bloqueado = False
        self.iniciar_monitoreo_emergencia()
        # === AGREGAR PARA DESBLOQUEO CONFIABLE ===
        self.keyboard_hooks = []  # Para rastrear hooks activos
        self.hotkeys_activas = []  # Para rastrear hotkeys activas
        
    def _on_click(self, x, y, button, pressed):
        """Bloquear clicks cuando el mouse está bloqueado"""
        if self.mouse_bloqueado:
            if button in (mouse.Button.left, mouse.Button.right, mouse.Button.middle):
                return True  # Suprime el clic
        return False  # Permite el clic
    
    def _on_scroll(self, x, y, dx, dy):
        """Bloquear scroll cuando el mouse está bloqueado"""
        if self.mouse_bloqueado:
            #print("🛑 Scroll bloqueado")
            return True  # Suprime el scroll
        return False  # Permite el scroll

    def activar_bloqueo_teclado_especial(self):
        """✅ CORRECTO - Bloquea usuario, pyautogui funciona"""
        print("🔒 Bloqueando teclado TECLADO ESPECIAL...")
        
        # Bloquear combinaciones
        for combo in self.combinaciones_peligrosas:
            try:
                keyboard.add_hotkey(combo, lambda: None, suppress=True)
                
            except:
                pass


    def activar_bloqueo_teclado(self):
        """✅ CORRECTO - Bloquea usuario, pyautogui funciona"""
        print("🔒 Bloqueando teclado...")
        
        # Bloquear teclas individuales
        for tecla in self.teclas_bloqueadas:
            try:
                keyboard.block_key(tecla)
            except:
                pass
        
        # Bloquear combinaciones
        for combo in self.combinaciones_peligrosas:
            try:
                keyboard.add_hotkey(combo, lambda: None, suppress=True)
                
            except:
                pass
    
    def desactivar_bloqueo_teclado(self):
        """✅ CORRECTO - Reinicia completamente"""
        print("🔓 Desbloqueando teclado ...")
        
        # 1. Quitar hooks
        keyboard.unhook_all()
        keyboard.unhook_all_hotkeys()
        
        # 2. REINICIAR listener (¡clave!)
        try:
            if hasattr(keyboard, '_listener'):
                keyboard._listener.stop()
                time.sleep(0.05)
                keyboard._listener.start()
        except:
            pass
        
        # 3. Limpiar estado
        try:
            keyboard._pressed_events.clear()
        except:
            pass
    
    def activar_bloqueo_mouse(self):
        if self.mouse_bloqueado:
            return
            
        print("🖱️ ACTIVANDO BLOQUEO DE MOUSE...")
        self.mouse_bloqueado = True
        
        try:
            self.mouse_listener = mouse.Listener(  # ✅ mouse viene de from pynput import mouse
                on_click=self._on_click,
                on_scroll=self._on_scroll,
                suppress=True
            )
            self.mouse_listener.start()
        except Exception as e:
            print(f"⚠️ Error al activar bloqueo de mouse: {e}")
        
        print("✅ BLOQUEO DE MOUSE ACTIVADO")
    
    def desactivar_bloqueo_mouse(self):
        """Desactivar bloqueo de mouse solamente"""
        if not self.mouse_bloqueado:
            return
            
        print("🖱️ DESACTIVANDO BLOQUEO DE MOUSE...")
        self.mouse_bloqueado = False
        
        # Detener listener de mouse
        if self.mouse_listener:
            try:
                self.mouse_listener.stop()
            except:
                pass
            self.mouse_listener = None
        
        print("✅ BLOQUEO DE MOUSE DESACTIVADO")
    
    def activar_bloqueo_completo(self):                 

                            
        """Activar bloqueo completo (teclado + mouse)"""
        self.activar_bloqueo_teclado()
        self.activar_bloqueo_mouse()
    
    def desactivar_bloqueo_completo(self):
        """Desactivar bloqueo completo (teclado + mouse)"""
        self.desactivar_bloqueo_teclado()
        self.desactivar_bloqueo_mouse()
    
    def bloquear_mouse_temporalmente(self, segundos):
        """Bloquear solo el mouse por un tiempo específico"""
        print(f"⏱️  Bloqueando mouse por {segundos} segundos...")
        self.activar_bloqueo_mouse()
        time.sleep(segundos)
        self.desactivar_bloqueo_mouse()

    def iniciar_monitoreo_emergencia(self):
        """Inicia un hilo que monitorea la combinación de desbloqueo"""
        def monitor_emergencia():
            contador_esc = 0
            ultimo_tiempo = 0
            
            while True:
                try:
                    # Verificar tecla ESC presionada
                    if keyboard.is_pressed('esc'):
                        ahora = time.time()
                        
                        # Si pasó más de 1 segundo, reiniciar contador
                        if ahora - ultimo_tiempo > 1.0:
                            contador_esc = 0
                        
                        contador_esc += 1
                        ultimo_tiempo = ahora
                        
                        # 5 ESC en menos de 3 segundos = desbloqueo
                        if contador_esc >= 5:
                            print("\n" + "="*50)
                            print("🚨 ¡DESBLOQUEO DE EMERGENCIA ACTIVADO! (5xESC)")
                            print("="*50)
                            
                            # Desbloquear todo
                            self.desactivar_bloqueo_completo()
                            
                            # Intentar mostrar mensaje
                            try:
                                import ctypes
                                ctypes.windll.user32.MessageBoxW(0,
                                    "🟢 SISTEMA DESBLOQUEADO\n\nTeclado y mouse liberados.",
                                    "DESBLOQUEO DE EMERGENCIA", 0x40)
                            except:
                                pass
                            
                            contador_esc = 0
                            time.sleep(1)
                    
                    # También monitorear Ctrl+Shift+F12 como desbloqueo rápido
                    if keyboard.is_pressed('ctrl') and keyboard.is_pressed('shift') and keyboard.is_pressed('f12'):
                        print("\n" + "="*50)
                        print("🚨 ¡DESBLOQUEO DE EMERGENCIA! (Ctrl+Shift+F12)")
                        print("="*50)
                        self.desactivar_bloqueo_completo()
                        time.sleep(1)
                    
                except Exception as e:
                    pass
                time.sleep(0.05)  # 50ms de polling
        
        # Iniciar hilo demonio
        hilo = threading.Thread(target=monitor_emergencia, daemon=True)
        hilo.start()
        print("✅ Monitor de emergencia iniciado (5xESC o Ctrl+Shift+F12)")





# ================= CREAR INSTANCIA GLOBAL DEL BLOQUEADOR =================
bloqueador = BloqueadorSeparado()
# ---------- CLASE SISTEMA AUDITEK DB (NUEVA) ----------
class SistemaAuditekDB:
    """Gestor único de toda la base de datos del sistema - SINGLETON"""
    _instancia = None
    
    def __new__(cls):
        if cls._instancia is None:
            cls._instancia = super().__new__(cls)
            cls._instancia._inicializado = False
        return cls._instancia
    
    def __init__(self):
        if not self._inicializado:
            self.db_path = recurso_absoluto(ARCHIVO_DB_PRINCIPAL)
            
            # ✅ CORRECCIÓN: Crear el esquema completo automáticamente
            self.crear_esquema_completo()
            
            # ✅ También actualizar estructura por si acaso
            self.actualizar_estructura_tablas()
            
            self._inicializado = True
            print("✅ SISTEMA DE BD INICIALIZADO (Singleton) con migración completa")
    
    def crear_esquema_completo(self):
        """Crea TODAS las tablas necesarias para el sistema"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            print("🔧 CREANDO ESQUEMA COMPLETO DE BASE DE DATOS...")
            
            # ===== TABLA 1: PRODUCTOS =====
            print("📊 Creando tabla: productos")
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS productos (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    codigo_cliente TEXT UNIQUE NOT NULL,
                    descripcion TEXT,
                    std_pack INTEGER,
                    fecha_creacion TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    activo BOOLEAN DEFAULT 1
                )
            ''')
            
            # ===== TABLA 2: ESCANEOS =====
            print("📊 Creando tabla: escaneos")
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS escaneos (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    codigo TEXT NOT NULL,
                    parte_fija TEXT,
                    sesion_id INTEGER,
                    fecha_hora TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    usuario TEXT DEFAULT 'operador',
                    valido BOOLEAN DEFAULT 1,
                    duplicado BOOLEAN DEFAULT 0,
                    scrap BOOLEAN DEFAULT 0
                )
            ''')
            
            # ===== TABLA 3: SESIONES_COMPLETADAS =====
            print("📊 Creando tabla: sesiones_completadas")
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS sesiones_completadas (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    parte_fija TEXT,
                    meta_codigos INTEGER,
                    total_escaneados INTEGER,
                    fecha_inicio TIMESTAMP,
                    fecha_fin TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    usuario TEXT,
                    estado TEXT DEFAULT 'completada'
                )
            ''')
            
            # ===== TABLA 4: SCRAP =====
            print("📊 Creando tabla: scrap_registros")
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS scrap_registros (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    codigo_pieza TEXT NOT NULL,
                    motivo_scrap TEXT NOT NULL,
                    motivo_otro TEXT,
                    fecha_hora TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    usuario TEXT,
                    observaciones TEXT
                )
            ''')
            
            # ===== TABLA 5: CONTADOR_CAJAS =====
            print("📊 Creando tabla: contador_cajas")
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS contador_cajas (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    numero_caja INTEGER NOT NULL,
                    codigo_identificador TEXT UNIQUE,
                    parte_fija TEXT,
                    total_escaneados INTEGER,
                    fecha_completado TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    usuario TEXT,
                    sesion_id INTEGER,
                    activa BOOLEAN DEFAULT 1
                )
            ''')
            
            # ===== TABLA 6: CAJA_VIRTUAL =====
            print("📊 Creando tabla: caja_virtual")
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS caja_virtual (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    id_caja INTEGER NOT NULL,
                    codigo TEXT NOT NULL,
                    parte_fija TEXT,
                    fecha_hora TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    usuario TEXT DEFAULT 'operador',
                    FOREIGN KEY (id_caja) REFERENCES contador_cajas(id)
                )
            ''')
            
            conn.commit()
            
            # ===== CREAR ÍNDICES =====
            print("🔧 Creando índices para búsquedas rápidas...")
            
            cursor.execute('CREATE INDEX IF NOT EXISTS idx_productos_codigo ON productos(codigo_cliente)')
            cursor.execute('CREATE INDEX IF NOT EXISTS idx_escaneos_codigo ON escaneos(codigo)')
            cursor.execute('CREATE INDEX IF NOT EXISTS idx_escaneos_fecha ON escaneos(fecha_hora)')
            cursor.execute('CREATE INDEX IF NOT EXISTS idx_escaneos_parte ON escaneos(parte_fija)')
            cursor.execute('CREATE INDEX IF NOT EXISTS idx_escaneos_duplicado ON escaneos(duplicado)')
            cursor.execute('CREATE INDEX IF NOT EXISTS idx_scrap_codigo ON scrap_registros(codigo_pieza)')
            cursor.execute('CREATE INDEX IF NOT EXISTS idx_cajas_identificador ON contador_cajas(codigo_identificador)')
            cursor.execute('CREATE INDEX IF NOT EXISTS idx_cajas_numero ON contador_cajas(numero_caja)')
            cursor.execute('CREATE INDEX IF NOT EXISTS idx_cajas_activa ON contador_cajas(activa)')
            cursor.execute('CREATE INDEX IF NOT EXISTS idx_caja_virtual_id_caja ON caja_virtual(id_caja)')
            cursor.execute('CREATE INDEX IF NOT EXISTS idx_caja_virtual_codigo ON caja_virtual(codigo)')
            
            conn.commit()
            conn.close()
            print("✅ Base de datos completa creada con todas las tablas")
            
        except Exception as e:
            print(f"❌ Error crítico creando esquema: {e}")
            import traceback
            traceback.print_exc()


    def actualizar_estructura_tablas(self):
        """Actualiza la estructura de las tablas existentes si es necesario"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='contador_cajas'")
            if cursor.fetchone():
                cursor.execute("PRAGMA table_info(contador_cajas)")
                columnas = [col[1] for col in cursor.fetchall()]
                
                if 'codigo_identificador' not in columnas:
                    print("🔧 Actualizando tabla contador_cajas: agregando columna codigo_identificador...")
                    cursor.execute('''
                        ALTER TABLE contador_cajas 
                        ADD COLUMN codigo_identificador TEXT UNIQUE
                    ''')
                
                if 'activa' not in columnas:
                    print("🔧 Actualizando tabla contador_cajas: agregando columna activa...")
                    cursor.execute('''
                        ALTER TABLE contador_cajas 
                        ADD COLUMN activa BOOLEAN DEFAULT 1
                    ''')
                
                cursor.execute('''
                    UPDATE contador_cajas 
                    SET codigo_identificador = 'PAR' || printf('%04d', numero_caja) || '_' || strftime('%y%m%d', fecha_completado),
                        activa = 1
                    WHERE codigo_identificador IS NULL
                ''')
            
            conn.commit()
            conn.close()
            print("✅ Estructura de tablas actualizada")
            
        except Exception as e:
            print(f"❌ Error actualizando estructura: {e}")

    def guardar_codigo_en_caja_virtual(self, codigo, id_caja, parte_fija=None, usuario='operador'):
        """Guarda un código en la caja virtual con un ID específico"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute('''
                INSERT INTO caja_virtual (id_caja, codigo, parte_fija, usuario)
                VALUES (?, ?, ?, ?)
            ''', (id_caja, codigo, parte_fija, usuario))
            
            conn.commit()
            conn.close()
            print(f"📦 Código guardado en caja virtual #{id_caja}: {codigo}")
            return True
            
        except Exception as e:
            print(f"❌ Error guardando en caja virtual: {e}")
            return False
    
    def obtener_codigos_por_id_caja(self, id_caja):
        """Obtiene todos los códigos de una caja virtual específica"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute('''
                SELECT codigo, fecha_hora, usuario 
                FROM caja_virtual 
                WHERE id_caja = ? 
                ORDER BY fecha_hora
            ''', (id_caja,))
            
            codigos = cursor.fetchall()
            conn.close()
            return codigos
            
        except Exception as e:
            print(f"❌ Error obteniendo códigos de caja virtual: {e}")
            return []
    
    def eliminar_caja_virtual(self, id_caja):
        """Elimina todos los códigos de una caja virtual"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute('SELECT COUNT(*) FROM caja_virtual WHERE id_caja = ?', (id_caja,))
            total = cursor.fetchone()[0]
            
            cursor.execute('DELETE FROM caja_virtual WHERE id_caja = ?', (id_caja,))
            
            conn.commit()
            conn.close()
            
            print(f"🗑️ Eliminada caja virtual #{id_caja}: {total} códigos")
            return total
            
        except Exception as e:
            print(f"❌ Error eliminando caja virtual: {e}")
            return 0

    def verificar_codigo_completo(self, codigo):
        """
        Verificación COMPLETA de un código antes de guardarlo.
        Retorna un dict con toda la información necesaria.
        """
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute('''
                SELECT e.codigo, e.fecha_hora, e.duplicado, e.scrap, e.parte_fija, e.usuario,
                    c.activa as caja_activa
                FROM escaneos e
                LEFT JOIN contador_cajas c ON e.sesion_id = c.id
                WHERE e.codigo = ? 
                ORDER BY e.fecha_hora DESC
            ''', (codigo,))
            
            resultados = cursor.fetchall()
            conn.close()
            
            if resultados:
                resultados_activos = [r for r in resultados if r[6] != 0]
                
                if not resultados_activos:
                    return {
                        'existe': False,
                        'total_veces': 0,
                        'es_duplicado': False,
                        'es_scrap': False,
                        'mensaje': '✅ Código NUEVO - Anteriormente en caja eliminada'
                    }
                
                resultados = resultados_activos
                ultimo = resultados[0]
                total_veces = len(resultados)
                
                es_duplicado = total_veces > 0
                es_scrap = any(r[3] == 1 for r in resultados)
                
                return {
                    'existe': True,
                    'total_veces': total_veces,
                    'es_duplicado': es_duplicado,
                    'es_scrap': es_scrap,
                    'primer_escaneo': resultados[-1][1] if resultados else None,
                    'ultimo_escaneo': ultimo[1],
                    'parte_fija': ultimo[4],
                    'todos_registros': resultados,
                    'mensaje': self.generar_mensaje_duplicado(codigo, resultados, es_scrap)
                }
            
            return {
                'existe': False,
                'total_veces': 0,
                'es_duplicado': False,
                'es_scrap': False,
                'mensaje': '✅ Código NUEVO - No encontrado en base de datos'
            }
            
        except Exception as e:
            print(f"❌ Error verificando código completo: {e}")
            return {
                'existe': False,
                'error': str(e),
                'mensaje': 'Error al verificar en base de datos'
            }

    def generar_mensaje_duplicado(self, codigo, registros, es_scrap):
        """Genera mensaje descriptivo sobre el estado del código"""
        if es_scrap:
            return f"🚫 Código marcado como SCRAP - No puede ser escaneado"
        
        total = len(registros)
        
        if total == 1:
            primer = registros[0]
            fecha = primer[1]
            return f"⚠️ Códivo escaneado 1 vez anteriormente ({fecha})"
        
        primer = registros[-1]
        ultimo = registros[0]
        
        return f"""🚫 CÓDIGO DUPLICADO
Total de veces escaneado: {total} veces
Primera vez: {primer[1]}
Última vez: {ultimo[1]}"""
    
    def guardar_escaneo(self, codigo, parte_fija=None, usuario='operador', sesion_id=None, es_duplicado_sesion=False):
        """
        Guarda un escaneo en la BD con lógica clara.
        es_duplicado_sesion = True si ya fue escaneado en ESTA sesión actual
        """
        try:
            info = self.verificar_codigo_completo(codigo)
            
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            duplicado_bd = info['existe']
            
            cursor.execute('''
                INSERT INTO escaneos (codigo, parte_fija, usuario, sesion_id, duplicado, scrap)
                VALUES (?, ?, ?, ?, ?, ?)
            ''', (
                codigo, 
                parte_fija, 
                usuario, 
                sesion_id,
                1 if (duplicado_bd or es_duplicado_sesion) else 0,
                1 if info['es_scrap'] else 0
            ))
            
            escaneo_id = cursor.lastrowid
            conn.commit()
            conn.close()
            
            print(f"📝 Escaneo guardado - ID: {escaneo_id}, "
                f"Sesión ID: {sesion_id}, "
                f"Duplicado BD: {duplicado_bd}, "
                f"Duplicado Sesión: {es_duplicado_sesion}")
            
            return escaneo_id, duplicado_bd or es_duplicado_sesion
            
        except Exception as e:
            print(f"❌ Error guardando escaneo: {e}")
            return None, False
    
    def buscar_codigo_producto(self, codigo):
        """Busca un código en la tabla de productos"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute('''
                SELECT codigo_cliente, std_pack 
                FROM productos 
                WHERE codigo_cliente = ? 
                LIMIT 1
            ''', (codigo,))
            
            resultado = cursor.fetchone()
            
            if not resultado:
                cursor.execute('''
                    SELECT codigo_cliente, std_pack 
                    FROM productos 
                    WHERE codigo_cliente LIKE ? 
                    LIMIT 1
                ''', (f'%{codigo}%',))
                resultado = cursor.fetchone()
            
            conn.close()
            
            if resultado:
                return {
                    'codigo': resultado[0],
                    'std_pack': resultado[1]
                }
            return None
            
        except Exception as e:
            print(f"❌ Error buscando producto: {e}")
            return None
    
    def obtener_estadisticas(self):
        """Obtiene estadísticas básicas"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            stats = {}
            
            cursor.execute('SELECT COUNT(*) FROM productos')
            stats['total_productos'] = cursor.fetchone()[0]
            
            cursor.execute('SELECT COUNT(*) FROM escaneos WHERE duplicado = 0 AND scrap = 0')
            stats['total_escaneos'] = cursor.fetchone()[0]
            
            cursor.execute('SELECT COUNT(*) FROM escaneos WHERE duplicado = 1')
            stats['total_duplicados'] = cursor.fetchone()[0]
            
            cursor.execute('SELECT COUNT(*) FROM escaneos WHERE scrap = 1')
            stats['total_scrap'] = cursor.fetchone()[0]
            
            cursor.execute('SELECT COUNT(*) FROM sesiones_completadas')
            stats['total_sesiones'] = cursor.fetchone()[0]
            
            conn.close()
            return stats
            
        except Exception as e:
            print(f"❌ Error obteniendo estadísticas: {e}")
            return {}
    
    def eliminar_escaneo(self, codigo):
        """Elimina un escaneo de la BD"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute('SELECT COUNT(*) FROM escaneos WHERE codigo = ?', (codigo,))
            total = cursor.fetchone()[0]
            
            cursor.execute('DELETE FROM escaneos WHERE codigo = ?', (codigo,))
            
            conn.commit()
            conn.close()
            
            print(f"🗑️ Eliminados {total} registros de: {codigo}")
            return total > 0
            
        except Exception as e:
            print(f"❌ Error eliminando escaneo: {e}")
            return False
   
class ParcialesManager:
    def __init__(self, root, app_bloqueo):
        self.root = root
        self.app_bloqueo = app_bloqueo
        self.ventana_parciales = None
        self.ventana_detalle = None
        self.lista_cajas = None  # ✅ Añadir esta línea
        self.entry_codigo_scan = None  # ✅ Añadir también
        
    def cargar_cajas_activas(self):
        """Carga la lista de cajas activas"""
        try:
            # ✅ Verificación robusta
            if not hasattr(self, 'lista_cajas') or not self.lista_cajas:
                print("⚠️ lista_cajas no disponible")
                return
            
            if not self.lista_cajas.winfo_exists():
                print("⚠️ lista_cajas no existe en la ventana")
                return
            
            self.lista_cajas.delete(0, tk.END)
            
            cajas = self.app_bloqueo.contador_cajas.obtener_cajas_activas()
            
            if not cajas:
                self.lista_cajas.insert(tk.END, "📭 No hay cajas activas")
                return
            
            for caja in cajas:
                numero, codigo, parte, total, fecha = caja
                fecha_corta = fecha.split()[0] if fecha else "Sin fecha"
                texto = f"#{numero} - {codigo} - {parte} - {total} pzas - {fecha_corta}"
                self.lista_cajas.insert(tk.END, texto)
            
            print(f"📦 Cajas cargadas: {len(cajas)}")
            
        except Exception as e:
            print(f"❌ Error cargando cajas: {e}")
    
    def buscar_por_codigo(self, event=None):
        """Busca una caja por un código específico"""
        codigo = self.entry_codigo_scan.get().strip()
        
        if not codigo:
            messagebox.showwarning("Advertencia", "Ingresa un código para buscar")
            return
        
        print(f"🔍 Buscando caja con código: {codigo}")
        
        codigo_normalizado = self.app_bloqueo.normalizar_codigo(codigo)
        caja_info = self.app_bloqueo.contador_cajas.buscar_caja_por_codigo(codigo_normalizado)
        
        if caja_info:
            self.mostrar_detalle_caja(caja_info)
        else:
            messagebox.showinfo("No encontrado", 
                              f"No se encontró ninguna caja activa que contenga el código:\n\n{codigo}")
        
        self.entry_codigo_scan.delete(0, tk.END)
        self.entry_codigo_scan.focus()
    

    def solicitar_eliminar_caja(self):
        """Solicita eliminar la caja seleccionada"""
        seleccion = self.lista_cajas.curselection()
        if not seleccion:
            messagebox.showwarning("Advertencia", "Selecciona una caja para eliminar")
            return
        
        texto = self.lista_cajas.get(seleccion[0])
        
        if " - " in texto:
            partes = texto.split(" - ")
            if partes[0].startswith("#"):
                numero_caja = int(partes[0][1:])
                codigo_identificador = partes[1] if len(partes) > 1 else None
                
                if messagebox.askyesno("⚠️ CONFIRMAR ELIMINACIÓN", 
                                     f"¿Estás seguro de ELIMINAR esta caja?\n\n"
                                     f"📦 Caja: #{numero_caja}\n"
                                     f"🔖 Código: {codigo_identificador}\n\n"
                                     f"Esto liberará {partes[3]} códigos para poder ser\n"
                                     f"reutilizados en una nueva caja.\n\n"
                                     f"⚠️ Esta acción NO se puede deshacer."):
                    
                    if codigo_identificador:
                        eliminado = self.app_bloqueo.contador_cajas.eliminar_caja(
                            codigo_identificador=codigo_identificador
                        )
                    else:
                        eliminado = self.app_bloqueo.contador_cajas.eliminar_caja(
                            numero_caja=numero_caja
                        )
                    
                    if eliminado:
                        messagebox.showinfo("✅ ELIMINADA", 
                                          f"Caja #{numero_caja} eliminada exitosamente.\n\n"
                                          f"Los códigos han sido liberados y pueden\n"
                                          f"ser reutilizados en una nueva caja.")
                        
                        self.cargar_cajas_activas()
                        
                        if self.ventana_detalle and self.ventana_detalle.winfo_exists():
                            self.ventana_detalle.destroy()
                    else:
                        messagebox.showerror("Error", "No se pudo eliminar la caja")


    def confirmar_eliminacion_caja_completa(self, caja_info, ventana_parent):
        """Confirma la eliminación completa de una caja con ventana personalizada"""
        ventana_parent.destroy()  # Cerramos la ventana previa si es necesario

        ventana = tk.Toplevel(self.root)
        ventana.title("⚠️ ELIMINAR CAJA COMPLETA")
        ventana.geometry("650x1000+0+0")
        ventana.configure(bg='#fff3cd')
        ventana.attributes("-topmost", True)
        ventana.resizable(False, False)
        ventana.grab_set()
        ventana.focus_force()

        # Marco principal
        main_frame = tk.Frame(ventana, bg='#fff3cd', padx=30, pady=30)
        main_frame.pack(fill="both", expand=True)

        # Icono alerta grande
        icono = tk.Label(main_frame, text="❌", font=("Arial", 48, "bold"), bg='#fff3cd', fg='#dc3545')
        icono.pack(pady=(0, 10))

        # Título
        titulo = tk.Label(main_frame, text="¡Eliminar caja completa!", 
                        font=("Segoe UI", 28, "bold"), bg='#fff3cd', fg='#dc3545')
        titulo.pack(pady=(0, 20))

        # Tarjeta con detalles de la caja
        tarjeta = tk.Frame(main_frame, bg='white', padx=20, pady=20, bd=2, relief="ridge")
        tarjeta.pack(fill="both", expand=True)

        detalles = [
            ("📦 Caja:", f"#{caja_info['numero_caja']}", "#d9534f"),
            ("🔖 Código:", caja_info['codigo_identificador'], "#f0ad4e"),
            ("📊 Total piezas:", f"{caja_info['total_escaneados']}", "#5bc0de")
        ]

        for label, value, color in detalles:
            fila = tk.Frame(tarjeta, bg='white')
            fila.pack(anchor='w', pady=5)
            tk.Label(fila, text=label, font=("Segoe UI", 16, "bold"), fg=color, bg='white').pack(side="left")
            tk.Label(fila, text=value, font=("Segoe UI", 16), fg="#333333", bg='white').pack(side="left", padx=(10,0))

        # Explicación de acción
        advertencia_texto = (
            "Esta acción eliminará completamente:\n"
            "1. ❌ Todos los códigos de la caja virtual\n"
            "2. ❌ El registro de la caja\n"
            "3. ❌ Los códigos del historial\n\n"
            "Los códigos quedarán LIBERADOS para ser reutilizados.\n\n"
            "⚠️ ESTA ACCIÓN NO SE PUEDE DESHACER."
        )
        advertencia = tk.Label(main_frame, text=advertencia_texto, font=("Segoe UI", 14), bg='#fff3cd', fg="#333333", justify="left")
        advertencia.pack(pady=15)

        # Botones
        botones_frame = tk.Frame(main_frame, bg='#fff3cd')
        botones_frame.pack(pady=10)

        def confirmar():
            self.eliminar_caja_completa(caja_info)
            ventana.destroy()

        btn_confirmar = tk.Button(botones_frame, text="Confirmar eliminación", bg="#dc3545", fg="white", font=("Segoe UI", 16), width=20, command=confirmar)
        btn_confirmar.pack(side="left", padx=10)

        btn_cancelar = tk.Button(botones_frame, text="Cancelar", bg="#6c757d", fg="white", font=("Segoe UI", 16), width=15, command=ventana.destroy)
        btn_cancelar.pack(side="left", padx=10)


    def confirmar_eliminacion_caja_completa(self, caja_info, ventana_parent):
        """Confirma la eliminación completa de una caja con ventana moderna"""
        # Cierra ventana previa si aplica
        if ventana_parent and ventana_parent.winfo_exists():
            ventana_parent.destroy()

        ventana = tk.Toplevel(self.root)
        ventana.title("⚠️ ELIMINAR CAJA COMPLETA")
        ventana.geometry("750x1000+500+0")
        ventana.configure(bg='#fff3cd')
        ventana.attributes("-topmost", True)
        ventana.resizable(False, False)
        ventana.grab_set()
        ventana.focus_force()

        main_frame = tk.Frame(ventana, bg='#fff3cd', padx=30, pady=30)
        main_frame.pack(fill="both", expand=True)

        # Icono alerta
        icono = tk.Label(main_frame, text="❌", font=("Arial", 48, "bold"), bg='#fff3cd', fg='#dc3545')
        icono.pack(pady=(0, 10))

        # Título
        titulo = tk.Label(main_frame, text="¡Eliminar caja completa!", 
                        font=("Segoe UI", 28, "bold"), bg='#fff3cd', fg='#dc3545')
        titulo.pack(pady=(0, 20))

        # Tarjeta con info de la caja
        tarjeta = tk.Frame(main_frame, bg='white', padx=20, pady=20, bd=2, relief="ridge")
        tarjeta.pack(fill="both", expand=True)

        detalles = [
            ("📦 Caja:", f"#{caja_info['numero_caja']}", "#d9534f"),
            ("🔖 Código:", caja_info['codigo_identificador'], "#f0ad4e"),
            ("📊 Total piezas:", f"{caja_info['total_escaneados']}", "#5bc0de")
        ]

        for label, value, color in detalles:
            fila = tk.Frame(tarjeta, bg='white')
            fila.pack(anchor='w', pady=5)
            tk.Label(fila, text=label, font=("Segoe UI", 16, "bold"), fg=color, bg='white').pack(side="left")
            tk.Label(fila, text=value, font=("Segoe UI", 16), fg="#333333", bg='white').pack(side="left", padx=(10,0))

        advertencia_texto = (
            "Esta acción eliminará completamente:\n"
            "1. ❌ Todos los códigos de la caja virtual\n"
            "2. ❌ El registro de la caja\n"
            "3. ❌ Los códigos del historial\n\n"
            "Los códigos quedarán LIBERADOS para ser reutilizados.\n\n"
            "⚠️ ESTA ACCIÓN NO SE PUEDE DESHACER."
        )
        advertencia = tk.Label(main_frame, text=advertencia_texto, font=("Segoe UI", 14), bg='#fff3cd', fg="#333333", justify="left")
        advertencia.pack(pady=15)

        botones_frame = tk.Frame(main_frame, bg='#fff3cd')
        botones_frame.pack(pady=10)

        def confirmar():
            # Llamamos a la versión mejorada de eliminación
            try:
                print(f"🔥 ELIMINACIÓN COMPLETA DE CAJA #{caja_info['numero_caja']}")
                eliminado = self.app_bloqueo.contador_cajas.eliminar_caja(
                    codigo_identificador=caja_info['codigo_identificador']
                )

                if eliminado:
                    # Ventana de info personalizada
                    info_ventana = tk.Toplevel(self.root)
                    info_ventana.title("✅ CAJA ELIMINADA COMPLETAMENTE")
                    info_ventana.geometry("700x300+550+300")
                    info_ventana.configure(bg="#d4edda")
                    info_ventana.attributes("-topmost", True)
                    info_ventana.resizable(False, False)

                    info_frame = tk.Frame(info_ventana, bg="#d4edda", padx=20, pady=20)
                    info_frame.pack(fill="both", expand=True)

                    tk.Label(info_frame, text="✅ Caja eliminada exitosamente", font=("Segoe UI", 24, "bold"),
                            bg="#d4edda", fg="#155724").pack(pady=(0,15))

                    info_detalles = (
                        f"📦 Código: {caja_info['codigo_identificador']}\n"
                        f"📊 Total eliminado: {caja_info['total_escaneados']} códigos\n\n"
                        f"Todos los códigos han sido borrados de la base de datos."
                    )
                    tk.Label(info_frame, text=info_detalles, font=("Segoe UI", 16), bg="#d4edda", fg="#155724",
                            justify="left").pack()

                    # Botón cerrar
                    tk.Button(info_frame, text="Cerrar", font=("Segoe UI", 16), bg="#28a745", fg="white",
                            command=info_ventana.destroy).pack(pady=15)

                    # Actualizar lista de cajas
                    self.cargar_cajas_activas()

                    # Cerrar ventana detalle si estaba abierta
                    if self.ventana_detalle and self.ventana_detalle.winfo_exists():
                        self.ventana_detalle.destroy()

                else:
                    tk.messagebox.showerror("Error", "No se pudo eliminar la caja completamente")

            except Exception as e:
                tk.messagebox.showerror("Error", f"Error al eliminar caja: {str(e)}")
                print(f"❌ Error en eliminar_caja_completa: {e}")

            ventana.destroy()  # Cerramos la ventana de confirmación

        # Botones confirmación y cancelación
        btn_confirmar = tk.Button(botones_frame, text="Confirmar eliminación", bg="#dc3545", fg="white", font=("Segoe UI", 16), width=20, command=confirmar)
        btn_confirmar.pack(side="left", padx=10)

        btn_cancelar = tk.Button(botones_frame, text="Cancelar", bg="#6c757d", fg="white", font=("Segoe UI", 16), width=15, command=ventana.destroy)
        btn_cancelar.pack(side="left", padx=10)


    def eliminar_caja_desde_detalle(self, caja_info):
        """Elimina una caja desde la ventana de detalles"""
        if messagebox.askyesno("⚠️ CONFIRMAR ELIMINACIÓN", 
                             f"¿Estás seguro de ELIMINAR esta caja?\n\n"
                             f"📦 Caja: #{caja_info['numero_caja']}\n"
                             f"🔖 Código: {caja_info['codigo_identificador']}\n"
                             f"📊 Total: {caja_info['total_escaneados']} piezas\n\n"
                             f"Esto liberará todos los códigos para poder ser\n"
                             f"reutilizados en una nueva caja.\n\n"
                             f"⚠️ Esta acción NO se puede deshacer."):
            
            eliminado = self.app_bloqueo.contador_cajas.eliminar_caja(
                codigo_identificador=caja_info['codigo_identificador']
            )
            
            if eliminado:
                messagebox.showinfo("✅ ELIMINADA", 
                                  f"Caja #{caja_info['numero_caja']} eliminada exitosamente.\n\n"
                                  f"Los {caja_info['total_escaneados']} códigos han sido\n"
                                  f"liberados y pueden ser reutilizados.")
                
                if self.ventana_detalle and self.ventana_detalle.winfo_exists():
                    self.ventana_detalle.destroy()
                
                self.cargar_cajas_activas()
            else:
                messagebox.showerror("Error", "No se pudo eliminar la caja")
    
    def verificar_eliminacion_caja(self, codigo_identificador):
        """Verifica si una caja y sus códigos fueron eliminados"""
        try:
            conn = sqlite3.connect(self.app_bloqueo.sistema_db.db_path)
            cursor = conn.cursor()
            
            # Verificar si la caja existe
            cursor.execute('SELECT COUNT(*) FROM contador_cajas WHERE codigo_identificador = ?', 
                        (codigo_identificador,))
            caja_existe = cursor.fetchone()[0] > 0
            
            # Verificar códigos asociados
            cursor.execute('''
                SELECT COUNT(*) FROM escaneos e
                JOIN contador_cajas c ON e.sesion_id = c.id
                WHERE c.codigo_identificador = ?
            ''', (codigo_identificador,))
            codigos_existen = cursor.fetchone()[0]
            
            conn.close()
            
            print(f"🔍 VERIFICACIÓN ELIMINACIÓN:")
            print(f"   Caja {codigo_identificador} existe: {caja_existe}")
            print(f"   Códigos asociados: {codigos_existen}")
            
            return not caja_existe and codigos_existen == 0
            
        except Exception as e:
            print(f"❌ Error verificando eliminación: {e}")
            return False


    def mostrar_eliminacion_caja_por_codigo(self):
        """Solicita contraseña antes de permitir eliminar caja por código"""
        
        def abrir_ventana_eliminar():
            # Esta es la ventana moderna de eliminación por código
            ventana_eliminar = tk.Toplevel(self.root)
            ventana_eliminar.title("🗑️ ELIMINAR CAJA POR CÓDIGO")
            ventana_eliminar.geometry("500x350+500+300")
            ventana_eliminar.configure(bg='#f0f2f5')
            ventana_eliminar.resizable(False, False)
            # Mantener siempre al frente
            ventana_eliminar.attributes("-topmost", True)  

            # Forzar que tome el foco
            ventana_eliminar.focus_force()
            ventana_eliminar.grab_set()  # Hace que sea modal

            main_frame = tk.Frame(ventana_eliminar, bg='#f0f2f5', padx=20, pady=20)
            main_frame.pack(fill="both", expand=True)

            icono = tk.Label(main_frame, text="⚠️", font=("Arial", 40, "bold"), bg='#f0f2f5', fg='#f44336')
            icono.pack(pady=(0, 10))

            instrucciones = tk.Label(main_frame,
                                    text="Escanea un código de la caja que deseas eliminar:",
                                    font=("Segoe UI", 14, "bold"),
                                    bg='#f0f2f5', fg='#333333')
            instrucciones.pack(pady=(0, 15))

            entry_codigo = tk.Entry(main_frame, font=("Segoe UI", 14))
            entry_codigo.pack(fill="x", padx=20, pady=(0,20))
            ventana_eliminar.update_idletasks()
            entry_codigo.focus_set()

            def buscar_y_eliminar():
                codigo = entry_codigo.get().strip()
                if not codigo:
                    tk.messagebox.showwarning("Advertencia", "Ingresa un código")
                    return

                caja_info = self.app_bloqueo.contador_cajas.buscar_caja_por_codigo(codigo)
                if caja_info:
                    self.confirmar_eliminacion_caja_completa(caja_info, ventana_eliminar)
                else:
                    tk.messagebox.showinfo("No encontrado", f"No se encontró ninguna caja con el código:\n\n{codigo}")
                    entry_codigo.delete(0, tk.END)
                    entry_codigo.focus_set()

            entry_codigo.bind("<Return>", lambda e: buscar_y_eliminar())

            btn_buscar = tk.Button(main_frame, text="🔍 Buscar Caja", font=("Segoe UI", 14),
                                bg="#2196F3", fg="white", padx=15, pady=5, command=buscar_y_eliminar)
            btn_buscar.pack(pady=(0,10))

            btn_cancelar = tk.Button(main_frame, text="Cancelar", font=("Segoe UI", 14),
                                    bg="#757575", fg="white", padx=15, pady=5, command=ventana_eliminar.destroy)
            btn_cancelar.pack()

        # --- Ventana de contraseña antes de abrir la ventana de eliminar ---
        ventana_pass = tk.Toplevel(self.root)
        ventana_pass.title("🔒 Contraseña Requerida")
        ventana_pass.geometry("800x400+600+400")
        ventana_pass.attributes("-topmost", True)
        ventana_pass.resizable(False, False)

        # Mantener siempre al frente
        ventana_pass.attributes("-topmost", True)  

        # Forzar que tome el foco
        ventana_pass.focus_force()
        ventana_pass.grab_set()  # Hace que sea modal


        main_frame = tk.Frame(ventana_pass, bg="#f0f2f5", padx=20, pady=20)
        main_frame.pack(fill="both", expand=True)

        icono = tk.Label(main_frame, text="🔒", font=("Arial", 40, "bold"), bg="#f0f2f5", fg="#007bff")
        icono.pack(pady=(0,10))

        titulo = tk.Label(main_frame, text="Contraseña de administrador", font=("Segoe UI", 25, "bold"),
                        bg="#f0f2f5", fg="#333333")
        titulo.pack(pady=(0,15))

        entry_pass = ttk.Entry(main_frame, show="*", font=("Segoe UI", 22))  # Fuente más grande
        entry_pass.pack(pady=(0,10), fill="x")
        ventana_pass.update_idletasks()
        entry_pass.focus_set()

        def verificar():
            if entry_pass.get() == CONTRASENA_CORRECTA:
                ventana_pass.destroy()
                abrir_ventana_eliminar()  # Abrimos la ventana de eliminar caja
            else:
                tk.messagebox.showerror("Error", "Contraseña incorrecta")
                entry_pass.delete(0, tk.END)
                entry_pass.focus_set()

        entry_pass.bind("<Return>", lambda e: verificar())

        btn_aceptar = tk.Button(main_frame, text="Aceptar", bg="#007bff", fg="white",
                                font=("Segoe UI", 14), width=15, command=verificar)
        btn_aceptar.pack(pady=15)

        ventana_pass.grab_set()
        ventana_pass.protocol("WM_DELETE_WINDOW", lambda: ventana_pass.destroy())


        # Función para buscar y eliminar
        def buscar_y_eliminar():
            codigo = entry_codigo.get().strip()
            if not codigo:
                tk.messagebox.showwarning("Advertencia", "Ingresa un código")
                return

            caja_info = self.app_bloqueo.contador_cajas.buscar_caja_por_codigo(codigo)
            if caja_info:
                mostrar_confirmacion_eliminacion(caja_info)
            else:
                tk.messagebox.showinfo("No encontrado", f"No se encontró ninguna caja con el código:\n\n{codigo}")
                entry_codigo.delete(0, tk.END)
                entry_codigo.focus_set()

        # Ventana de confirmación moderna
        def mostrar_confirmacion_eliminacion(caja_info):
            ventana_confirm = tk.Toplevel(self.root)
            ventana_confirm.title("⚠️ ELIMINAR CAJA COMPLETA")
            ventana_confirm.geometry("600x400+520+320")
            ventana_confirm.configure(bg='#fff3cd')
            ventana_confirm.resizable(False, False)
            ventana_confirm.grab_set()

            main = tk.Frame(ventana_confirm, bg='#fff3cd', padx=20, pady=20)
            main.pack(fill="both", expand=True)

            icon = tk.Label(main, text="❌", font=("Arial", 48, "bold"), bg='#fff3cd', fg='#dc3545')
            icon.pack(pady=(0,10))

            titulo = tk.Label(main, text="¡Eliminar caja completa!", font=("Segoe UI", 24, "bold"),
                            bg='#fff3cd', fg='#dc3545')
            titulo.pack(pady=(0,15))

            tarjeta_info = tk.Frame(main, bg="white", bd=2, relief="ridge", padx=15, pady=15)
            tarjeta_info.pack(fill="both", expand=True)

            detalles = [
                ("📦 Caja:", f"#{caja_info['numero_caja']}", "#d9534f"),
                ("🔖 Código:", caja_info['codigo_identificador'], "#f0ad4e"),
                ("📊 Total piezas:", f"{caja_info['total_escaneados']}", "#5bc0de")
            ]

            for label, value, color in detalles:
                fila = tk.Frame(tarjeta_info, bg="white")
                fila.pack(anchor='w', pady=5)
                tk.Label(fila, text=label, font=("Segoe UI", 16, "bold"), fg=color, bg='white').pack(side="left")
                tk.Label(fila, text=value, font=("Segoe UI", 16), fg="#333333", bg='white').pack(side="left", padx=(10,0))

            advertencia_texto = (
                "Esta acción eliminará completamente:\n"
                "1. ❌ Todos los códigos de la caja virtual\n"
                "2. ❌ El registro de la caja\n"
                "3. ❌ Los códigos del historial\n\n"
                "Los códigos quedarán LIBERADOS para ser reutilizados.\n\n"
                "⚠️ ESTA ACCIÓN NO SE PUEDE DESHACER."
            )
            advertencia = tk.Label(main, text=advertencia_texto, font=("Segoe UI", 14),
                                bg='#fff3cd', fg="#333333", justify="left")
            advertencia.pack(pady=10)

            botones_frame = tk.Frame(main, bg='#fff3cd')
            botones_frame.pack(pady=10)

            def confirmar():
                ventana_confirm.destroy()
                self.eliminar_caja_completa(caja_info)

            btn_confirmar = tk.Button(botones_frame, text="Confirmar eliminación", bg="#dc3545", fg="white",
                                    font=("Segoe UI", 16), width=20, command=confirmar)
            btn_confirmar.pack(side="left", padx=10)

            btn_cancelar = tk.Button(botones_frame, text="Cancelar", bg="#6c757d", fg="white",
                                    font=("Segoe UI", 16), width=15, command=ventana_confirm.destroy)
            btn_cancelar.pack(side="left", padx=10)

            # Botones principales
            btn_buscar = tk.Button(main_frame, text="🔍 Buscar Caja", font=("Segoe UI", 14),
                                bg="#2196F3", fg="white", padx=15, pady=5, command=buscar_y_eliminar)
            btn_buscar.pack(pady=(0,10))

            btn_cancelar = tk.Button(main_frame, text="Cancelar", font=("Segoe UI", 14),
                                    bg="#757575", fg="white", padx=15, pady=5, command=ventana_eliminar.destroy)
            btn_cancelar.pack()

            entry_codigo.bind("<Return>", lambda e: buscar_y_eliminar())


    
    def cerrar_ventana_parciales(self):
        """Cierra la ventana de Parciales"""
        if self.ventana_parciales and self.ventana_parciales.winfo_exists():
            self.ventana_parciales.grab_release()
            self.ventana_parciales.destroy()
            self.ventana_parciales = None
            print("✅ Ventana de Parciales cerrada")

class ContadorCajas:
    def __init__(self, sistema_db):
        self.sistema_db = sistema_db
        self.numero_caja_actual = self.obtener_ultimo_numero_caja()
        
    def obtener_ultimo_numero_caja(self):
        """Obtiene el último número de caja registrado"""
        try:
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            cursor.execute('SELECT MAX(numero_caja) FROM contador_cajas WHERE activa = 1')
            resultado = cursor.fetchone()
            conn.close()
            
            if resultado and resultado[0] is not None:
                return resultado[0]
            return 0
            
        except Exception as e:
            print(f"❌ Error obteniendo último número de caja: {e}")
            return 0
    
    def generar_codigo_identificador(self, numero_caja):
        """Genera un código identificador único para la caja"""
        fecha = datetime.now().strftime('%y%m%d')
        return f"PAR{str(numero_caja).zfill(4)}_{fecha}"
    
    def obtener_siguiente_numero_caja(self):
        """Obtiene el siguiente número de caja"""
        self.numero_caja_actual += 1
        return self.numero_caja_actual
    
    def registrar_caja_completada(self, parte_fija, total_escaneados, usuario='operador', sesion_id=None):
        """Registra una caja completada en la base de datos"""
        try:
            numero_caja = self.obtener_siguiente_numero_caja()
            codigo_identificador = self.generar_codigo_identificador(numero_caja)
            
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            intentos = 0
            max_intentos = 5
            
            while intentos < max_intentos:
                try:
                    cursor.execute('''
                        INSERT INTO contador_cajas 
                        (numero_caja, codigo_identificador, parte_fija, total_escaneados, usuario, sesion_id, activa)
                        VALUES (?, ?, ?, ?, ?, ?, 1)
                    ''', (numero_caja, codigo_identificador, parte_fija, total_escaneados, usuario, sesion_id))
                    
                    conn.commit()
                    conn.close()
                    
                    print(f"📦 Caja #{numero_caja} registrada - Código: {codigo_identificador} - {total_escaneados} piezas")
                    
                    return numero_caja, codigo_identificador
                    
                except sqlite3.IntegrityError as e:
                    if "UNIQUE constraint" in str(e):
                        intentos += 1
                        print(f"⚠️ Código duplicado, generando nuevo... ({intentos}/{max_intentos})")
                        codigo_identificador = self.generar_codigo_identificador(numero_caja) + f"_{intentos}"
                    else:
                        raise e
            
            print(f"❌ No se pudo generar código único después de {max_intentos} intentos")
            return None, None
            
        except Exception as e:
            print(f"❌ Error registrando caja: {e}")
            import traceback
            traceback.print_exc()
        return None, None
    
    def obtener_cajas_activas(self):
        """Obtiene todas las cajas activas"""
        try:
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            cursor.execute('''
                SELECT numero_caja, codigo_identificador, parte_fija, total_escaneados, fecha_completado
                FROM contador_cajas 
                WHERE activa = 1
                ORDER BY numero_caja DESC
            ''')
            
            cajas = cursor.fetchall()
            conn.close()
            
            return cajas
            
        except Exception as e:
            print(f"❌ Error obteniendo cajas activas: {e}")
            return []
    
    def obtener_codigos_por_caja(self, numero_caja=None, codigo_identificador=None):
        """Obtiene todos los códigos escaneados para una caja específica"""
        try:
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            if codigo_identificador:
                cursor.execute('''
                    SELECT escaneos.codigo, escaneos.fecha_hora, escaneos.usuario
                    FROM escaneos
                    JOIN contador_cajas ON escaneos.sesion_id = contador_cajas.id
                    WHERE contador_cajas.codigo_identificador = ?
                    ORDER BY escaneos.fecha_hora
                ''', (codigo_identificador,))
            elif numero_caja:
                cursor.execute('''
                    SELECT escaneos.codigo, escaneos.fecha_hora, escaneos.usuario
                    FROM escaneos
                    JOIN contador_cajas ON escaneos.sesion_id = contador_cajas.id
                    WHERE contador_cajas.numero_caja = ?
                    ORDER BY escaneos.fecha_hora
                ''', (numero_caja,))
            else:
                return []
            
            codigos = cursor.fetchall()
            conn.close()
            
            return codigos
            
        except Exception as e:
            print(f"❌ Error obteniendo códigos por caja: {e}")
            return []
    
    def eliminar_caja(self, numero_caja=None, codigo_identificador=None):
        """Elimina una caja COMPLETAMENTE (caja + códigos)"""
        try:
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            # Obtener información de la caja antes de eliminar
            if codigo_identificador:
                cursor.execute('''
                    SELECT id, numero_caja, total_escaneados 
                    FROM contador_cajas 
                    WHERE codigo_identificador = ? AND activa = 1
                ''', (codigo_identificador,))
            elif numero_caja:
                cursor.execute('''
                    SELECT id, numero_caja, total_escaneados 
                    FROM contador_cajas 
                    WHERE numero_caja = ? AND activa = 1
                ''', (numero_caja,))
            else:
                conn.close()
                return False
            
            caja_info = cursor.fetchone()
            
            if not caja_info:
                conn.close()
                print("❌ Caja no encontrada o ya eliminada")
                return False
            
            caja_id, caja_numero, total_escaneados = caja_info
            
            print(f"🗑️ Eliminando caja #{caja_numero} (ID: {caja_id}) con {total_escaneados} códigos...")
            
            # 1. ✅ ELIMINAR CÓDIGOS DE LA TABLA escaneos
            cursor.execute('DELETE FROM escaneos WHERE sesion_id = ?', (caja_id,))
            codigos_eliminados = cursor.rowcount
            
            print(f"🗑️ Eliminados {codigos_eliminados} códigos de la tabla escaneos")
            
            # 2. ✅ ELIMINAR CÓDIGOS DE LA TABLA caja_virtual
            cursor.execute('DELETE FROM caja_virtual WHERE id_caja = ?', (caja_id,))
            caja_virtual_eliminados = cursor.rowcount
            
            print(f"🗑️ Eliminados {caja_virtual_eliminados} códigos de caja_virtual")
            
            # 3. ✅ ELIMINAR LA CAJA
            cursor.execute('DELETE FROM contador_cajas WHERE id = ?', (caja_id,))
            
            conn.commit()
            conn.close()
            
            print(f"✅ Caja #{caja_numero} eliminada completamente")
            print(f"📊 Resumen eliminación:")
            print(f"   - Códigos eliminados de escaneos: {codigos_eliminados}")
            print(f"   - Códigos eliminados de caja_virtual: {caja_virtual_eliminados}")
            print(f"   - Registro de caja eliminado")
            
            return True
            
        except Exception as e:
            print(f"❌ Error eliminando caja completamente: {e}")
            import traceback
            traceback.print_exc()
            return False
    
    def buscar_caja_por_codigo(self, codigo_escaneado):
        """Busca una caja que contenga un código específico"""
        try:
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            cursor.execute('''
                SELECT c.codigo_identificador, c.numero_caja, c.parte_fija, c.total_escaneados, c.fecha_completado
                FROM contador_cajas c
                JOIN escaneos e ON c.id = e.sesion_id
                WHERE e.codigo = ? AND c.activa = 1
                LIMIT 1
            ''', (codigo_escaneado,))
            
            caja_info = cursor.fetchone()
            conn.close()
            
            if caja_info:
                return {
                    'codigo_identificador': caja_info[0],
                    'numero_caja': caja_info[1],
                    'parte_fija': caja_info[2],
                    'total_escaneados': caja_info[3],
                    'fecha_completado': caja_info[4]
                }
            
            return None
            
        except Exception as e:
            print(f"❌ Error buscando caja por código: {e}")
            return None

def cerrar_todo_al_salir():
    """Función que se ejecuta al salir del programa para cerrar todo correctamente"""
    print("🔴 FINALIZANDO PROGRAMA - CERRANDO TODO...")
    
    try:
        cerrar_nicelabel()
        time.sleep(1)
        
        if 'single_instance' in globals():
            single_instance.release_lock()
            
        os._exit(0)
    except Exception as e:
        print(f"❌ Error al cerrar: {e}")
        os._exit(1)

def verificar_instancia_unica():
    """Verifica que solo haya una instancia del programa ejecutándose usando Mutex"""
    
    # Crear controlador de instancia única
    instance_controller = SingleInstanceMutex("AuditekEtiquetas")
    
    # Verificar si es la primera instancia
    if not instance_controller.check_instance():
        # Ya hay una instancia ejecutándose
        print("Programa ya en ejecución. Saliendo...")
        sys.exit(1)
    
    # Registrar liberación del mutex al salir
    def limpieza_final():
        print("🔴 Realizando limpieza final...")
        cerrar_nicelabel()
        instance_controller.release()
    
    atexit.register(limpieza_final)
    
    print(f"✅ Instancia única verificada (Mutex) - PID: {os.getpid()}")
    return instance_controller

def verificar_nicelabel_abierto(nombre_ventana_esperado=None):
    """Verifica si NiceLabel ya está abierto y retorna su HWND"""
    try:
        hwnd_result = None
        
        def callback(hwnd, _):
            nonlocal hwnd_result
            if hwnd_result:
                return
            try:
                if win32gui.IsWindowVisible(hwnd):
                    titulo = win32gui.GetWindowText(hwnd).lower()
                    
                    # Si tenemos un nombre de ventana esperado (del archivo .nlbl)
                    if nombre_ventana_esperado:
                        if nombre_ventana_esperado.lower() in titulo:
                            hwnd_result = hwnd
                            print(f"🎯 Ventana detectada por nombre de archivo: '{titulo}'")
                            return
                    
                    # Si no, buscar por patrones genéricos
                    patrones = ["nicelabel print", "nicelabel", "print - nicelabel"]
                    class_name = win32gui.GetClassName(hwnd).lower()
                    
                    if any(patron in titulo for patron in patrones) or "nicelabel" in class_name:
                        if titulo and len(titulo) > 3:
                            hwnd_result = hwnd
                            print(f"🎯 Ventana detectada por patrón genérico: '{titulo}'")
            except:
                pass
        
        win32gui.EnumWindows(callback, None)
        return hwnd_result
    except Exception as e:
        print(f"❌ Error verificando NiceLabel: {e}")
        return None

def cerrar_nicelabel():
    """Cierra todas las ventanas de NiceLabel/etiquetas que estén abiertas"""
    global NOMBRE_VENTANA_ETIQUETA
    
    # Cargar el nombre guardado si no lo tenemos
    if NOMBRE_VENTANA_ETIQUETA is None:
        NOMBRE_VENTANA_ETIQUETA = cargar_nombre_ventana_guardado()
    
    try:
        print("🔴 Cerrando ventanas de etiqueta/NiceLabel...")
        
        ventanas_cerradas = 0
        
        def callback(hwnd, _):
            nonlocal ventanas_cerradas
            try:
                if win32gui.IsWindowVisible(hwnd):
                    titulo = win32gui.GetWindowText(hwnd).lower()
                    
                    # Cerrar por nombre guardado
                    if NOMBRE_VENTANA_ETIQUETA and NOMBRE_VENTANA_ETIQUETA.lower() in titulo:
                        win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
                        ventanas_cerradas += 1
                        print(f"   Cerrando por nombre guardado: {titulo[:50]}")
                    # Cerrar por patrón genérico
                    elif "nicelabel" in titulo or "print" in titulo:
                        win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
                        ventanas_cerradas += 1
                        print(f"   Cerrando por patrón: {titulo[:50]}")
            except:
                pass
        
        win32gui.EnumWindows(callback, None)
        
        if ventanas_cerradas > 0:
            print(f"✅ Enviado comando de cierre a {ventanas_cerradas} ventana(s)")
            time.sleep(2)
            
            # Verificar si quedaron ventanas
            def verificar_restantes(hwnd, restantes):
                try:
                    if win32gui.IsWindowVisible(hwnd):
                        titulo = win32gui.GetWindowText(hwnd).lower()
                        if NOMBRE_VENTANA_ETIQUETA and NOMBRE_VENTANA_ETIQUETA.lower() in titulo:
                            restantes.append(hwnd)
                        elif "nicelabel" in titulo:
                            restantes.append(hwnd)
                except:
                    pass
            
            restantes = []
            win32gui.EnumWindows(verificar_restantes, restantes)
            
            if restantes:
                print(f"⚠️ {len(restantes)} ventana(s) no se cerraron")
                try:
                    import subprocess
                    subprocess.run('taskkill /f /im NiceLabelPrint.exe', shell=True, capture_output=True)
                    print("   ✅ Proceso forzado terminado")
                    time.sleep(1)
                except:
                    pass
        else:
            print("✅ No se encontraron ventanas de etiqueta abiertas")
        
        return True
        
    except Exception as e:
        print(f"❌ Error cerrando NiceLabel: {e}")
        return False

def abrir_nicelabel_y_configurar():
    """
    Abre NiceLabel Print con el archivo .nlbl específico de la estación
    y configura la ventana correctamente - VERSIÓN COMPLETA Y AUTOCONTENIDA
    """
    global NOMBRE_VENTANA_ETIQUETA
    
    try:
        print("🚀 INICIANDO NICELABEL CON ETIQUETA ESPECÍFICA...")
        
        # Obtener configuración
        ruta_ejecutable = config_manager.get('nicelabel.ruta_ejecutable')
        ruta_alternativa = config_manager.get('nicelabel.ruta_alternativa')
        ruta_nlbl = config_manager.get_ruta_completa_nlbl()
        
        if not ruta_nlbl:
            print("❌ No se encontró configuración de archivo .nlbl para esta estación")
            return False
        
        print(f"📁 Archivo NLBL a abrir: {ruta_nlbl}")
        
        # Verificar que el archivo .nlbl existe
        if not os.path.exists(ruta_nlbl):
            print(f"❌ No se encontró el archivo .nlbl: {ruta_nlbl}")
            ruta_base = config_manager.get_ruta_base()
            if ruta_base and os.path.exists(ruta_base):
                posibles_nlbl = [f for f in os.listdir(ruta_base) if f.endswith('.nlbl')]
                if posibles_nlbl:
                    ruta_nlbl = os.path.join(ruta_base, posibles_nlbl[0])
                    print(f"✅ Usando archivo NLBL encontrado: {ruta_nlbl}")
                else:
                    print(f"⚠️ No se encontraron archivos .nlbl en: {ruta_base}")
                    return False
            else:
                return False
        
        # Extraer nombre del archivo para la detección de ventana
        nombre_archivo = os.path.basename(ruta_nlbl)
        nombre_sin_extension = os.path.splitext(nombre_archivo)[0]
        nombre_ventana_esperado = nombre_sin_extension
        print(f"🏷️  Título de ventana esperado: '{nombre_ventana_esperado}'")
        
        # Cerrar instancias previas de NiceLabel
        print("🔴 Cerrando instancias previas de NiceLabel...")
        try:
            def callback_cerrar(hwnd, _):
                try:
                    if win32gui.IsWindowVisible(hwnd):
                        titulo = win32gui.GetWindowText(hwnd)
                        # Cerrar cualquier ventana relacionada con NiceLabel
                        if "nicelabel" in titulo.lower() or nombre_sin_extension.lower() in titulo.lower():
                            win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
                            print(f"   Cerrando: {titulo[:50]}")
                except:
                    pass
            win32gui.EnumWindows(callback_cerrar, None)
            time.sleep(2)
        except Exception as e:
            print(f"⚠️ Error cerrando instancias: {e}")
        
        # Abrir NiceLabel con el archivo .nlbl
        print(f"📋 Abriendo NiceLabel con el archivo...")
        
        try:
            import subprocess
            process = subprocess.Popen(
                [ruta_ejecutable, ruta_nlbl],
                shell=False,
                creationflags=subprocess.CREATE_NEW_CONSOLE
            )
            print("✅ NiceLabel iniciado con subprocess")
        except Exception as e:
            print(f"⚠️ Error con subprocess: {e}, intentando método alternativo...")
            try:
                os.startfile(ruta_ejecutable)
                print("✅ NiceLabel iniciado con os.startfile")
                time.sleep(2)
                os.startfile(ruta_nlbl)
                print("✅ Archivo .nlbl abierto")
            except Exception as e2:
                print(f"❌ Error abriendo NiceLabel: {e2}")
                return False
        
        # Esperar a que la ventana aparezca
        tiempo_espera = config_manager.get('nicelabel.tiempo_espera_inicio', 15)
        max_intentos = config_manager.get('nicelabel.max_intentos_espera', 30)
        
        print(f"⏳ Esperando {tiempo_espera} segundos para carga inicial...")
        
        for i in range(tiempo_espera):
            if i % 2 == 0 and i > 0:
                print(f"   Cargando... {i}/{tiempo_espera}s")
            time.sleep(1)
        
        # Buscar la ventana de NiceLabel
        print("🔍 Buscando ventana de NiceLabel...")
        hwnd_nice = None
        nombre_ventana_encontrado = None
        intentos = 0
        
        while intentos < max_intentos and not hwnd_nice:
            intentos += 1
            print(f"   Intento {intentos}/{max_intentos}")
            
            # Buscar por nombre específico del archivo
            def buscar_por_titulo(hwnd, _):
                nonlocal hwnd_nice, nombre_ventana_encontrado
                if hwnd_nice:
                    return
                try:
                    if win32gui.IsWindowVisible(hwnd):
                        titulo = win32gui.GetWindowText(hwnd)
                        # Buscar por el nombre del archivo
                        if nombre_sin_extension.lower() in titulo.lower():
                            hwnd_nice = hwnd
                            nombre_ventana_encontrado = titulo
                            print(f"   ✅ Ventana encontrada por título: '{titulo}'")
                except:
                    pass
            
            win32gui.EnumWindows(buscar_por_titulo, None)
            
            # Si no se encontró por título específico, buscar por patrón genérico
            if not hwnd_nice:
                def buscar_generico(hwnd, _):
                    nonlocal hwnd_nice, nombre_ventana_encontrado
                    if hwnd_nice:
                        return
                    try:
                        if win32gui.IsWindowVisible(hwnd):
                            titulo = win32gui.GetWindowText(hwnd)
                            class_name = win32gui.GetClassName(hwnd).lower()
                            if any(x in titulo.lower() for x in ['nicelabel', 'print']) or 'nicelabel' in class_name:
                                if titulo and len(titulo) > 3:
                                    hwnd_nice = hwnd
                                    nombre_ventana_encontrado = titulo
                                    print(f"   ✅ Ventana encontrada por patrón genérico: '{titulo}'")
                    except:
                        pass
                
                win32gui.EnumWindows(buscar_generico, None)
            
            if not hwnd_nice and intentos < max_intentos:
                time.sleep(1)
        
        if not hwnd_nice:
            print("❌ No se detectó la ventana de NiceLabel")
            print("🔍 Ventanas disponibles en el sistema:")
            
            def listar_ventanas(hwnd, _):
                try:
                    if win32gui.IsWindowVisible(hwnd):
                        titulo = win32gui.GetWindowText(hwnd)
                        if titulo and len(titulo) > 0:
                            print(f"   📌 '{titulo[:60]}'")
                except:
                    pass
            
            win32gui.EnumWindows(listar_ventanas, None)
            print(f"\n🔎 Buscábamos específicamente: '{nombre_ventana_esperado}'")
            return False
        
        print(f"✅ Ventana de NiceLabel encontrada! HWND: {hwnd_nice}")
        print(f"📝 Nombre real de la ventana: '{nombre_ventana_encontrado}'")
        
        # ✅ GUARDAR EL NOMBRE REAL DE LA VENTANA PARA USO FUTURO
        guardar_nombre_ventana(nombre_ventana_encontrado)
        
        # === CONFIGURACIÓN DE LA VENTANA - MAXIMIZAR CORRECTAMENTE ===
        print("\n🪟 CONFIGURANDO VENTANA DE NICELABEL...")
        time.sleep(0.5)
        
        try:
            # Obtener estado actual de la ventana
            placement = win32gui.GetWindowPlacement(hwnd_nice)
            estado_actual = placement[1]
            print(f"   📊 Estado actual: {estado_actual} (1=Normal,2=Min,3=Max)")
            
            # PASO 1: Si está minimizada, restaurar primero
            if estado_actual == 2:
                print("   ↪️ Ventana minimizada, restaurando...")
                win32gui.ShowWindow(hwnd_nice, win32con.SW_RESTORE)
                time.sleep(0.5)
            
            # PASO 2: Maximizar (SOLO UNA VEZ)
            if estado_actual != 3:
                print("   ↪️ Maximizando ventana...")
                win32gui.ShowWindow(hwnd_nice, win32con.SW_MAXIMIZE)
                time.sleep(0.8)
            else:
                print("   ✅ Ventana ya estaba maximizada")
            
            # PASO 3: Traer al frente
            print("   ↪️ Trayendo al frente...")
            win32gui.SetForegroundWindow(hwnd_nice)
            win32gui.BringWindowToTop(hwnd_nice)
            time.sleep(0.3)
            
            # PASO 4: Activar la ventana
            win32gui.SetActiveWindow(hwnd_nice)
            
            # PASO 5: Verificar que la maximización fue exitosa
            nuevo_placement = win32gui.GetWindowPlacement(hwnd_nice)
            if nuevo_placement[1] == 3:
                print("   ✅ Ventana maximizada correctamente")
            else:
                print("   ⚠️ Advertencia: La ventana podría no estar maximizada")
            
            print("✅ Configuración de ventana completada")
            
        except Exception as e:
            print(f"⚠️ Error configurando ventana: {e}")
            try:
                pyautogui.hotkey('alt', 'space')
                time.sleep(0.2)
                pyautogui.press('x')
                time.sleep(0.3)
                print("   ✅ Maximizado con Alt+Espacio+X como fallback")
            except:
                pass
        
        time.sleep(10.0)
        # Enviar TABs para posicionarse
        print("\n📋 Enviando 5 TABs para posicionarse...")
        for i in range(10):
            pyautogui.press('tab')
            time.sleep(0.3)
        
        # ENTER
        print("⏎ Presionando ENTER...")
        pyautogui.write("a")
        pyautogui.press('enter')
        time.sleep(0.5)
        
        print("\n✅ Configuración inicial de NiceLabel completada")
        return True
        
    except Exception as e:
        print(f"❌ Error en configuración de NiceLabel: {e}")
        import traceback
        traceback.print_exc()
        return False


# ================= VARIABLE GLOBAL PARA GUARDAR EL NOMBRE DE LA VENTANA =================
NOMBRE_VENTANA_ETIQUETA = None
ARCHIVO_NOMBRE_VENTANA = "nombre_ventana_etiqueta.json"

def guardar_nombre_ventana(nombre_ventana):
    """Guarda el nombre de la ventana de la etiqueta para uso futuro"""
    global NOMBRE_VENTANA_ETIQUETA
    NOMBRE_VENTANA_ETIQUETA = nombre_ventana
    
    try:
        ruta_config = recurso_absoluto(ARCHIVO_NOMBRE_VENTANA)
        with open(ruta_config, 'w', encoding='utf-8') as f:
            json.dump({'nombre_ventana': nombre_ventana}, f)
        print(f"💾 Nombre de ventana guardado: {nombre_ventana}")
    except Exception as e:
        print(f"⚠️ Error guardando nombre de ventana: {e}")

def cargar_nombre_ventana_guardado():
    """Carga el nombre de la ventana guardado anteriormente"""
    global NOMBRE_VENTANA_ETIQUETA
    try:
        ruta_config = recurso_absoluto(ARCHIVO_NOMBRE_VENTANA)
        if os.path.exists(ruta_config):
            with open(ruta_config, 'r', encoding='utf-8') as f:
                data = json.load(f)
                NOMBRE_VENTANA_ETIQUETA = data.get('nombre_ventana')
                if NOMBRE_VENTANA_ETIQUETA:
                    print(f"📂 Nombre de ventana cargado: {NOMBRE_VENTANA_ETIQUETA}")
                    return NOMBRE_VENTANA_ETIQUETA
    except Exception as e:
        print(f"⚠️ Error cargando nombre de ventana: {e}")
    return None




class SingleInstanceMutex:
    """Controlador de instancia única usando Mutex de Windows (más confiable)"""
    
    def __init__(self, app_name="AuditekEtiquetas"):
        self.app_name = app_name
        self.mutex = None
        self.is_first_instance = False
        
    def check_instance(self) -> bool:
        """Verifica si es la primera instancia. Retorna True si es la primera."""
        try:
            # Intentar crear el mutex
            self.mutex = win32event.CreateMutex(None, False, self.app_name)
            last_error = win32api.GetLastError()
            
            if last_error == winerror.ERROR_ALREADY_EXISTS:
                # Ya existe otra instancia
                print("⚠️ Ya hay una instancia del programa ejecutándose")
                self._bring_existing_to_front()
                self._show_instance_message()
                return False
                
            # Es la primera instancia
            print("✅ Primera instancia del programa iniciada")
            self.is_first_instance = True
            return True
            
        except Exception as e:
            print(f"Error verificando instancia única: {e}")
            # En caso de error, permitir ejecución (fallback seguro)
            return True
    
    def _bring_existing_to_front(self):
        """Trae la ventana existente al frente"""
        try:
            def enum_windows_callback(hwnd, windows):
                if win32gui.IsWindowVisible(hwnd):
                    window_text = win32gui.GetWindowText(hwnd)
                    # Buscar por los títulos de tus ventanas
                    if any(title in window_text for title in [
                        "Escáner de Códigos", 
                        "MOUSE SCAN APP",
                        "Auditek Etiquetas"
                    ]):
                        windows.append(hwnd)
                return True
            
            windows = []
            win32gui.EnumWindows(enum_windows_callback, windows)
            
            if windows:
                hwnd = windows[0]
                # Restaurar si está minimizada
                if win32gui.IsIconic(hwnd):
                    win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
                # Traer al frente
                win32gui.SetForegroundWindow(hwnd)
                win32gui.BringWindowToTop(hwnd)
                print("✅ Ventana existente traída al frente")
                
        except Exception as e:
            print(f"Error trayendo ventana al frente: {e}")
    
    def _show_instance_message(self):
        """Muestra mensaje de instancia duplicada"""
        try:
            import tkinter as tk
            from tkinter import messagebox
            
            root_temp = tk.Tk()
            root_temp.withdraw()
            
            
            root_temp.destroy()
        except:
            pass
    
    def release(self):
        """Libera el mutex al salir"""
        if self.mutex:
            try:
                win32api.CloseHandle(self.mutex)
                print("🔓 Mutex liberado")
            except Exception as e:
                print(f"Error liberando mutex: {e}")
                
    def release_lock(self):
        """Método de compatibilidad con el código antiguo"""
        self.release()

def mover_mouse_y_doble_clic():
    """Mueve el mouse a las coordenadas especificadas y hace doble clic"""
    try:
        bloqueador.desactivar_bloqueo_mouse()
        temp_root = tk.Tk()
        temp_root.withdraw()
        letrero_temp = LetreroTemporal(temp_root)
        #letrero_instance = letrero_temp.mostrar_letrero("🖱️ EJECUTANDO MOVIMIENTO DE MOUSE...", 1500)
        pyautogui.moveTo(206, 700, duration=0.2)
        time.sleep(0.2)
        #pyautogui.click()
        time.sleep(0.2)
        #pyautogui.click()
        time.sleep(0.2)
        print("✅ Mouse movido y doble clic ejecutado")
        
        #temp_root.after(1600, lambda: [letrero_instance.cerrar_letrero(), temp_root.destroy()])
        
        return True
    except Exception as e:
        print(f"❌ Error moviendo mouse: {e}")
        return False

def encontrar_archivo_datos():
    """
    Busca automáticamente archivos de datos incluidos en el ejecutable
    """
    nombres_posibles = [
        'Etiqueta AUDI interna.xls',
        'Etiqueta AUDI interna.xlsx', 
        'Etiqueta AUDI interna.db',
        'Etiqueta AUDI interna.sqlite'
    ]
    
    if getattr(sys, 'frozen', False):
        base_dir = os.path.dirname(sys.executable)
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))
    
    print(f"🔍 Buscando archivos de datos en: {base_dir}")
    
    for nombre in nombres_posibles:
        ruta = os.path.join(base_dir, nombre)
        if os.path.exists(ruta):
            print(f"✅ Archivo encontrado: {ruta}")
            return ruta
    
    if hasattr(sys, '_MEIPASS'):
        meipass_dir = sys._MEIPASS
        print(f"🔍 Buscando en _MEIPASS: {meipass_dir}")
        for nombre in nombres_posibles:
            ruta = os.path.join(meipass_dir, nombre)
            if os.path.exists(ruta):
                print(f"✅ Archivo encontrado en MEIPASS: {ruta}")
                return ruta
    
    print("❌ No se encontró ningún archivo de datos")
    print("📋 Archivos buscados:", nombres_posibles)
    return None

def recurso_absoluto(nombre_archivo):
    try:
        if getattr(sys, 'frozen', False):
            directorio_ejecutable = os.path.dirname(sys.executable)
            ruta_ejecutable = os.path.join(directorio_ejecutable, nombre_archivo)
            
            if os.path.exists(ruta_ejecutable):
                return ruta_ejecutable
            
            if hasattr(sys, '_MEIPASS'):
                ruta_meipass = os.path.join(sys._MEIPASS, nombre_archivo)
                if os.path.exists(ruta_meipass):
                    return ruta_meipass
            
            ruta_crear = os.path.join(directorio_ejecutable, nombre_archivo)
            return ruta_crear
        else:                                       
            return nombre_archivo
    except Exception:
        return nombre_archivo


class ReportePDF:
    def __init__(self):
        self.fecha_actual = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        
    def generar_reporte_etiqueta(self, numero_parte, codigos_escaneados, meta_total, numero_caja=0):
        """Genera un reporte PDF con información de la etiqueta impresa"""
        try:
            if numero_caja > 0:
                nombre_archivo = f"Reporte_Caja_{numero_caja}_{numero_parte}_{self.fecha_actual}.pdf"
            else:
                nombre_archivo = f"Reporte_Etiqueta_{numero_parte}_{self.fecha_actual}.pdf"
            
            archivo_path = recurso_absoluto(nombre_archivo)
            
            c = canvas.Canvas(archivo_path, pagesize=A4)
            ancho, alto = A4
            
            c.setFont("Helvetica-Bold", 20)
            c.setFillColor(HexColor("#2c3e50"))
            
            if numero_caja > 0:
                c.drawString(100, alto - 80, f"REPORTE DE CAJA #{numero_caja}")
            else:
                c.drawString(100, alto - 80, "REPORTE DE ETIQUETA IMPRESA")
            
            c.setStrokeColor(HexColor("#3498db"))
            c.setLineWidth(2)
            c.line(100, alto - 95, 500, alto - 95)
            
            c.setFont("Helvetica-Bold", 12)
            c.setFillColor(HexColor("#2c3e50"))
            info_y = alto - 130
            
            c.drawString(100, info_y, "Número de Parte:")
            c.drawString(100, info_y - 25, "Fecha de Impresión:")
            c.drawString(100, info_y - 50, "Meta de Escaneo:")
            c.drawString(100, info_y - 75, "Total Escaneado:")
            
            if numero_caja > 0:
                c.drawString(100, info_y - 100, "Número de Caja:")
            
            c.setFont("Helvetica", 12)
            c.setFillColor(HexColor("#34495e"))
            c.drawString(250, info_y, f"{numero_parte}")
            c.drawString(250, info_y - 25, f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
            c.drawString(250, info_y - 50, f"{meta_total} códigos")
            c.drawString(250, info_y - 75, f"{len(codigos_escaneados)} códigos")
            
            if numero_caja > 0:
                c.drawString(250, info_y - 100, f"#{numero_caja}")
            
            porcentaje = (len(codigos_escaneados) / meta_total * 100) if meta_total > 0 else 0
            c.drawString(250, info_y - 100, f"{porcentaje:.1f}%")
            
            y_position = alto - 180
            
            y_position -= 40
            
            c.setFont("Helvetica-Bold", 11)
            c.setFillColor(HexColor("#ecf0f1"))
            c.rect(100, y_position - 20, 450, 20, fill=True, stroke=True)
            c.setFillColor(HexColor("#2c3e50"))
            c.drawString(110, y_position - 15, "#")
            c.drawString(140, y_position - 15, "CÓDIGO ESCANEADO")
            c.drawString(350, y_position - 15, "FECHA/HORA")
            
            c.setFont("Helvetica", 10)
            c.setFillColor(HexColor("#2c3e50"))
            
            max_codigos_mostrar = 20
            codigos_a_mostrar = codigos_escaneados[-max_codigos_mostrar:] if len(codigos_escaneados) > max_codigos_mostrar else codigos_escaneados
            
            for i, codigo_info in enumerate(codigos_a_mostrar):
                if y_position - 50 < 100:
                    c.showPage()
                    y_position = alto - 100
                
                if i % 2 == 0:
                    c.setFillColor(HexColor("#f8f9fa"))
                else:
                    c.setFillColor(HexColor("#ffffff"))
                
                c.rect(100, y_position - 45, 450, 25, fill=True, stroke=False)
                
                c.setFillColor(HexColor("#2c3e50"))
                c.drawString(115, y_position - 35, f"{len(codigos_escaneados) - len(codigos_a_mostrar) + i + 1:02d}.")
                
                codigo = str(codigo_info.get('codigo', 'N/A'))
                if len(codigo) > 25:
                    codigo = codigo[:22] + "..."
                c.drawString(140, y_position - 35, codigo)
                
                fecha = codigo_info.get('fecha', 'N/A')
                if fecha != 'N/A':
                    try:
                        fecha_dt = datetime.fromisoformat(fecha.replace('Z', '+00:00'))
                        fecha = fecha_dt.strftime('%H:%M:%S')
                    except:
                        pass
                
                c.drawString(350, y_position - 35, fecha)
                
                y_position -= 45
            
            if len(codigos_escaneados) > max_codigos_mostrar:
                c.setFont("Helvetica", 9)
                c.setFillColor(HexColor("#7f8c8d"))
                c.drawString(100, y_position - 20, 
                            f"Nota: Mostrando los últimos {max_codigos_mostrar} de {len(codigos_escaneados)} códigos totales.")
                y_position -= 30
            
            try:
                captura_path = self.capturar_nicelabel()
                if captura_path:
                    c.showPage()
                    c.setFont("Helvetica-Bold", 16)
                    c.setFillColor(HexColor("#2c3e50"))
                    c.drawString(100, alto - 80, "ETIQUETA DE NICELABEL")
                    
                    c.setStrokeColor(HexColor("#3498db"))
                    c.setLineWidth(2)
                    c.line(100, alto - 95, 500, alto - 95)
                    
                    c.setFont("Helvetica", 10)
                    c.setFillColor(HexColor("#7f8c8d"))
                    c.drawString(100, alto - 130, f"Captura tomada: {datetime.now().strftime('%H:%M:%S')}")
                    
                    img = ImageReader(captura_path)
                    
                    img_width = 400
                    img_height = 300
                    
                    img_y = alto - 450
                    c.drawImage(img, 100, img_y, width=img_width, height=img_height, preserveAspectRatio=True)
                    
                    c.setFont("Helvetica", 9)
                    c.setFillColor(HexColor("#e74c3c"))
                    c.drawString(100, img_y - 20, "Nota: Captura de la Eiqueta")
                    
                    import os
                    os.remove(captura_path)
            except Exception as e:
                print(f"⚠️ No se pudo capturar pantalla: {e}")
            
            c.showPage()
            c.setFont("Helvetica", 10)
            c.setFillColor(HexColor("#95a5a6"))
            
            c.setStrokeColor(HexColor("#bdc3c7"))
            c.setLineWidth(1)
            c.line(50, 120, 550, 120)
            
            c.drawString(100, 100, f"Reporte generado automáticamente por Sistema de Escaneo Audi")
            c.drawString(100, 85, f"© {datetime.now().year} Luis Enrique Santiago Pérez. Todos los derechos reservados.")
            
            c.setFont("Helvetica", 8)
            c.drawString(100, 65, f"Archivo: {nombre_archivo} | Fecha: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
            
            c.save()
            
            print(f"✅ Reporte PDF generado: {archivo_path}")
            print(f"📊 Mostrando {len(codigos_a_mostrar)} de {len(codigos_escaneados)} códigos totales")
            
            return archivo_path
            
        except Exception as e:
            print(f"❌ Error generando reporte PDF: {e}")
            import traceback
            traceback.print_exc()
            return None
    
    def capturar_nicelabel(self):
        """Captura la ventana de NiceLabel O el área de la ventana transparente"""
        try:
            x = 760
            y = 234
            width = 1180
            height = 860
            
            x_end = x + width
            y_end = y + height
            
            screenshot = ImageGrab.grab(bbox=(x, y, x_end, y_end))
            
            temp_file = tempfile.NamedTemporaryFile(suffix='.png', delete=False)
            screenshot.save(temp_file.name, 'PNG')
            
            print(f"📸 Captura tomada del área: ({x},{y}) a ({x_end},{y_end})")
            return temp_file.name
            
        except Exception as e:
            print(f"❌ Error capturando área específica: {e}")
            
            try:
                def callback(hwnd, windows):
                    if win32gui.IsWindowVisible(hwnd):
                        title = win32gui.GetWindowText(hwnd).lower()
                        if "nicelabel" in title:
                            windows.append(hwnd)
                
                windows = []
                win32gui.EnumWindows(callback, windows)
                
                if windows:
                    hwnd = windows[0]
                    rect = win32gui.GetWindowRect(hwnd)
                    x, y, width, height = rect
                    
                    x = max(0, x)
                    y = max(0, y)
                    width = min(width - x, 800)
                    height = min(height - y, 600)
                    
                    screenshot = ImageGrab.grab(bbox=(x, y, x + width, y + height))
                    temp_file = tempfile.NamedTemporaryFile(suffix='.png', delete=False)
                    screenshot.save(temp_file.name, 'PNG')
                    return temp_file.name
                
                return None
                
            except Exception as e2:
                print(f"❌ Error en fallback de captura: {e2}")
                return None
    
    def obtener_codigos_con_fechas(self):
        """Obtiene los códigos escaneados con sus fechas de la base de datos"""
        try:
            sistema_db = SistemaAuditekDB()
            
            conn = sqlite3.connect(sistema_db.db_path)
            cursor = conn.cursor()
            
            cursor.execute('''
                SELECT codigo, fecha_hora 
                FROM escaneos 
                WHERE duplicado = 0 
                ORDER BY fecha_hora DESC 
                LIMIT 20
            ''')
            
            codigos_con_fechas = []
            for codigo, fecha in cursor.fetchall():
                codigos_con_fechas.append({
                    'codigo': codigo,
                    'fecha': fecha
                })
            
            conn.close()
            return codigos_con_fechas
            
        except Exception as e:
            print(f"❌ Error obteniendo códigos con fechas: {e}")
            return []


class LetreroTemporal:
    def __init__(self, parent):
        self.parent = parent
        self.ventana = None
        self.progress = None
        
    def mostrar_letrero(self, mensaje, duracion=3000):
        """Muestra un letrero grande temporal sobre todas las ventanas"""
        if self.ventana and hasattr(self.ventana, 'winfo_exists') and self.ventana.winfo_exists():
            self.cerrar_letrero()
            
        self.ventana = tk.Toplevel(self.parent)
        self.ventana.title("Procesando...")
        
        self.ventana.attributes("-topmost", True)
        self.ventana.attributes("-alpha", 0.95)
        self.ventana.overrideredirect(True)
        self.ventana.configure(bg='#2c3e50', bd=2, relief=tk.RAISED)
        
        ancho = 1900
        alto = 900
        pantalla_ancho = self.ventana.winfo_screenwidth()
        pantalla_alto = self.ventana.winfo_screenheight()
        x = (pantalla_ancho - ancho) // 2
        y = (pantalla_alto - alto) // 2
        self.ventana.geometry(f"{ancho}x{alto}+{x}+{y}")
        
        frame_principal = tk.Frame(self.ventana, bg='#2c3e50', padx=20, pady=20)
        frame_principal.pack(fill="both", expand=True)
        
        icono_label = tk.Label(
            frame_principal, 
            text="⏳", 
            font=("Arial", 24),
            bg='#2c3e50', 
            fg='#ecf0f1'
        )
        icono_label.pack(pady=(0, 10))
        
        mensaje_label = tk.Label(
            frame_principal, 
            text=mensaje,
            font=("Segoe UI", 16, "bold"),
            bg='#2c3e50', 
            fg='#ecf0f1',
            wraplength=600,
            justify="center"
        )
        mensaje_label.pack(pady=5)
        
        self.progress = ttk.Progressbar(
            frame_principal, 
            mode='indeterminate',
            length=400
        )
        self.progress.pack(pady=15)
        self.progress.start()
        
        self.ventana.deiconify()
        self.ventana.lift()
        self.ventana.update()
        
        if duracion > 0:
            if hasattr(self.ventana, 'after'):
                self.ventana.after(duracion, self.cerrar_letrero)
            else:
                print("⚠️ Advertencia: No se pudo programar cierre automático del letrero")
                threading.Timer(3, self.cerrar_letrero).start()
            
        return self
    
    def cerrar_letrero(self):
        """Cierra el letrero temporal"""
        if self.ventana and hasattr(self.ventana, 'winfo_exists') and self.ventana.winfo_exists():
            try:
                if self.progress:
                    self.progress.stop()
                self.ventana.destroy()
            except Exception as e:
                print(f"⚠️ Error cerrando letrero: {e}")
        
        self.ventana = None
        self.progress = None

class BloqueadorPantalla:
    def __init__(self, root):
        self.root = root
        self.ventana_bloqueo = None
        self.activo = False
        
    def mostrar_bloqueador(self):
        if self.activo:
            self.ocultar_bloqueador()
            return
            
        self.ventana_bloqueo = tk.Toplevel(self.root)
        self.ventana_bloqueo.title("Bloqueador de Pantalla")
        self.ventana_bloqueo.attributes("-fullscreen", True)
        self.ventana_bloqueo.configure(bg="black")
        self.ventana_bloqueo.attributes("-topmost", True)
        self.ventana_bloqueo.overrideredirect(True)
        
        frame_central = tk.Frame(self.ventana_bloqueo, bg="black")
        frame_central.place(relx=0.5, rely=0.5, anchor="center")
        
        mensaje = tk.Label(frame_central, 
                          text="🔒 PANTALLA BLOQUEADA\n\nIngresa la contraseña para desbloquear",
                          font=("Segoe UI", 24, "bold"),
                          fg="white", 
                          bg="black",
                          justify="center")
        mensaje.pack(pady=20)
        
        self.entry_pass_bloqueo = ttk.Entry(frame_central, 
                                           show="*", 
                                           font=("Segoe UI", 16),
                                           width=20)
        self.entry_pass_bloqueo.pack(pady=10)
        self.entry_pass_bloqueo.focus()
        self.entry_pass_bloqueo.bind("<Return>", self.validar_desbloqueo)
        
        btn_desbloquear = ttk.Button(frame_central, 
                                    text="Desbloquear", 
                                    command=self.validar_desbloqueo)
        btn_desbloquear.pack(pady=10)
        
        self.activo = True
        
    def validar_desbloqueo(self, event=None):
        if self.entry_pass_bloqueo.get() == CONTRASENA_CORRECTA:
            self.ocultar_bloqueador()
        else:
            messagebox.showerror("Error", "Contraseña incorrecta")
            self.entry_pass_bloqueo.delete(0, tk.END)
            self.entry_pass_bloqueo.focus()
            
    def ocultar_bloqueador(self):
        if self.ventana_bloqueo and self.ventana_bloqueo.winfo_exists():
            self.ventana_bloqueo.destroy()
        self.activo = False

class ControlVisibilidad:
    def __init__(self, root):
        self.root = root
        self.ventana_control = None
        
    def mostrar_control_visibilidad(self):
        self.solicitar_contrasena(self.crear_ventana_control)
    
    def solicitar_contrasena(self, callback):
        ventana_pass = tk.Toplevel(self.root)
        ventana_pass.title("🔒 Contraseña Requerida")
        ventana_pass.geometry("800x400+600+400")
        ventana_pass.attributes("-topmost", True)
        ventana_pass.resizable(False, False)

        # Marco principal
        main_frame = tk.Frame(ventana_pass, bg="#f0f2f5", padx=20, pady=20)
        main_frame.pack(fill="both", expand=True)

        icono = tk.Label(main_frame, text="🔒", font=("Arial", 40, "bold"), bg="#f0f2f5", fg="#007bff")
        icono.pack(pady=(0,10))

        titulo = tk.Label(main_frame, text="Contraseña de administrador", font=("Segoe UI", 20, "bold"),
                        bg="#f0f2f5", fg="#333333")
        titulo.pack(pady=(0,15))

        tarjeta = tk.Frame(main_frame, bg="white", bd=2, relief="ridge", padx=15, pady=15)
        tarjeta.pack(fill="x", padx=20)

        ttk.Label(tarjeta, text="Ingresa la contraseña:", font=("Segoe UI", 25)).pack(pady=(0,5))

        entry_pass = ttk.Entry(main_frame, show="*", font=("Segoe UI", 22))  # Fuente más grande

        entry_pass.pack(pady=(0,5), fill="x")

        # **Importante: asegurar foco después de empaquetar**
        ventana_pass.update_idletasks()  # Renderiza la ventana
        entry_pass.focus_set()

        def verificar():
            if entry_pass.get() == CONTRASENA_CORRECTA:
                ventana_pass.destroy()
                callback()
            else:
                tk.messagebox.showerror("Error", "Contraseña incorrecta")
                entry_pass.delete(0, tk.END)
                entry_pass.focus_set()

        entry_pass.bind("<Return>", lambda e: verificar())

        btn_aceptar = tk.Button(main_frame, text="Aceptar", bg="#007bff", fg="white",
                                font=("Segoe UI", 14), width=15, command=verificar)
        btn_aceptar.pack(pady=15)

        # Modal
        ventana_pass.grab_set()
        ventana_pass.protocol("WM_DELETE_WINDOW", lambda: ventana_pass.destroy())


        
    def toggle_ventana_blanca(self):
        if hasattr(self, 'ventana_blanca') and self.ventana_blanca:
            if self.var_blanca.get():
                self.ventana_blanca.mostrar()
            else:
                self.ventana_blanca.ocultar()
    
    def toggle_ventana_blanca2(self):
        if hasattr(self, 'ventana_blanca2') and self.ventana_blanca2:
            if self.var_blanca2.get():
                self.ventana_blanca2.mostrar()
            else:
                self.ventana_blanca2.ocultar()
    
    def toggle_ventana_transparente(self):
        if hasattr(self, 'ventana_transparente') and self.ventana_transparente:
            if self.var_transparente.get():
                self.ventana_transparente.mostrar()
            else:
                self.ventana_transparente.ocultar()
    
    def toggle_ventana_principal(self):
        if hasattr(self, 'app_bloqueo'):
            if self.var_principal.get():
                self.app_bloqueo.root.deiconify()
            else:
                self.app_bloqueo.root.withdraw()
    
    def toggle_ventana_mouse(self):
        if hasattr(self, 'mouse_app'):
            if self.var_mouse.get():
                self.mouse_app.root_mouse.deiconify()
            else:
                self.mouse_app.root_mouse.withdraw()
    
    def mostrar_bloqueador_pantalla(self):
        if hasattr(self, 'bloqueador_pantalla'):
            self.bloqueador_pantalla.mostrar_bloqueador()
    
    def actualizar_posicion(self):
        if self.ventana_control and self.ventana_control.winfo_exists():
            x = self.root.winfo_x() + self.root.winfo_width() - 320
            y = self.root.winfo_y() + 50
            self.ventana_control.geometry(f"+{x}+{y}")
    
    def ocultar_control(self):
        if self.ventana_control and self.ventana_control.winfo_exists():
            self.ventana_control.destroy()
    
    def set_apps(self, app_bloqueo, mouse_app, bloqueador_pantalla, ventana_blanca=None, ventana_blanca2=None, ventana_transparente=None, ventana_pequena=None):
        self.app_bloqueo = app_bloqueo
        self.mouse_app = mouse_app
        self.bloqueador_pantalla = bloqueador_pantalla
        self.ventana_blanca = ventana_blanca
        self.ventana_blanca2 = ventana_blanca2
        self.ventana_transparente = ventana_transparente
        self.ventana_pequena = ventana_pequena

class BuscadorCodigos:
    def __init__(self, root, app_bloqueo):
        self.root = root
        self.app_bloqueo = app_bloqueo
        self.sistema_db = SistemaAuditekDB()
        self.ventana_buscador = None
        
    def mostrar_buscador(self):
        """Muestra el buscador de códigos"""
        self.solicitar_contrasena(self.crear_ventana_buscador)
    
    def solicitar_contrasena(self, callback):
        ventana_pass = tk.Toplevel(self.root)
        ventana_pass.title("🔒 Contraseña Requerida")
        ventana_pass.geometry("800x400+600+400")
        ventana_pass.attributes("-topmost", True)
        ventana_pass.resizable(False, False)

        # Marco principal
        main_frame = tk.Frame(ventana_pass, bg="#f0f2f5", padx=20, pady=20)
        main_frame.pack(fill="both", expand=True)

        icono = tk.Label(main_frame, text="🔒", font=("Arial", 40, "bold"), bg="#f0f2f5", fg="#007bff")
        icono.pack(pady=(0,10))

        titulo = tk.Label(main_frame, text="Contraseña de administrador", font=("Segoe UI", 20, "bold"),
                        bg="#f0f2f5", fg="#333333")
        titulo.pack(pady=(0,15))

        tarjeta = tk.Frame(main_frame, bg="white", bd=2, relief="ridge", padx=15, pady=15)
        tarjeta.pack(fill="x", padx=20)

        ttk.Label(tarjeta, text="Ingresa la contraseña:", font=("Segoe UI",25)).pack(pady=(0,5))

        entry_pass = ttk.Entry(main_frame, show="*", font=("Segoe UI", 22))  # Fuente más grande

        entry_pass.pack(pady=(0,5), fill="x")

        # **Importante: asegurar foco después de empaquetar**
        ventana_pass.update_idletasks()  # Renderiza la ventana
        entry_pass.focus_set()

        def verificar():
            if entry_pass.get() == CONTRASENA_CORRECTA:
                ventana_pass.destroy()
                callback()
            else:
                tk.messagebox.showerror("Error", "Contraseña incorrecta")
                entry_pass.delete(0, tk.END)
                entry_pass.focus_set()

        entry_pass.bind("<Return>", lambda e: verificar())

        btn_aceptar = tk.Button(main_frame, text="Aceptar", bg="#007bff", fg="white",
                                font=("Segoe UI", 14), width=15, command=verificar)
        btn_aceptar.pack(pady=15)

        # Modal
        ventana_pass.grab_set()
        ventana_pass.protocol("WM_DELETE_WINDOW", lambda: ventana_pass.destroy())


    
    def crear_ventana_buscador(self):
        """Crea la ventana del buscador simple"""
        if self.ventana_buscador and self.ventana_buscador.winfo_exists():
            self.ventana_buscador.lift()
            self.ventana_buscador.focus_force()
            return
        
        self.ventana_buscador = tk.Toplevel(self.root)
        self.ventana_buscador.title("🔍 Buscar y Eliminar Códigos")
        self.ventana_buscador.geometry("1000x700+400+150")
        self.ventana_buscador.configure(bg='#f5f5f5')
        self.ventana_buscador.resizable(True, True)
        self.ventana_buscador.attributes("-topmost", True)
        
        self.ventana_buscador.protocol("WM_DELETE_WINDOW", self.cerrar_ventana_buscador)
        
        main_frame = ttk.Frame(self.ventana_buscador)
        main_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        notebook = ttk.Notebook(main_frame)
        notebook.pack(fill="both", expand=True)
        
        frame_sesion_actual = ttk.Frame(notebook)
        notebook.add(frame_sesion_actual, text="🔄 Sesión Actual")
        
        frame_historial = ttk.Frame(notebook)
        notebook.add(frame_historial, text="📋 Historial Completo")
        
        self.configurar_pestana_sesion_actual(frame_sesion_actual)
        self.configurar_pestana_historial(frame_historial)
        
        self.ventana_buscador.update_idletasks()
        
        loading_label = ttk.Label(self.ventana_buscador, text="🔄 Cargando historial...", font=("Segoe UI", 12))
        loading_label.place(relx=0.5, rely=0.5, anchor="center")
        self.ventana_buscador.update()
        
        def cargar_datos_background():
            try:
                self.cargar_sesion_actual()
                self.cargar_historial_completo()
                loading_label.place_forget()
            except Exception as e:
                loading_label.config(text=f"❌ Error cargando datos: {str(e)}", foreground="red")
                print(f"❌ Error cargando datos en background: {e}")
        
        threading.Thread(target=cargar_datos_background, daemon=True).start()
        
        self.ventana_buscador.grab_set()
        self.ventana_buscador.focus_force()
        
        print("✅ Ventana de búsqueda abierta - Cargando datos...")
    
    def configurar_pestana_sesion_actual(self, parent):
        """Configura la pestaña de sesión actual"""
        info_frame = ttk.Frame(parent)
        info_frame.pack(fill="x", pady=(0, 10))
        
        if hasattr(self.app_bloqueo, 'parte_fija') and self.app_bloqueo.parte_fija:
            parte_info = f"Parte Fija: {self.app_bloqueo.parte_fija}"
        else:
            parte_info = "Sin parte fija"
        
        if hasattr(self.app_bloqueo, 'meta'):
            meta_info = f"Meta: {self.app_bloqueo.meta}"
            faltantes = self.app_bloqueo.meta - len(self.app_bloqueo.codigos)
            faltantes_info = f"Faltantes: {faltantes}"
        else:
            meta_info = "Meta: No establecida"
            faltantes_info = ""
        
        info_text = f"Códigos en sesión: {len(self.app_bloqueo.codigos)} | {meta_info} | {faltantes_info} | {parte_info}"
        
        info_label = ttk.Label(info_frame, text=info_text, font=("Segoe UI", 11, "bold"))
        info_label.pack(side="left")
        
        search_frame = ttk.Frame(parent)
        search_frame.pack(fill="x", pady=(0, 10))
        
        ttk.Label(search_frame, text="Buscar en sesión:").pack(side="left", padx=(0, 10))
        
        self.entry_busqueda_sesion = ttk.Entry(search_frame, font=("Segoe UI", 11))
        self.entry_busqueda_sesion.pack(side="left", fill="x", expand=True, padx=(0, 10))
        self.entry_busqueda_sesion.bind("<KeyRelease>", self.buscar_en_sesion)
        
        btn_limpiar = ttk.Button(search_frame, text="Limpiar", command=self.limpiar_busqueda_sesion)
        btn_limpiar.pack(side="left")
        
        list_frame = ttk.Frame(parent)
        list_frame.pack(fill="both", expand=True, pady=(0, 10))
        
        self.lista_sesion = tk.Listbox(list_frame, font=("Segoe UI", 11), height=20)
        self.lista_sesion.pack(side="left", fill="both", expand=True)
        
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.lista_sesion.yview)
        scrollbar.pack(side="right", fill="y")
        self.lista_sesion.config(yscrollcommand=scrollbar.set)
        
        btn_frame = ttk.Frame(parent)
        btn_frame.pack(fill="x")
        
        btn_eliminar_sesion = ttk.Button(btn_frame, text="🗑 Eliminar de Sesión", 
                                       command=self.eliminar_de_sesion,
                                       style="Danger.TButton")
        btn_eliminar_sesion.pack(side="left", padx=(0, 10))
        
        btn_eliminar_completo = ttk.Button(btn_frame, text="🗑 Eliminar Completamente", 
                                         command=self.eliminar_completamente,
                                         style="Danger.TButton")
        btn_eliminar_completo.pack(side="left", padx=(0, 10))
        
        btn_cerrar = ttk.Button(btn_frame, text="Cerrar", 
                               command=self.cerrar_ventana_buscador)
        btn_cerrar.pack(side="right")
        
        self.cargar_sesion_actual()
    
    def configurar_pestana_historial(self, parent):
        """Configura la pestaña de historial completo"""
        search_frame = ttk.Frame(parent)
        search_frame.pack(fill="x", pady=(0, 10))
        
        ttk.Label(search_frame, text="Buscar en historial:").pack(side="left", padx=(0, 10))
        
        self.entry_busqueda_historial = ttk.Entry(search_frame, font=("Segoe UI", 11))
        self.entry_busqueda_historial.pack(side="left", fill="x", expand=True, padx=(0, 10))
        self.entry_busqueda_historial.bind("<KeyRelease>", self.buscar_en_historial)
        
        btn_limpiar = ttk.Button(search_frame, text="Limpiar", command=self.limpiar_busqueda_historial)
        btn_limpiar.pack(side="left")
        
        stats_frame = ttk.Frame(parent)
        stats_frame.pack(fill="x", pady=(0, 10))
        
        self.stats_label = ttk.Label(stats_frame, text="Cargando estadísticas...", font=("Segoe UI", 10))
        self.stats_label.pack(side="left")
        
        list_frame = ttk.Frame(parent)
        list_frame.pack(fill="both", expand=True, pady=(0, 10))
        
        self.lista_historial = tk.Listbox(list_frame, font=("Segoe UI", 11), height=20)
        self.lista_historial.pack(side="left", fill="both", expand=True)
        
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.lista_historial.yview)
        scrollbar.pack(side="right", fill="y")
        self.lista_historial.config(yscrollcommand=scrollbar.set)
        
        btn_frame = ttk.Frame(parent)
        btn_frame.pack(fill="x")
        
        btn_eliminar_historial = ttk.Button(btn_frame, text="🗑 Eliminar del Historial", 
                                          command=self.eliminar_de_historial,
                                          style="Danger.TButton")
        btn_eliminar_historial.pack(side="left", padx=(0, 10))
        
        btn_exportar = ttk.Button(btn_frame, text="📤 Exportar a Excel", 
                                 command=self.exportar_historial_excel)
        btn_exportar.pack(side="left", padx=(0, 10))
        
        self.cargar_historial_completo()
    
    def cargar_sesion_actual(self):
        """Carga los códigos de la sesión actual"""
        try:
            self.lista_sesion.delete(0, tk.END)
            
            if hasattr(self.app_bloqueo, 'codigos') and self.app_bloqueo.codigos:
                for i, codigo in enumerate(self.app_bloqueo.codigos, 1):
                    self.lista_sesion.insert(tk.END, f"{i}. {codigo}")
                
                print(f"✅ Sesión actual cargada: {len(self.app_bloqueo.codigos)} códigos")
            else:
                print("ℹ️ No hay códigos en la sesión actual")
                
        except Exception as e:
            print(f"❌ Error cargando sesión actual: {e}")
    
    def cargar_historial_completo(self):
        """Carga TODOS los escaneos desde la BD"""
        try:
            self.lista_historial.delete(0, tk.END)
            
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            cursor.execute('SELECT COUNT(*) FROM escaneos')
            total = cursor.fetchone()[0]
            
            cursor.execute('SELECT COUNT(*) FROM escaneos WHERE duplicado = 1')
            duplicados = cursor.fetchone()[0]
            
            cursor.execute('SELECT COUNT(*) FROM escaneos WHERE scrap = 1')
            scrap = cursor.fetchone()[0]
            
            self.stats_label.config(text=f"Total: {total} | Válidos: {total - duplicados - scrap} | Duplicados: {duplicados} | Scrap: {scrap}")
            
            cursor.execute('''
                SELECT codigo, parte_fija, fecha_hora, usuario
                FROM escaneos 
                ORDER BY fecha_hora DESC
            ''')
            
            count = 0
            for codigo, parte_fija, fecha, usuario in cursor.fetchall():
                fecha_corta = fecha.split()[0] if fecha else "Sin fecha"
                self.lista_historial.insert(tk.END, f"{fecha_corta} | {codigo} | Parte: {parte_fija or 'N/A'}")
                count += 1
            
            conn.close()
            print(f"✅ Historial COMPLETO cargado: {count} registros")
            
        except Exception as e:
            print(f"❌ Error cargando historial completo: {e}")
            messagebox.showerror("Error", f"No se pudieron cargar los datos: {str(e)}")
    
    def buscar_en_sesion(self, event=None):
        """Busca en los códigos de la sesión actual"""
        texto = self.entry_busqueda_sesion.get().strip().upper()
        
        try:
            self.lista_sesion.delete(0, tk.END)
            
            if not hasattr(self.app_bloqueo, 'codigos') or not self.app_bloqueo.codigos:
                return
            
            if texto:
                for i, codigo in enumerate(self.app_bloqueo.codigos, 1):
                    if texto in codigo.upper():
                        self.lista_sesion.insert(tk.END, f"{i}. {codigo}")
            else:
                self.cargar_sesion_actual()
            
        except Exception as e:
            print(f"❌ Error buscando en sesión: {e}")
    
    def buscar_en_historial(self, event=None):
        """Busca en el historial completo"""
        texto = self.entry_busqueda_historial.get().strip()
        
        try:
            self.lista_historial.delete(0, tk.END)
            
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            if texto:
                cursor.execute('''
                    SELECT codigo, parte_fija, fecha_hora, usuario
                    FROM escaneos 
                    WHERE codigo LIKE ? OR parte_fija LIKE ?
                    ORDER BY fecha_hora DESC
                ''', (f'%{texto}%', f'%{texto}%'))
            else:
                cursor.execute('''
                    SELECT codigo, parte_fija, fecha_hora, usuario
                    FROM escaneos 
                    ORDER BY fecha_hora DESC
                ''')
            
            count = 0
            for codigo, parte_fija, fecha, usuario in cursor.fetchall():
                fecha_corta = fecha.split()[0] if fecha else "Sin fecha"
                self.lista_historial.insert(tk.END, f"{fecha_corta} | {codigo} | Parte: {parte_fija or 'N/A'}")
                count += 1
            
            conn.close()
            
            if texto:
                self.stats_label.config(text=f"Resultados: {count} registros encontrados")
            
        except Exception as e:
            print(f"❌ Error buscando historial: {e}")
    
    def eliminar_de_sesion(self):
        """Elimina el código seleccionado de la sesión actual Y de la base de datos"""
        seleccion = self.lista_sesion.curselection()
        if not seleccion:
            messagebox.showwarning("Advertencia", "Selecciona un código para eliminar")
            return
        
        item_text = self.lista_sesion.get(seleccion[0])
        
        partes = item_text.split('. ', 1)
        if len(partes) != 2:
            messagebox.showerror("Error", "Formato de código inválido")
            return
        
        indice = int(partes[0]) - 1
        codigo = partes[1]
        
        if messagebox.askyesno("Confirmar Eliminación", 
                            f"¿Estás seguro de eliminar este código?\n\n"
                            f"Código: {codigo}\n\n"
                            f"Esto eliminará el código:\n"
                            f"1. ❌ De la sesión actual\n"
                            f"2. ❌ De la base de datos (historial)\n\n"
                            f"⚠️ El contador de faltantes aumentará en 1."):
            try:
                eliminado_bd = self.sistema_db.eliminar_escaneo(codigo)
                
                if 0 <= indice < len(self.app_bloqueo.codigos):
                    codigo_eliminar = self.app_bloqueo.codigos[indice]
                    
                    self.app_bloqueo.codigos.pop(indice)
                    
                    self.app_bloqueo.lista.delete(0, tk.END)
                    for i, cod in enumerate(self.app_bloqueo.codigos, 1):
                        self.app_bloqueo.lista.insert(tk.END, f"{i}. {cod}")
                    
                    if hasattr(self.app_bloqueo, 'control_visibilidad') and hasattr(self.app_bloqueo.control_visibilidad, 'ventana_blanca'):
                        self.app_bloqueo.control_visibilidad.ventana_blanca.actualizar_contador(
                            self.app_bloqueo.meta, 
                            len(self.app_bloqueo.codigos)
                        )
                    
                    self.app_bloqueo.guardar_sesion_actual()
                    
                    self.cargar_sesion_actual()
                    self.cargar_historial_completo()
                    
                    messagebox.showinfo("Éxito", 
                                    f"✅ Código eliminado completamente:\n\n"
                                    f"📋 Código: {codigo_eliminar}\n"
                                    f"📊 Códigos en sesión: {len(self.app_bloqueo.codigos)}\n"
                                    f"🗑️ Base de datos: {'❌ Eliminado' if eliminado_bd else '⚠️ No encontrado'}\n"
                                    f"🎯 Faltantes aumentó en: 1")
                    
                else:
                    messagebox.showerror("Error", "Índice fuera de rango")
                    
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo eliminar: {str(e)}")
                print(f"❌ Error eliminando: {e}")
    
    def eliminar_completamente(self):
        """Elimina el código de la BD y de la sesión actual"""
        seleccion = self.lista_sesion.curselection()
        if not seleccion:
            messagebox.showwarning("Advertencia", "Selecciona un código para eliminar")
            return
        
        item_text = self.lista_sesion.get(seleccion[0])
        
        partes = item_text.split('. ', 1)
        if len(partes) != 2:
            messagebox.showerror("Error", "Formato de código inválido")
            return
        
        indice = int(partes[0]) - 1
        codigo = partes[1]
        
        if messagebox.askyesno("Confirmar Eliminación TOTAL", 
                            f"⚠️ ELIMINACIÓN COMPLETA ⚠️\n\n"
                            f"¿Estás seguro de eliminar este código COMPLETAMENTE?\n\n"
                            f"Código: {codigo}\n\n"
                            f"Esto eliminará el código:\n"
                            f"1. ❌ De la sesión actual\n"
                            f"2. ❌ De la base de datos (historial)\n\n"
                            f"⚠️ El contador de faltantes aumentará en 1."):
            try:
                eliminado_bd = self.sistema_db.eliminar_escaneo(codigo)
                
                codigo_eliminar = None
                if 0 <= indice < len(self.app_bloqueo.codigos):
                    codigo_eliminar = self.app_bloqueo.codigos[indice]
                    
                    self.app_bloqueo.codigos.pop(indice)
                    
                    self.app_bloqueo.lista.delete(0, tk.END)
                    for i, cod in enumerate(self.app_bloqueo.codigos, 1):
                        self.app_bloqueo.lista.insert(tk.END, f"{i}. {cod}")
                    
                    if hasattr(self.app_bloqueo, 'control_visibilidad') and hasattr(self.app_bloqueo.control_visibilidad, 'ventana_blanca'):
                        self.app_bloqueo.control_visibilidad.ventana_blanca.actualizar_contador(
                            self.app_bloqueo.meta, 
                            len(self.app_bloqueo.codigos)
                        )
                    
                    self.app_bloqueo.guardar_sesion_actual()
                
                self.cargar_sesion_actual()
                self.cargar_historial_completo()
                
                messagebox.showinfo("Éxito", 
                                f"✅ Código ELIMINADO COMPLETAMENTE:\n\n"
                                f"📋 Código: {codigo_eliminar}\n"
                                f"🗑️ Sesión actual: ❌ Removido\n"
                                f"🗑️ Base de datos: {'❌ Eliminado' if eliminado_bd else '⚠️ No encontrado'}\n"
                                f"📊 Códigos faltantes: ↗️ Aumentó en 1")
                
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo eliminar completamente: {str(e)}")
                print(f"❌ Error eliminando completamente: {e}")
    
    def eliminar_de_historial(self):
        """Elimina el código seleccionado del historial"""
        seleccion = self.lista_historial.curselection()
        if not seleccion:
            messagebox.showwarning("Advertencia", "Selecciona un registro para eliminar")
            return
        
        item_text = self.lista_historial.get(seleccion[0])
        
        partes = item_text.split(' | ')
        if len(partes) < 2:
            messagebox.showerror("Error", "Formato de registro inválido")
            return
        
        codigo = partes[1].strip()
        
        if messagebox.askyesno("Confirmar Eliminación", 
                             f"¿Estás seguro de eliminar este registro del historial?\n\n"
                             f"Código: {codigo}\n\n"
                             f"⚠️ Esta acción no se puede deshacer."):
            try:
                eliminado = self.sistema_db.eliminar_escaneo(codigo)
                
                if eliminado:
                    if hasattr(self.app_bloqueo, 'codigos') and codigo in self.app_bloqueo.codigos:
                        self.app_bloqueo.codigos.remove(codigo)
                        self.app_bloqueo.lista.delete(0, tk.END)
                        for i, cod in enumerate(self.app_bloqueo.codigos, 1):
                            self.app_bloqueo.lista.insert(tk.END, f"{i}. {cod}")
                        
                        if hasattr(self.app_bloqueo, 'control_visibilidad') and hasattr(self.app_bloqueo.control_visibilidad, 'ventana_blanca'):
                            self.app_bloqueo.control_visibilidad.ventana_blanca.actualizar_contador(
                                self.app_bloqueo.meta, 
                                len(self.app_bloqueo.codigos)
                            )
                        
                        self.cargar_sesion_actual()
                    
                    self.cargar_historial_completo()
                    
                    messagebox.showinfo("Éxito", f"✅ Registro eliminado:\nCódigo: {codigo}")
                    
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo eliminar el registro: {str(e)}")
                print(f"❌ Error eliminando registro: {e}")
    
    def exportar_historial_excel(self):
        """Exporta el historial a Excel"""
        try:
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            cursor.execute('''
                SELECT codigo, parte_fija, fecha_hora, usuario,
                       CASE 
                         WHEN duplicado = 1 THEN 'DUPLICADO'
                         WHEN scrap = 1 THEN 'SCRAP'
                         ELSE 'VÁLIDO'
                       END as estado
                FROM escaneos 
                ORDER BY fecha_hora DESC
            ''')
            
            datos = cursor.fetchall()
            conn.close()
            
            if not datos:
                messagebox.showinfo("Información", "No hay datos para exportar")
                return
            
            fecha_actual = datetime.now().strftime("%Y%m%d_%H%M%S")
            nombre_archivo = f"historial_escaneos_{fecha_actual}.xlsx"
            excel_path = recurso_absoluto(nombre_archivo)
            
            wb = Workbook()
            ws = wb.active
            ws.title = "Historial de Escaneos"
            
            headers = ['Código', 'Parte Fija', 'Fecha/Hora', 'Usuario', 'Estado']
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col, value=header)
                cell.font = Font(bold=True)
                cell.fill = PatternFill(start_color="DDDDDD", end_color="DDDDDD", fill_type="solid")
            
            for row_idx, registro in enumerate(datos, 2):
                for col_idx, valor in enumerate(registro, 1):
                    ws.cell(row=row_idx, column=col_idx, value=valor)
            
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[column_letter].width = adjusted_width
            
            wb.save(excel_path)
            
            messagebox.showinfo("✅ Exportación Exitosa", 
                              f"Historial exportado exitosamente:\n\n{excel_path}")
            print(f"📤 Historial exportado a Excel: {excel_path}")
            
        except Exception as e:
            messagebox.showerror("Error", f"❌ Error al exportar: {str(e)}")
            print(f"❌ Error exportando historial: {e}")
    
    def limpiar_busqueda_sesion(self):
        """Limpia la búsqueda de sesión"""
        self.entry_busqueda_sesion.delete(0, tk.END)
        self.cargar_sesion_actual()
    
    def limpiar_busqueda_historial(self):
        """Limpia la búsqueda de historial"""
        self.entry_busqueda_historial.delete(0, tk.END)
        self.cargar_historial_completo()
    
    def cerrar_ventana_buscador(self):
        """Cierra la ventana del buscador"""
        if self.ventana_buscador and self.ventana_buscador.winfo_exists():
            self.ventana_buscador.grab_release()
            self.ventana_buscador.destroy()
            self.ventana_buscador = None
            print("✅ Ventana de búsqueda cerrada")

def crear_tabla_sesion_db():
    """Crea la tabla de sesión en la base de datos si no existe"""
    try:
        archivo_path = recurso_absoluto(ARCHIVO_SESION)
        conn = sqlite3.connect(archivo_path)
        cursor = conn.cursor()
        
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS sesion_actual (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT NOT NULL,
                parte_fija TEXT,
                meta INTEGER NOT NULL,
                fecha_guardado TEXT NOT NULL,
                orden INTEGER NOT NULL
            )
        ''')
        
        conn.commit()
        conn.close()
        print("✅ Tabla de sesión creada/verificada en la base de datos")
    except Exception as e:
        print(f"❌ Error creando tabla de sesión: {e}")

def guardar_sesion_actual(codigos, parte_fija, meta):
    """Guarda la sesión actual en la base de datos SQLite"""
    try:
        archivo_path = recurso_absoluto(ARCHIVO_SESION)
        
        conn = sqlite3.connect(archivo_path)
        cursor = conn.cursor()
        
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS sesion_actual (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT NOT NULL,
                parte_fija TEXT,
                meta INTEGER NOT NULL,
                fecha_guardado TEXT NOT NULL,
                orden INTEGER NOT NULL
            )
        ''')
        
        cursor.execute('DELETE FROM sesion_actual')
        
        fecha_guardado = datetime.now().isoformat()
        for i, codigo in enumerate(codigos):
            cursor.execute(
                'INSERT INTO sesion_actual (codigo, parte_fija, meta, fecha_guardado, orden) VALUES (?, ?, ?, ?, ?)',
                (codigo, parte_fija, meta, fecha_guardado, i)
            )
        
        conn.commit()
        conn.close()
        
        print(f"💾 Sesión guardada en DB: {len(codigos)} códigos, parte: {parte_fija}, meta: {meta}")
        return True
    except Exception as e:
        print(f"❌ Error guardando sesión en DB: {e}")
        return False

def cargar_sesion_guardada():
    """Carga la sesión guardada desde la base de datos SQLite"""
    try:
        archivo_path = recurso_absoluto(ARCHIVO_SESION)
        
        if not os.path.exists(archivo_path):
            print("📭 No existe archivo de sesión en DB")
            return None, None, 0
        
        conn = sqlite3.connect(archivo_path)
        cursor = conn.cursor()
        
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='sesion_actual'")
        tabla_existe = cursor.fetchone()
        
        if not tabla_existe:
            conn.close()
            print("📭 No existe tabla de sesión en DB")
            return None, None, 0
        
        cursor.execute('SELECT DISTINCT parte_fija, meta FROM sesion_actual LIMIT 1')
        info_sesion = cursor.fetchone()
        
        if not info_sesion:
            conn.close()
            print("📭 No hay datos de sesión en DB")
            return None, None, 0
        
        parte_fija, meta = info_sesion
        
        cursor.execute('SELECT codigo FROM sesion_actual ORDER BY orden')
        filas = cursor.fetchall()
        codigos = [fila[0] for fila in filas if fila[0]]
        
        conn.close()
        
        print(f"📂 Sesión cargada desde DB: {len(codigos)} códigos, parte: {parte_fija}, meta: {meta}")
        return codigos, parte_fija, meta
        
    except Exception as e:
        print(f"❌ Error cargando sesión desde DB: {e}")
        return None, None, 0

def eliminar_sesion_guardada():
    """Elimina la sesión guardada de la base de datos"""
    try:
        archivo_path = recurso_absoluto(ARCHIVO_SESION)
        
        if os.path.exists(archivo_path):
            conn = sqlite3.connect(archivo_path)
            cursor = conn.cursor()
            
            cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='sesion_actual'")
            tabla_existe = cursor.fetchone()
            
            if tabla_existe:
                cursor.execute('DELETE FROM sesion_actual')
                conn.commit()
                print("🗑️ Sesión eliminada de la base de datos")
            
            conn.close()
            return True
    except Exception as e:
        print(f"❌ Error eliminando sesión de DB: {e}")
    return False

def verificar_contenido_sesion_db():
    """Función de diagnóstico para verificar el contenido de la sesión en DB"""
    try:
        archivo_path = recurso_absoluto(ARCHIVO_SESION)
        
        if not os.path.exists(archivo_path):
            print("🔍 DIAGNÓSTICO: No existe archivo de sesión DB")
            return False
        
        conn = sqlite3.connect(archivo_path)
        cursor = conn.cursor()
        
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table'")
        tablas = cursor.fetchall()
        print(f"🔍 DIAGNÓSTICO: Tablas en DB: {tablas}")
        
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='sesion_actual'")
        tabla_sesion = cursor.fetchone()
        
        if not tabla_sesion:
            print("🔍 DIAGNÓSTICO: No existe tabla 'sesion_actual'")
            conn.close()
            return False
        
        cursor.execute('SELECT COUNT(*) FROM sesion_actual')
        count = cursor.fetchone()[0]
        print(f"🔍 DIAGNÓSTICO: {count} registros en tabla 'sesion_actual'")
        
        if count > 0:
            cursor.execute('SELECT codigo, parte_fija, meta FROM sesion_actual LIMIT 5')
            registros = cursor.fetchall()
            print(f"🔍 DIAGNÓSTICO: Primeros registros: {registros}")
        
        conn.close()
        return count > 0
        
    except Exception as e:
        print(f"❌ Error en diagnóstico DB: {e}")
        return False

def buscar_reseteos_en_codigo():
    """Busca en el código dónde se podría estar reseteando la sesión"""
    puntos_reseteo = [
        "Función: resetear_sesion_completo",
        "Función: resetear",
        "Función: eliminar_sesion_guardada",
        "Llamada a os.remove",
        "DELETE FROM sesion_actual",
        "codigos.clear()",
    ]
    
    print("🔍 PUNTOS DONDE SE PODRÍA ESTAR RESETEANDO LA SESIÓN:")
    for punto in puntos_reseteo:
        print(f"   - {punto}")

class MouseApp:
    def __init__(self, parent=None, control_visibilidad=None):
        self.sistema_db = SistemaAuditekDB()
        self.control_visibilidad = control_visibilidad
        self.letrero_temporal = None
        
        # VARIABLE NUEVA: Controlar si ya se buscó una etiqueta
        self.etiqueta_cargada = False
        self.etiqueta_actual = None
        

        # ✅ OBTENER RUTA BASE DESDE LA CONFIGURACIÓN
        self.RUTA_BASE_FIJA = config_manager.get_ruta_base()
        self.RUTA_BASE_FIJA_NORM = self.RUTA_BASE_FIJA.replace('\\', '/').strip() if self.RUTA_BASE_FIJA else ""
        if not self.RUTA_BASE_FIJA_NORM.endswith('/') and self.RUTA_BASE_FIJA_NORM:
            self.RUTA_BASE_FIJA_NORM += '/'
        
        print(f"🏭 RUTA BASE CONFIGURADA: {self.RUTA_BASE_FIJA}")
        print(f"🏭 RUTA NORMALIZADA: {self.RUTA_BASE_FIJA_NORM}")
        
        # NUEVAS VARIABLES PARA PARPADEO DE BORDES
        self.parpadeando = False
        self.parpadeo_activo = False
        self.colores_borde_mouse = ['#2196F3', '#2196F3']
        self.grosor_borde_mouse = [4, 10]
        
        self.inicializar_datos()
        self.crear_ventana_mouse(parent)
        self.letrero_temporal = LetreroTemporal(self.root_mouse)
        self.texto_original = "¡ESCRIBE LA ORDEN DE PRODUCCIÓN!\nEl borde parpadeante te indica dónde"
        self.texto_parte_cargada = "✅ Número de Orden cargada"
        self._mutex_activo = False
        self._ultimo_codigo = None
        self._ultimo_tiempo = 0.0
        self.deshabilitar_entrada_inicial()
        
        self.root_mouse.after(500, self.iniciar_parpadeo_mouse)

    def eliminar_codigos_de_bd_general(self, codigos):
        """
        Elimina una lista de códigos de la base de datos general (auditek_sistema.db)
        """
        if not codigos:
            return 0
        
        eliminados = 0
        for codigo in codigos:
            try:
                # Usar el método existente de SistemaAuditekDB
                if hasattr(self, 'sistema_db') and self.sistema_db:
                    if self.sistema_db.eliminar_escaneo(codigo):
                        eliminados += 1
                        print(f"🗑️ Código eliminado de BD general: {codigo}")
            except Exception as e:
                print(f"❌ Error eliminando {codigo} de BD general: {e}")
        
        print(f"✅ Total eliminados de BD general: {eliminados}/{len(codigos)}")
        return eliminados

    def resetear_etiqueta_completo(self):
        bloqueador.desactivar_bloqueo_mouse()
        bloqueador.desactivar_bloqueo_teclado()
        bloqueador.activar_bloqueo_teclado_especial()
        """Resetea completamente la etiqueta para permitir buscar una nueva"""
        self.etiqueta_cargada = False
        self.etiqueta_actual = None
        self.resetear_etiqueta_principal()
        print("✅ Etiqueta reseteada - Listo para buscar nueva etiqueta")
    
    def mostrar_mensaje_etiqueta_ya_cargada(self):
        """Muestra mensaje cuando ya hay una etiqueta cargada"""
        ventana_info = tk.Toplevel(self.root_mouse)
        ventana_info.title("⚠️ ETIQUETA YA CARGADA")
        ventana_info.geometry("400x200+500+400")
        ventana_info.configure(bg='#fff3e0')
        ventana_info.attributes("-topmost", True)
        ventana_info.resizable(False, False)
        
        ventana_info.grab_set()
        ventana_info.focus_force()
        
        frame_principal = tk.Frame(ventana_info, bg='#fff3e0', padx=20, pady=20)
        frame_principal.pack(fill="both", expand=True)
        
        icono = tk.Label(frame_principal, text="ℹ️", font=("Arial", 24), 
                        bg='#fff3e0', fg='#f57c00')
        icono.pack(pady=(0, 10))
        
        mensaje = tk.Label(frame_principal, 
                         text="Ya hay una etiqueta cargada para trabajar.\n\n"
                              "Si necesitas cambiar de etiqueta,\n"
                              "usa el botón '🔄 Restablecer' en la ventana principal.",
                         font=("Segoe UI", 12),
                         bg='#fff3e0', fg='#333333',
                         justify="center")
        mensaje.pack(pady=(0, 20))
        
        def cerrar():
            ventana_info.destroy()
            self.entrada_mouse.focus()
        
        btn_ok = tk.Button(frame_principal, text="ENTENDIDO",
                         command=cerrar,
                         font=("Segoe UI", 11),
                         bg="#f57c00", fg="white",
                         padx=20, pady=8)
        btn_ok.pack()
        btn_ok.focus()
        
        ventana_info.bind("<Return>", lambda e: cerrar())

    def deshabilitar_entrada_inicial(self):
        """Deshabilita la entrada de MOUSE por 7 segundos al inicio - VERSIÓN SIMPLE"""
        print("⏳ Deshabilitando MOUSE por 7 segundos para carga inicial...")
        
        self.ventana_bloqueo = tk.Toplevel(self.root_mouse)
        self.ventana_bloqueo.title("Cargando...")
        self.ventana_bloqueo.geometry("780x585+0+420")
        self.ventana_bloqueo.configure(bg='gray')
        self.ventana_bloqueo.overrideredirect(True)
        self.ventana_bloqueo.attributes("-topmost", True)
        
        self.ventana_bloqueo.grab_set()
        
        self.entrada_mouse.config(state="disabled")
        
        frame_msg = tk.Frame(self.ventana_bloqueo, bg='yellow', bd=3, relief='ridge')
        frame_msg.place(relx=0.5, rely=0.5, anchor='center', width=400, height=150)
        
        tk.Label(
            frame_msg,
            text="⏳ INICIALIZANDO NICELABEL",
            font=("Segoe UI", 16, "bold"),
            bg='yellow',
            fg='black'
        ).pack(pady=(20, 10))
        
        def parpadear(label):
            color = label.cget("bg")
            nuevo = "yellow" if color == "orange" else "orange"
            label.config(bg=nuevo)
            label.after(500, parpadear, label)

        lbl = tk.Label(
            frame_msg,
            text="¡¡.. ESPERE POR FAVOR ..!!",
            font=("Segoe UI", 14, "bold"),
            bg="yellow",
            fg="black",
            padx=10,
            pady=5
        )
        lbl.pack()

        parpadear(lbl)

        
        self.contador = 25
        self.label_contador = tk.Label(
            frame_msg,
            text=f"Tiempo restante: {self.contador}s",
            font=("Segoe UI", 14, "bold"),
            bg='yellow',
            fg='red'
        )
        self.label_contador.pack(pady=10)
        
        self.detener_parpadeo_mouse()
        
        #letrero = self.mostrar_letrero_mouse("⏳ CARGANDO NICELABEL...", 3000)
        
        self.iniciar_cuenta_regresiva()
        
        self.root_mouse.after(25000, self.habilitar_entrada_inicial_simple)

    def iniciar_cuenta_regresiva(self):
        """Actualiza el contador regresivo"""
        if self.contador > 0:
            self.contador -= 1
            if hasattr(self, 'label_contador') and self.label_contador:
                if self.contador > 0:
                    self.label_contador.config(text=f"Tiempo restante: {self.contador}s")
                    self.root_mouse.after(1000, self.iniciar_cuenta_regresiva)
                else:
                    self.label_contador.config(text="¡LISTO!")


    def leer_sesion_guardada_info(self):
        """
        Lee SOLO la información de la sesión guardada sin cargarla completamente
        Retorna (parte_fija, meta, cantidad_codigos, lista_codigos) o (None, 0, 0, [])
        """
        try:
            archivo_path = recurso_absoluto(ARCHIVO_SESION)
            
            if not os.path.exists(archivo_path):
                print("📭 No existe archivo de sesión guardada")
                return None, 0, 0, []
            
            conn = sqlite3.connect(archivo_path)
            cursor = conn.cursor()
            
            # Verificar si la tabla existe
            cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='sesion_actual'")
            if not cursor.fetchone():
                conn.close()
                return None, 0, 0, []
            
            # Obtener parte_fija y meta
            cursor.execute('SELECT DISTINCT parte_fija, meta FROM sesion_actual LIMIT 1')
            info = cursor.fetchone()
            
            if not info or not info[0]:  # parte_fija no debe ser None/vacío
                conn.close()
                return None, 0, 0, []
            
            parte_fija, meta = info
            
            # Obtener TODOS los códigos en orden
            cursor.execute('SELECT codigo FROM sesion_actual ORDER BY orden')
            codigos = [row[0] for row in cursor.fetchall()]
            cantidad = len(codigos)
            
            conn.close()
            
            print(f"📖 Info sesión: Parte='{parte_fija}', Meta={meta}, Códigos={cantidad}")
            return parte_fija, meta, cantidad, codigos
            
        except Exception as e:
            print(f"❌ Error leyendo sesión: {e}")
            return None, 0, 0, []

    def habilitar_entrada_inicial_simple(self):
        """Habilita la entrada de MOUSE - VERSIÓN CORREGIDA PARA MANTENER EL FOCO"""
        print("✅ Habilitando MOUSE después de carga inicial")
        bloqueador.desactivar_bloqueo_mouse()
        bloqueador.desactivar_bloqueo_teclado()
        bloqueador.activar_bloqueo_teclado_especial()
        if hasattr(self, 'ventana_bloqueo') and self.ventana_bloqueo:
            try:
                self.ventana_bloqueo.grab_release()
                self.ventana_bloqueo.destroy()
                delattr(self, 'ventana_bloqueo')
            except:
                pass
        
        self.entrada_mouse.config(state="normal")
        
        self.iniciar_parpadeo_mouse()
        
        def establecer_foco_despues():
            self.root_mouse.lift()
            self.root_mouse.focus_force()
            
            self.entrada_mouse.focus_set()
            self.entrada_mouse.icursor(tk.END)
            
            self.root_mouse.attributes('-topmost', True)
            
            self.root_mouse.after(1000, self.verificar_sesion_al_habilitar_mouse)
            
            print("🎯 FOCO ESTABLECIDO EN MOUSE")
        
        self.root_mouse.after(100, establecer_foco_despues)

    def verificar_sesion_al_habilitar_mouse(self):
        """Verifica si hay sesión guardada cuando se habilita MOUSE"""
        print("🔍 VERIFICANDO SESIÓN DESPUÉS DE HABILITAR MOUSE...")
        
        if hasattr(self, 'app_bloqueo') and self.app_bloqueo:
            #self.app_bloqueo.verificar_sesion_disponible()
            print("SESION ENCONTRADA")
        else:
            print("⚠️ No se puede acceder a app_bloqueo para verificar sesión")

    def iniciar_parpadeo_mouse(self):
        """Inicia el efecto de parpadeo para el borde de MOUSE"""
        if not self.parpadeo_activo:
            self.parpadeo_activo = True
            self.parpadeando = True
            self.ejecutar_parpadeo_mouse()
            print("🖱️ INICIANDO PARPADEO DE BORDE EN MOUSE")

    def detener_parpadeo_mouse(self):
        """Detiene el efecto de parpadeo para el borde de MOUSE"""
        self.parpadeo_activo = False
        self.parpadeando = False
        try:
            self.entrada_mouse.config(
                highlightbackground='SystemButtonFace', 
                highlightcolor='SystemButtonFace',
                highlightthickness=1
            )
            print("⏹️ DETENIENDO PARPADEO DE BORDE EN MOUSE")
        except:
            pass

    def ejecutar_parpadeo_mouse(self):
        """Ejecuta el efecto de parpadeo para el borde de MOUSE"""
        if not self.parpadeo_activo or not self.entrada_mouse.winfo_exists():
            return

        if self.parpadeando:
            color = self.colores_borde_mouse[0]
            grosor = self.grosor_borde_mouse[1]
        else:
            color = self.colores_borde_mouse[1]
            grosor = self.grosor_borde_mouse[0]
        
        self.entrada_mouse.config(
            highlightbackground=color,
            highlightcolor=color,
            highlightthickness=grosor
        )
        
        self.parpadeando = not self.parpadeando
        self.root_mouse.after(500, self.ejecutar_parpadeo_mouse)

    def mostrar_letrero_mouse(self, mensaje, duracion=2500):
        """Muestra letrero temporal para operaciones de mouse"""
        if not self.root_mouse or not hasattr(self.root_mouse, 'winfo_exists') or not self.root_mouse.winfo_exists():
            print("⚠️ No se puede mostrar letrero: ventana raíz no disponible")
            return None
        
        if not self.letrero_temporal:
            try:
                self.letrero_temporal = LetreroTemporal(self.root_mouse)
            except Exception as e:
                print(f"❌ Error creando letrero temporal: {e}")
                return None
        
        try:
            return self.letrero_temporal.mostrar_letrero(mensaje, duracion)
        except Exception as e:
            print(f"❌ Error mostrando letrero: {e}")
            return None
        
    def inicializar_datos(self):
        """SIMPLIFICAR - La BD ya se inicializa sola"""
        try:
            # ✅ REEMPLAZA TODO EL CÓDIGO DE ESTE MÉTODO CON ESTO:
            stats = self.sistema_db.obtener_estadisticas()
            print(f"✅ Base de datos lista. Productos: {stats.get('total_productos', 0)}")
            
            # Esto ya no es necesario, pero lo dejamos por compatibilidad
            self.lista_codigos = []
            
        except Exception as e:
            print(f"Error inicializando datos desde BD: {e}")
            import traceback
            traceback.print_exc()

            print(f"📁 Cargando archivo: {db_path}")

            # Detectar el tipo de archivo
            _, extension = os.path.splitext(db_path)
            extension = extension.lower()

            if extension in ['.xls', '.xlsx']:
                # Es un archivo Excel
                self.df = pd.read_excel(db_path)
                print(f"✅ Archivo Excel cargado: {db_path}")
                
            elif extension in ['.db', '.sqlite', '.sqlite3']:
                # Es una base de datos SQLite
                conn = sqlite3.connect(db_path)
                cursor = conn.cursor()
                
                # Obtener nombres de tablas
                cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
                tablas = cursor.fetchall()
                
                if tablas:
                    tabla_nombre = tablas[0][0]  # Usar la primera tabla
                    self.df = pd.read_sql_query(f"SELECT * FROM {tabla_nombre}", conn)
                    print(f"✅ Base de datos cargada: {db_path}, tabla: {tabla_nombre}")
                else:
                    print("Advertencia: No se encontraron tablas en la base de datos")
                    self.df = pd.DataFrame()
                    
                conn.close()
                
            else:
                # Detección automática
                try:
                    self.df = pd.read_excel(db_path)
                    print(f"✅ Archivo Excel detectado automáticamente: {db_path}")
                except:
                    try:
                        conn = sqlite3.connect(db_path)
                        cursor = conn.cursor()
                        cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
                        tablas = cursor.fetchall()
                        
                        if tablas:
                            tabla_nombre = tablas[0][0]
                            self.df = pd.read_sql_query(f"SELECT * FROM {tabla_nombre}", conn)
                            print(f"✅ Base de datos detectada automáticamente: {db_path}")
                        conn.close()
                    except Exception as e:
                        print(f"Error en detección automática: {e}")
                        self.df = pd.DataFrame()

            # Buscar la columna de códigos (flexible con el nombre)
            columnas_posibles = ['Codigo cliente', 'Código cliente', 'Codigo', 'Código', 'codigo_cliente']
            columna_encontrada = None
            
            for columna in columnas_posibles:
                if columna in self.df.columns:
                    columna_encontrada = columna
                    break
            
            if columna_encontrada:
                self.columna_codigos = columna_encontrada
                self.lista_codigos = self.df[self.columna_codigos].astype(str).tolist()
                print(f"✅ {len(self.lista_codigos)} códigos cargados de la columna '{columna_encontrada}'")
            else:
                self.lista_codigos = []
                if not self.df.empty:
                    print(f"Advertencia: No se encontró columna de códigos. Columnas disponibles: {list(self.df.columns)}")
                else:
                    print("Advertencia: DataFrame vacío")
                
        except Exception as e:
            print(f"Error inicializando datos: {e}")
            import traceback
            traceback.print_exc()
            self.df = pd.DataFrame()
            self.lista_codigos = []

    def crear_ventana_mouse(self, parent):
        self.root_mouse = tk.Toplevel(parent)
        self.root_mouse.title("MOUSE SCAN APP")
        self.root_mouse.geometry("780x585+0+420")
        self.root_mouse.overrideredirect(True)
        self.root_mouse.attributes("-topmost", True)
        self.root_mouse.protocol("WM_DELETE_WINDOW", self.intentar_cerrar_mouse)
        self.root_mouse.resizable(False, False)
        self.root_mouse.configure(bg="SystemButtonFace")
        
        self.texto_original = "¡ESCRIBE LA ORDEN DE PRODUCCIÓN!\nEl borde parpadeante te indica dónde" # self.texto_original = "¡ESCANEA EL AUFNR (ORDEN DE PRODUCCIÓN)!\nEl borde parpadeante te indica dónde"
        self.texto_parte_cargada = "✅ Número de Parte Cargado"

        # === TEXTO PRINCIPAL (siempre arriba) ===
        self.etiqueta_principal = tk.Label(
            self.root_mouse,
            text=self.texto_original,
            font=("Segoe UI", 22, "bold"),
            fg="#d32f2f",
            bg="SystemButtonFace",
            justify="center"
        )
        self.etiqueta_principal.place(x=390, y=50, anchor="center")

        # === ICONO (justo debajo del texto) ===
        self.label_icono = tk.Label(
            self.root_mouse,
            text="👇",
            font=("Segoe UI", 40),
            bg="SystemButtonFace"
        )
        self.label_icono.place(x=390, y=120, anchor="center")

        # === ENTRADA DE TEXTO (debajo del icono) ===
        self.entrada_mouse = tk.Entry(
            self.root_mouse, 
            font=("Consolas", 30),
            relief="flat",
            highlightbackground='SystemButtonFace',
            highlightcolor='SystemButtonFace',
            highlightthickness=1,
            bg='white',
            fg='black'
        )
        self.entrada_mouse.place(x=390, y=190, width=740, height=60, anchor="center")
        self.entrada_mouse.focus()
        self.entrada_mouse.focus_force()
        self.entrada_mouse.bind("<Return>", self.procesar_aufnr) #   self.entrada_mouse.bind("<Return>", self.procesar_aufnr)

        # === RESULTADO (debajo de la entrada) ===
        self.resultado_mouse = tk.Label(
            self.root_mouse, 
            text="", 
            font=("Segoe UI", 30), 
            fg="blue",
            bg="SystemButtonFace"
        )
        self.resultado_mouse.place(x=390, y=230, anchor="center")

        # === FRAME PARA LA IMAGEN (ocupa casi toda la ventana) ===
        self.frame_imagen = tk.Frame(self.root_mouse, bg='white', relief='ridge', bd=2)
        self.frame_imagen.place(x=20, y=230, width=740, height=480)  # Posición fija
        
        self.label_imagen = tk.Label(self.frame_imagen, bg='white', text="")
        self.label_imagen.pack(expand=True, fill='both')
        
        # Variable para guardar la imagen actual
        self.imagen_actual = None

        # Guardar posiciones originales para restaurar después
        self.posiciones_originales = {
            'texto_y': 50,
            'icono_y': 120,
            'entrada_y': 190,
            'resultado_y': 230,
            'imagen_y': 280
        }

        threading.Thread(target=self.observar_estado_bloqueo, daemon=True).start()
        
        print("✅ Ventana Mouse creada con posiciones fijas")

    def procesar_codigo(self, event=None):
        # ✅ VERIFICAR SI YA SE CARGÓ UNA ETIQUETA
        if self.etiqueta_cargada:
            self.mostrar_mensaje_etiqueta_ya_cargada()
            self.entrada_mouse.delete(0, tk.END)
            self.entrada_mouse.focus()
            return
        
        codigo = self.entrada_mouse.get().strip()
        if not codigo:
            return
        
        print(f"📥 Código recibido para buscar etiqueta: '{codigo}'")
        
        self.entrada_mouse.delete(0, tk.END)
        self.entrada_mouse.config(state="disabled")
        
        self.detener_parpadeo_mouse()
        
        letrero_instance = self.mostrar_letrero_mouse("🔍 PROCESANDO CÓDIGO ESCANEADO...")
        
        self.ocultar_ventana_pequena()
        
        def procesar_en_hilo():
            try:
                codigo_limpio = self.limpiar_codigo(codigo)
                codigo_formateado = self.formatear_codigo(codigo_limpio)
                print(f"🔄 Código limpiado: '{codigo_limpio}', formateado: '{codigo_formateado}'")
                
                self.verificar_posiciones(codigo_formateado)
                
                numero = self.buscar_mejor_codigo(codigo_formateado)
                
                if letrero_instance:
                    letrero_instance.cerrar_letrero()

                self.root_mouse.after(0, lambda: self.finalizar_procesamiento(numero, codigo))
            except Exception as e:
                self.root_mouse.after(0, lambda: self.rehabilitar_entrada_y_mostrar_error(e))
                
        def rehabilitar_entrada_y_mostrar_error(error):
            self.entrada_mouse.config(state="normal")
            self.entrada_mouse.focus()
            print(f"❌ Error procesando código: {error}")
            self.mostrar_ventana_pequena()
        
        threading.Thread(target=procesar_en_hilo, daemon=True).start()

    # ================= NUEVOS MÉTODOS PARA MANEJO DE AUFNR =================

    def procesar_aufnr(self, event=None):
        """Procesa el AUFNR escaneado en lugar del código de pieza"""
        aufnr = self.entrada_mouse.get().strip()
        if not aufnr:
            return
        
        # Validación básica
        if not aufnr.isdigit() or len(aufnr) < 7:
            self.mostrar_alerta_aufnr_invalido(aufnr)
            self.entrada_mouse.delete(0, tk.END)
            self.entrada_mouse.focus()
            return
        
        print(f"📥 AUFNR recibido: '{aufnr}'")
        self.entrada_mouse.delete(0, tk.END)
        # Deshabilitar entrada y mostrar proceso
        self.entrada_mouse.config(state="disabled")
        self.detener_parpadeo_mouse()
        
        letrero = self.mostrar_letrero_mouse("🔍 BUSCANDO AUFNR EN SERVIDOR...")
        
        # Iniciar hilo de procesamiento
        threading.Thread(target=self.procesar_aufnr_en_hilo, 
                        args=(aufnr, letrero), daemon=True).start()

    def mostrar_alerta_aufnr_invalido(self, aufnr):
        """Muestra alerta cuando el AUFNR no es válido"""
        ventana = tk.Toplevel(self.root_mouse)
        ventana.title("❌ AUFNR INVÁLIDO")
        ventana.geometry("1920x1080+0+0")
        ventana.configure(bg='#ffebee')
        ventana.attributes("-topmost", True)
        ventana.grab_set()
        
        frame = tk.Frame(ventana, bg='#ffebee', padx=20, pady=20)
        frame.pack(fill="both", expand=True)
        
        tk.Label(frame, text="⚠️", font=("Arial", 48), bg='#ffebee', fg='#f44336').pack()
        tk.Label(frame, text="ORDEN DE PRODUCCION INVÁLIDO", font=("Segoe UI", 48, "bold"), 
                bg='#ffebee', fg='#f44336').pack(pady=10)
        tk.Label(frame, text=f"El código Escrito:\n\n{aufnr}\n\nNo es una Orden de Producción válido.\nDebe ser un número de al menos 7 dígitos.",
                font=("Segoe UI", 40), bg='#ffebee', fg='#333', justify="center").pack(pady=10)
        
        tk.Button(frame, text="ENTENDIDO", command=ventana.destroy,
                bg='#f44336', fg='white', font=("Segoe UI", 40), padx=20).pack(pady=10)

    def procesar_aufnr_en_hilo(self, aufnr, letrero):
        """Procesa el AUFNR en un hilo separado con validación de ruta fija"""
        try:
            # 1. CONECTAR A SQL SERVER
            print("🔌 Conectando a SQL Server...")
            location_manager = LocationManager()
            if not location_manager.connect():
                self.root_mouse.after(0, lambda: self.mostrar_error_conexion(letrero))
                return
            
            # 2. OBTENER DATOS DEL AUFNR
            aufnr_data = self.obtener_datos_aufnr(location_manager, aufnr)
            if not aufnr_data:
                location_manager.disconnect()
                self.root_mouse.after(0, lambda: self.mostrar_aufnr_no_encontrado(aufnr, letrero))
                return
            
            sap_material_no = aufnr_data['SAPMaterialNo']
            fila_sql = aufnr_data['FilaSQL']
            
            print(f"✅ SAP Material: {sap_material_no}")
            print(f"✅ Fila SQL: {fila_sql}")
            
            # 3. BUSCAR UBICACIONES EN Z_NLLocations
            print("🔍 Buscando ubicaciones...")
            locations = location_manager.get_locations_by_sap(sap_material_no)
            if not locations:
                location_manager.disconnect()
                self.root_mouse.after(0, lambda: self.mostrar_sin_ubicaciones(sap_material_no, letrero))
                return
            
            locations_con_ruta = [loc for loc in locations if loc['File Location']]
            if not locations_con_ruta:
                self.root_mouse.after(0, lambda: self.mostrar_sin_rutas(letrero))
                location_manager.disconnect()
                return

            # 🔥 VALIDACIÓN CON RUTA FIJA
            ruta_orden = locations_con_ruta[0]['File Location'].replace('\\', '/').strip()
            if not ruta_orden.endswith('/'):
                ruta_orden += '/'

            print(f"🔍 Comparando rutas:")
            print(f"   • Ruta de la orden: {ruta_orden}")
            print(f"   • Ruta fija esperada: {self.RUTA_BASE_FIJA_NORM}")

            # Validar si la ruta de la orden coincide con la ruta fija
            if not self.validar_ruta_con_fija(ruta_orden):
                location_manager.disconnect()
                print(f"❌ ¡VALIDACIÓN FALLIDA! La orden no corresponde a esta zona")
                self.root_mouse.after(0, lambda: self.mostrar_orden_no_disponible(sap_material_no))
                return

            print(f"✅ ¡VALIDACIÓN EXITOSA! La orden SÍ corresponde a esta zona")
            
            # SELECCIÓN AUTOMÁTICA DE UBICACIÓN
            suggested = location_manager.get_suggested_location(locations_con_ruta)
            if suggested:
                selected_location = suggested
            else:
                selected_location = locations_con_ruta[0]
            
            fila_znl = selected_location['FilaNumero']
            ruta_base = selected_location['File Location']
            
            print(f"📍 Ubicación seleccionada:")
            print(f"   • Fila ZNL: {fila_znl}")
            print(f"   • Ruta: {ruta_base}")
            
            # Cerrar conexión SQL (ya no la necesitamos)
            location_manager.disconnect()
            
            # ========== BUSCAR EN EXCEL PARA OBTENER TODA LA INFORMACIÓN ==========
            ruta_excel_completa = self.construir_ruta_excel_fijo()
            print(f"📁 Buscando Excel en ruta fija: {ruta_excel_completa}")
            
            excel_result = self.buscar_en_excel_con_ruta_fija(ruta_excel_completa, sap_material_no)
            
            # Verificar si la búsqueda en Excel fue exitosa
            if not excel_result['success']:
                self.root_mouse.after(0, lambda: self.mostrar_error_excel(excel_result.get('mensaje', 'Error desconocido'), letrero))
                return
            
            # ✅ Tenemos toda la información del Excel
            fila_excel = excel_result['fila_excel']
            std_pack = excel_result['std_pack']
            codigo_cliente_excel = excel_result['codigo_cliente']
            df_excel = excel_result.get('df_excel')
            
            # ========== PRIMERO: COMPLETAR TODO EL PROCESO DE NUEVA ORDEN ==========
            print("🔄 Procesando nueva orden COMPLETAMENTE...")
            
            # Mostrar imagen si está disponible
            if df_excel is not None and hasattr(df_excel, 'imagenes'):
                indice_imagen = fila_excel - 1
                if 0 <= indice_imagen < len(df_excel.imagenes):
                    imagen_pil = df_excel.imagenes[indice_imagen]
                    if imagen_pil:
                        self.root_mouse.after(0, lambda img=imagen_pil: self.establecer_parte_cargada(img))
                        print(f"✅ Imagen programada para mostrar en UI")
                    else:
                        print(f"⚠️ No hay imagen disponible para la fila {fila_excel}")
                else:
                    print(f"⚠️ Índice de imagen {indice_imagen} fuera de rango")
            else:
                print("⚠️ No hay imágenes disponibles en el Excel remoto")
                self.root_mouse.after(0, self.establecer_parte_cargada)
            
            # Enviar a NiceLabel (completar el proceso)
            self.root_mouse.after(0, lambda fe=fila_excel, fz=fila_znl, fs=fila_sql, 
                                        cc=codigo_cliente_excel, sm=sap_material_no, sp=std_pack: 
                                    self.finalizar_proceso_aufnr(fe, fz, fs, cc, sm, sp))
            time.sleep(10)
            # ========== AHORA SÍ: DESPUÉS DE TODO, PREGUNTAR POR SESIÓN GUARDADA ==========
            parte_fija_guardada, meta_guardada, cantidad_codigos, codigos_guardados = self.leer_sesion_guardada_info()
            
            import re
            import queue
            
            # Solo si hay sesión guardada y hay código de cliente del Excel
            if parte_fija_guardada and codigo_cliente_excel:
                guardada_norm = re.sub(r'\s+', '', parte_fija_guardada)
                nueva_norm = re.sub(r'\s+', '', codigo_cliente_excel)
                
                if guardada_norm == nueva_norm:
                    print(f"✅ Coincidencia después de normalizar: '{guardada_norm}' == '{nueva_norm}'")
                    
                    respuesta_queue = queue.Queue()
                    
                    # ⭐ AQUÍ PREGUNTO - DESPUÉS DE TODO EL PROCESO COMPLETO
                    self.root_mouse.after(0, lambda: self.preguntar_restaurar_codigos(
                        cantidad_codigos, meta_guardada, codigo_cliente_excel, codigos_guardados, respuesta_queue
                    ))
                    
                    # Esperar respuesta (máximo 30 segundos)
                    try:
                        respuesta = respuesta_queue.get(timeout=30)
                    except queue.Empty:
                        respuesta = False
                        print("⏱️ Timeout esperando respuesta del usuario")
                    
                    if respuesta:
                        print("✅ Usuario eligió RESTAURAR CÓDIGOS DESPUÉS DE NUEVA ORDEN")
                        
                        # ✅ RESTAURAR CÓDIGOS EN app_bloqueo
                        if hasattr(self, 'app_bloqueo') and self.app_bloqueo:
                            app = self.app_bloqueo
                            
                            # Limpiar sesión actual (0 códigos)
                            app.codigos.clear()
                            app.lista.delete(0, tk.END)
                            
                            # Cargar códigos guardados
                            app.codigos = codigos_guardados.copy()
                            for i, cod in enumerate(codigos_guardados, 1):
                                app.lista.insert(tk.END, f"{i}. {cod}")
                            
                            # Actualizar contador
                            if hasattr(app, 'control_visibilidad') and hasattr(app.control_visibilidad, 'ventana_blanca'):
                                app.control_visibilidad.ventana_blanca.actualizar_contador(meta_guardada, len(codigos_guardados))
                            
                            # Iniciar parpadeo si no está completa
                            if len(codigos_guardados) < meta_guardada:
                                app.iniciar_parpadeo_escanero()
                            else:
                                app.entry.config(state=tk.DISABLED)
                            
                            print(f"✅ Códigos restaurados: {len(codigos_guardados)} de {meta_guardada}")
                        
                        # Eliminar la sesión guardada
                        eliminar_sesion_guardada()
                        
                        # Mostrar mensaje de éxito
                        self.root_mouse.after(0, lambda: messagebox.showinfo(
                            "✅ CÓDIGOS RESTAURADOS", 
                            f"Se restauraron {len(codigos_guardados)} códigos de la sesión anterior.\n"
                            f"Faltan {meta_guardada - len(codigos_guardados)} por escanear."
                        ))
                    else:
                        print("ℹ️ Usuario NO quiso restaurar - eliminando códigos de BD general")
                        
                        # 🔥 CASO 1: Usuario dijo NO → Eliminar códigos de BD general
                        if codigos_guardados:
                            self.eliminar_codigos_de_bd_general(codigos_guardados)
                        
                        # Eliminar la sesión guardada
                        eliminar_sesion_guardada()
                                      
                elif parte_fija_guardada:
                    # ❌ DIFERENTE PARTE FIJA - Eliminar sesión guardada automáticamente
                    print(f"❌ Parte fija diferente: Guardada='{parte_fija_guardada}', Nueva='{codigo_cliente_excel}'")
                    print("🗑️ Eliminando sesión guardada automáticamente...")
                    
                    # 🔥 CASO 2: Orden diferente → Eliminar códigos de BD general
                    if codigos_guardados:
                        self.eliminar_codigos_de_bd_general(codigos_guardados)
                    
                    eliminar_sesion_guardada()
                    
                    # Limpiar códigos en memoria si existen
                    if hasattr(self, 'app_bloqueo') and self.app_bloqueo and self.app_bloqueo.codigos:
                        self.app_bloqueo.codigos.clear()

            else:
                print("ℹ️ No hay sesión guardada para restaurar")
            
            if letrero:
                self.root_mouse.after(0, letrero.cerrar_letrero)
            
        except Exception as e:
            print(f"❌ Error en procesar_aufnr_en_hilo: {e}")
            import traceback
            traceback.print_exc()
            if letrero:
                self.root_mouse.after(0, lambda: letrero.cerrar_letrero())
            self.root_mouse.after(0, lambda e=e, l=letrero: self.mostrar_error_general(str(e), l))

    def preguntar_restaurar_codigos(self, cantidad, meta, parte_fija, codigos_guardados, respuesta_queue):
        """
        Pregunta al usuario si quiere restaurar SOLO los códigos
        Si acepta, carga los códigos en app_bloqueo y actualiza contador
        """
        # Crear ventana de diálogo
        ventana = tk.Toplevel(self.root_mouse)
        ventana.title("📂 SESIÓN GUARDADA ENCONTRADA")
        ventana.geometry("550x450+500+300")
        ventana.configure(bg='#e8f4fd')
        ventana.attributes("-topmost", True)
        ventana.resizable(False, False)
        ventana.grab_set()
        ventana.focus_force()
        
        frame = tk.Frame(ventana, bg='#FFD700', padx=20, pady=20)
        frame.pack(fill="both", expand=True)
        
        # Icono
        icono = tk.Label(frame, text="🔄", font=("Arial", 40), bg='#FFD700', fg='#2196F3')
        icono.pack(pady=(0, 10))
        
        # Título
        titulo = tk.Label(frame, text="¡SESIÓN PARCIAL ENCONTRADA!", 
                        font=("Segoe UI", 18, "bold"), bg='#FFD700', fg='#d32f2f')
        titulo.pack(pady=(0, 15))
        
        # Información
        info_text = f"📋 Código de Cliente: {parte_fija}\n"
        info_text += f"📊 Códigos guardados: {cantidad} de {meta}\n"
        info_text += f"🔢 Faltantes por escanear: {meta - cantidad}\n\n"
        info_text += "¿Deseas restaurar estos códigos?\n"
        info_text += "SÍ: Se cargarán los códigos y el contador se actualizará\n"
        info_text += "NO: Se empezará una nueva sesión (se perderán los códigos guardados)"
        
        info = tk.Label(frame, text=info_text, font=("Segoe UI", 11), 
                    bg='#FFD700', fg='#333', justify="left", wraplength=500)
        info.pack(pady=(0, 20))
        
        def restaurar():
            # ✅ SOLO RESTAURAR CÓDIGOS - NADA MÁS
            if hasattr(self, 'app_bloqueo') and self.app_bloqueo:
                app = self.app_bloqueo
                
                # Limpiar sesión actual
                app.codigos.clear()
                app.lista.delete(0, tk.END)
                
                # Cargar códigos guardados
                app.codigos = codigos_guardados.copy()
                for i, cod in enumerate(codigos_guardados, 1):
                    app.lista.insert(tk.END, f"{i}. {cod}")
                
                # La parte fija y meta ya están establecidas (vienen del flujo normal)
                # app.parte_fija ya debería ser parte_fija
                # app.meta ya debería ser meta
                
                # ✅ SOLO ACTUALIZAR CONTADOR
                if hasattr(app, 'control_visibilidad') and hasattr(app.control_visibilidad, 'ventana_blanca'):
                    app.control_visibilidad.ventana_blanca.actualizar_contador(meta, len(codigos_guardados))
                
                # Iniciar parpadeo si no está completa
                if len(codigos_guardados) < meta:
                    app.iniciar_parpadeo_escanero()
                else:
                    app.entry.config(state=tk.DISABLED)
                
                print(f"✅ Códigos restaurados: {len(codigos_guardados)} de {meta}")
                
                # ✅ NO reenviar a NiceLabel
                # ✅ NO mostrar imagen
                # ✅ NO reprocesar parte fija
                
                # Eliminar la sesión guardada (ya no la necesitamos)
                eliminar_sesion_guardada()
                
                respuesta_queue.put(True)
                ventana.destroy()
                
                # Mostrar mensaje de confirmación simple
                messagebox.showinfo("✅ CÓDIGOS RESTAURADOS", 
                                f"Se cargaron {len(codigos_guardados)} códigos.\n"
                                f"Faltan {meta - len(codigos_guardados)} por escanear.")
            else:
                respuesta_queue.put(False)
                ventana.destroy()
        
        def nueva_sesion():
            # Usuario no quiere restaurar
            eliminar_sesion_guardada()
            respuesta_queue.put(False)
            ventana.destroy()
        
        # Botones
        btn_frame = tk.Frame(frame, bg='#FFD700')
        btn_frame.pack(pady=10)
        
        btn_restaurar = tk.Button(btn_frame, text="SÍ, RESTAURAR CÓDIGOS", 
                                command=restaurar, font=("Segoe UI", 12, "bold"),
                                bg="#4CAF50", fg="white", padx=15, pady=8, width=18)
        btn_restaurar.grid(row=0, column=0, padx=5)
        
        btn_nuevo = tk.Button(btn_frame, text="NO, NUEVA SESIÓN", 
                            command=nueva_sesion, font=("Segoe UI", 12, "bold"),
                            bg="#f44336", fg="white", padx=15, pady=8, width=18)
        btn_nuevo.grid(row=0, column=1, padx=5)
        
        # Atajos de teclado
        ventana.bind('<Return>', lambda e: restaurar())
        ventana.bind('<Escape>', lambda e: nueva_sesion())
        
        # Centrar
        ventana.update_idletasks()
        x = (ventana.winfo_screenwidth() - ventana.winfo_width()) // 2
        y = (ventana.winfo_screenheight() - ventana.winfo_height()) // 2
        ventana.geometry(f'+{x}+{y}')



    def validar_ruta_con_fija(self, ruta_orden):
        """
        Valida si la ruta de la orden coincide con la ruta fija de la estación.
        Retorna True si coinciden, False si no.
        """
        if not self.RUTA_BASE_FIJA_NORM:
            print("⚠️ No hay ruta base configurada para esta estación")
            return True  # Permitir si no hay ruta configurada
        
        if not ruta_orden:
            print("⚠️ Ruta de orden vacía")
            return False
        
        # Normalizar ruta de orden
        ruta_orden_norm = ruta_orden.lower().replace('\\', '/').strip()
        if not ruta_orden_norm.endswith('/'):
            ruta_orden_norm += '/'
        
        # Opción 1: Comparación exacta
        if ruta_orden_norm == self.RUTA_BASE_FIJA_NORM.lower():
            print(f"✅ Validación exacta: Rutas idénticas")
            return True
        
        # Opción 2: La ruta fija está CONTENIDA en la ruta de la orden
        if self.RUTA_BASE_FIJA_NORM.lower() in ruta_orden_norm:
            print(f"✅ Validación por contenido: Ruta fija está en ruta orden")
            return True
        
        # Opción 3: Comparar solo el servidor y carpeta principal
        import re
        patron = re.escape(self.RUTA_BASE_FIJA_NORM).replace(r'\/', r'[/\\]')
        if re.search(patron, ruta_orden_norm, re.IGNORECASE):
            print(f"✅ Validación por patrón: Coincidencia encontrada")
            return True
        
        print(f"❌ Validación fallida: Las rutas no coinciden")
        print(f"   Ruta esperada: {self.RUTA_BASE_FIJA_NORM}")
        print(f"   Ruta recibida: {ruta_orden_norm}")
        return False


    def construir_ruta_excel_fijo(self):
        """
        Construye la ruta completa al archivo Excel usando la ruta fija de configuración.
        """
        if not self.RUTA_BASE_FIJA_NORM:
            print("❌ No hay ruta base configurada para buscar Excel")
            return None
        
        # Normalizar la ruta fija
        ruta_base = self.RUTA_BASE_FIJA_NORM
        
        # Nombre del archivo Excel (de la configuración o por defecto)
        nombre_archivo = config_manager.get('archivos_excel.nombre_archivo', 'Etiqueta AUDI interna.xlsx')
        ruta_completa = ruta_base + nombre_archivo
        
        print(f"📁 Ruta Excel construida: {ruta_completa}")
        return ruta_completa


    def obtener_indice_por_fila(self, fila_excel):
        """
        Convierte el número de fila de Excel (1-based) al índice del DataFrame (0-based)
        """
        try:
            if not hasattr(self, 'df') or self.df is None or self.df.empty:
                print("⚠️ DataFrame no disponible")
                return None
            
            # fila_excel viene como 1-based (fila 1 = primera fila de datos)
            # El índice en pandas es 0-based, así que restamos 1
            indice = fila_excel - 1
            
            # Verificar que el índice sea válido
            if 0 <= indice < len(self.df):
                print(f"📊 Fila Excel {fila_excel} → Índice DataFrame {indice}")
                return indice
            else:
                print(f"⚠️ Índice {indice} fuera de rango (0-{len(self.df)-1})")
                return None
                
        except Exception as e:
            print(f"❌ Error obteniendo índice: {e}")
            return None

    def obtener_datos_aufnr(self, location_manager, aufnr):
        """Obtiene datos del AUFNR desde SQL Server (SOLO SAPMaterialNo)"""
        try:
            cursor = location_manager.cursor
            
            # Obtener fila SQL (posición)
            cursor.execute("""
                SELECT COUNT(*) + 0
                FROM dbo.Z_ProdOrder
                WHERE AUFNR <= ?
            """, (aufnr,))
            fila_sql = cursor.fetchone()[0]
            
            # Obtener información del AUFNR (SOLO SAPMaterialNo)
            cursor.execute("""
                SELECT p.SAPMaterialNo
                FROM dbo.Z_ProdOrder p
                WHERE p.AUFNR = ?
            """, (aufnr,))
            
            resultado = cursor.fetchone()
            
            if resultado:
                return {
                    'SAPMaterialNo': resultado[0],
                    'FilaSQL': fila_sql
                }
            return None
            
        except Exception as e:
            print(f"❌ Error en obtener_datos_aufnr: {e}")
            return None

    def mostrar_selector_ubicacion(self, locations, sap_material_no, result_queue):
        """Muestra el selector de ubicaciones (se ejecuta en hilo principal)"""
        try:
            selected_location, fila_znl = seleccionar_ubicacion(
                locations, f"Seleccionar ubicación para SAP: {sap_material_no}")
            result_queue.put((selected_location, fila_znl))
        except Exception as e:
            print(f"❌ Error en selector ubicación: {e}")
            result_queue.put((None, None))

    def buscar_en_excel_con_ruta_fija(self, ruta_excel_completa, sap_material_no):
        """
        Busca el código SAP en el Excel ubicado en la ruta fija.
        SIEMPRE retorna un diccionario, nunca None.
        """
        try:
            print(f"🔍 BUSCANDO ARCHIVO EXCEL EN RUTA FIJA:")
            print(f"   • Ruta completa: {ruta_excel_completa}")
            
            # Verificar si el archivo existe
            if not os.path.exists(ruta_excel_completa):
                print(f"❌ Archivo no encontrado en: {ruta_excel_completa}")
                
                # Intentar con .xls como fallback
                ruta_excel_completa = ruta_excel_completa.replace('.xlsx', '.xls')
                if os.path.exists(ruta_excel_completa):
                    print(f"✅ Usando archivo .xls como fallback: {ruta_excel_completa}")
                else:
                    return {
                        'success': False, 
                        'mensaje': f"Archivo Excel no encontrado en ruta:\n{ruta_excel_completa}"
                    }
            
            print(f"✅ Archivo Excel encontrado: {ruta_excel_completa}")
            
            # CARGAR EL ARCHIVO EXCEL
            try:
                df_excel = pd.read_excel(ruta_excel_completa)
                print(f"📊 Excel cargado exitosamente")
                print(f"📊 Total de filas: {len(df_excel)}")
                print(f"📊 Columnas disponibles: {list(df_excel.columns)}")
                
                # Extraer imágenes si es .xlsx
                imagenes_extraidas = []
                if ruta_excel_completa.lower().endswith('.xlsx'):
                    try:
                        with zipfile.ZipFile(ruta_excel_completa, 'r') as archivo_zip:
                            archivos_media = [f for f in archivo_zip.namelist() if f.startswith("xl/media/")]
                            archivos_media.sort()
                            
                            print(f"🖼️  Encontradas {len(archivos_media)} imágenes en el Excel")
                            
                            for nombre_imagen in archivos_media:
                                try:
                                    datos_imagen = archivo_zip.read(nombre_imagen)
                                    imagen = Image.open(io.BytesIO(datos_imagen))
                                    imagenes_extraidas.append(imagen)
                                except Exception as e:
                                    print(f"⚠️ Error extrayendo imagen {nombre_imagen}: {e}")
                                    imagenes_extraidas.append(None)
                            
                            df_excel.imagenes = imagenes_extraidas
                            print(f"✅ {len(imagenes_extraidas)} imágenes extraídas y guardadas")
                            
                    except Exception as e:
                        print(f"⚠️ Error extrayendo imágenes del Excel: {e}")
                        df_excel.imagenes = []
                else:
                    df_excel.imagenes = []
                    print("⚠️ El archivo no es .xlsx, no se pueden extraer imágenes")
            
            except Exception as e:
                print(f"❌ Error cargando Excel: {e}")
                return {
                    'success': False,
                    'mensaje': f"Error al cargar el archivo Excel: {str(e)}"
                }
            
            # ===== 🔥 LÓGICA DE BÚSQUEDA (ESTA PARTE FALTABA) =====
            print(f"\n🔍 INICIO BÚSQUEDA EN EXCEL FIJO: '{sap_material_no}'")
            
            # Hacer una copia para no modificar el original
            df_busqueda = df_excel.copy()
            
            # Convertir todo a texto y limpiar
            for col in df_busqueda.columns:
                df_busqueda[col] = df_busqueda[col].astype(str).str.strip()
            
            # BUSCAR EN COLUMNA 'NUMERO SAP'
            columna_busqueda = None
            if 'NUMERO SAP' in df_busqueda.columns:
                columna_busqueda = 'NUMERO SAP'
                print(f"  ✅ Columna encontrada: 'NUMERO SAP'")
            else:
                # Buscar columnas alternativas
                columnas_con_sap = [col for col in df_busqueda.columns if 'SAP' in col.upper()]
                if columnas_con_sap:
                    columna_busqueda = columnas_con_sap[0]
                    print(f"  ✅ Usando columna alternativa: '{columna_busqueda}'")
                else:
                    columna_busqueda = df_busqueda.columns[0]
                    print(f"  ⚠️  Usando primera columna: '{columna_busqueda}'")
            
            # 1. Búsqueda exacta
            mask_exacta = df_busqueda[columna_busqueda] == sap_material_no
            resultados_exactos = df_busqueda[mask_exacta]
            
            if not resultados_exactos.empty:
                print(f"  ✅ ENCONTRADO EXACTO: {len(resultados_exactos)} registro(s)")
                resultados = resultados_exactos.copy()
                resultados['FilaExcel'] = resultados.index + 1
            else:
                print(f"  ⚠️  No encontrado exactamente. Buscando variaciones...")
                
                # 2. Búsqueda por parte media (para códigos con guiones)
                if '-' in sap_material_no:
                    partes = sap_material_no.split('-')
                    if len(partes) >= 2:
                        parte_media = partes[1]
                        print(f"  🔍 Buscando parte media: '{parte_media}'")
                        
                        mask_media = df_busqueda[columna_busqueda].str.contains(parte_media, na=False)
                        resultados_media = df_busqueda[mask_media]
                        
                        if not resultados_media.empty:
                            print(f"  ✅ ENCONTRADO POR PARTE MEDIA: {len(resultados_media)} registro(s)")
                            resultados = resultados_media.copy()
                            resultados['FilaExcel'] = resultados.index + 2
                        else:
                            resultados = None
                    else:
                        resultados = None
                else:
                    resultados = None
                
                # 3. Si aún no hay resultados, buscar en TODAS las columnas
                if resultados is None or resultados.empty:
                    print(f"  🔍 Último intento: buscando en TODAS las columnas...")
                    
                    for col in df_busqueda.columns:
                        if col != columna_busqueda:
                            try:
                                mask = df_busqueda[col].str.contains(sap_material_no.replace('-', ''), na=False)
                                resultados_col = df_busqueda[mask]
                                
                                if not resultados_col.empty:
                                    print(f"  ⚠️  Encontrado en columna alternativa: '{col}'")
                                    resultados = resultados_col.copy()
                                    resultados['FilaExcel'] = resultados.index + 2
                                    break
                            except:
                                continue
            
            # Verificar si encontramos algo
            if resultados is None or resultados.empty:
                print(f"\n❌ NO SE ENCONTRÓ EL CÓDIGO '{sap_material_no}' en el Excel")
                
                return {
                    'success': False, 
                    'mensaje': f"CÓDIGO SAP '{sap_material_no}' NO ENCONTRADO EN EL EXCEL"
                }
            
            # ===== PROCESAR RESULTADOS =====
            print(f"\n✅ ¡ÉXITO! Encontrados {len(resultados)} registro(s) en Excel")
            
            # Si hay múltiples registros, mostrar selector
            if len(resultados) > 1:
                print(f"⚠️  Múltiples registros encontrados ({len(resultados)}), mostrando selector...")
                
                # 🔥 IMPORTANTE: Necesitas importar/definir seleccionar_fila_excel o usar una versión simplificada
                # Por ahora, tomamos el primero
                registro_dict = resultados.iloc[0].to_dict()
                fila_excel = int(resultados.iloc[0]['FilaExcel'])
                print(f"⚠️ Usando primer registro - Fila Excel: {fila_excel}")
            else:
                # Solo un registro
                registro_dict = resultados.iloc[0].to_dict()
                fila_excel = int(resultados.iloc[0]['FilaExcel'])
                print(f"✅ Único registro encontrado - Fila Excel: {fila_excel}")
            
            # Buscar código del cliente
            indice_fila = resultados.index[0] if len(resultados) == 1 else resultados[resultados['FilaExcel'] == fila_excel].index[0]
            codigo_cliente_excel = self.buscar_codigo_cliente_en_excel(df_excel, indice_fila)
            
            # Obtener STD Pack
            std_pack = 72  # Valor por defecto
            if 'STD Pack' in df_excel.columns:
                try:
                    std_pack_raw = df_excel.iloc[indice_fila]['STD Pack']
                    if pd.notna(std_pack_raw):
                        std_pack = int(float(std_pack_raw))
                except:
                    pass
            
            print(f"\n{'='*50}")
            print(f"✅ ENCONTRADO EN EXCEL FIJO:")
            print(f"   • Ruta: {ruta_excel_completa}")
            print(f"   • SAP buscado: {sap_material_no}")
            print(f"   • FILA EXCEL: {fila_excel}")
            print(f"   • CÓDIGO CLIENTE: {codigo_cliente_excel}")
            print(f"   • STD Pack: {std_pack}")
            print(f"{'='*50}\n")
            
            return {
                'success': True,
                'fila_excel': fila_excel,
                'std_pack': std_pack,
                'codigo_cliente': codigo_cliente_excel,
                'archivo': ruta_excel_completa,
                'df_excel': df_excel
            }
            
        except Exception as e:
            print(f"❌ Error en buscar_en_excel_con_ruta_fija: {e}")
            import traceback
            traceback.print_exc()
            return {
                'success': False, 
                'mensaje': f"Error inesperado: {str(e)}"
            }



    def buscar_en_excel(self, ruta_base, sap_material_no):
        """
        Busca el código SAP en el Excel ubicado en la ruta remota
        que viene de la base de datos (FileLocation)
        """
        try:
            # Construir la ruta completa al archivo Excel
            # Normalizar la ruta base (eliminar barras invertidas duplicadas, etc.)
            ruta_base = str(ruta_base).replace('\\', '/').strip()
            
            # Asegurar que la ruta termine con '/'
            if not ruta_base.endswith('/'):
                ruta_base += '/'
            
            # Nombre exacto del archivo a buscar
            nombre_archivo = 'Etiqueta AUDI interna.xlsx'
            ruta_completa = ruta_base + nombre_archivo
            
            print(f"🔍 BUSCANDO ARCHIVO EXCEL EN RUTA REMOTA:")
            print(f"   • Ruta base: {ruta_base}")
            print(f"   • Archivo: {nombre_archivo}")
            print(f"   • Ruta completa: {ruta_completa}")
            
            # Verificar si el archivo existe
            if not os.path.exists(ruta_completa):
                print(f"❌ Archivo no encontrado en: {ruta_completa}")
                
                # Intentar con mayúsculas/minúsculas diferentes (Windows no distingue)
                try:
                    # Listar archivos en el directorio
                    directorio = os.path.dirname(ruta_completa)
                    if os.path.exists(directorio):
                        archivos = os.listdir(directorio)
                        print(f"📋 Archivos en el directorio:")
                        for arch in archivos:
                            if 'etiqueta' in arch.lower() and 'audi' in arch.lower() and 'interna' in arch.lower():
                                if arch.endswith('.xlsx'):
                                    ruta_completa = os.path.join(directorio, arch)
                                    print(f"✅ Encontrado archivo alternativo: {arch}")
                                    break
                except Exception as e:
                    print(f"⚠️ Error listando directorio: {e}")
                
                # Si aún no existe, intentar con .xls como fallback
                if not os.path.exists(ruta_completa):
                    ruta_completa = ruta_base + 'Etiqueta AUDI interna.xls'
                    if os.path.exists(ruta_completa):
                        print(f"✅ Usando archivo .xls como fallback: {ruta_completa}")
                    else:
                        print(f"❌ Tampoco se encontró {ruta_completa}")
                        return {
                            'success': False, 
                            'mensaje': f"Archivo Excel no encontrado en ruta remota:\n{ruta_completa}"
                        }
            
            print(f"✅ Archivo Excel encontrado: {ruta_completa}")
            
            # CARGAR EL ARCHIVO EXCEL DESDE LA RUTA REMOTA
            try:
                # Intentar cargar con pandas
                df_excel = pd.read_excel(ruta_completa)
                print(f"📊 Excel cargado exitosamente desde ruta remota")
                print(f"📊 Total de filas: {len(df_excel)}")
                print(f"📊 Columnas disponibles: {list(df_excel.columns)}")
                
                # === NUEVO: Extraer imágenes si es un archivo .xlsx ===
                imagenes_extraidas = []
                if ruta_completa.lower().endswith('.xlsx'):
                    try:
                        with zipfile.ZipFile(ruta_completa, 'r') as archivo_zip:
                            archivos_media = [f for f in archivo_zip.namelist() if f.startswith("xl/media/")]
                            archivos_media.sort()
                            
                            print(f"🖼️  Encontradas {len(archivos_media)} imágenes en el Excel")
                            
                            for nombre_imagen in archivos_media:
                                try:
                                    datos_imagen = archivo_zip.read(nombre_imagen)
                                    imagen = Image.open(io.BytesIO(datos_imagen))
                                    imagenes_extraidas.append(imagen)
                                except Exception as e:
                                    print(f"⚠️ Error extrayendo imagen {nombre_imagen}: {e}")
                                    imagenes_extraidas.append(None)
                            
                            # Guardar las imágenes en el DataFrame como atributo
                            df_excel.imagenes = imagenes_extraidas
                            print(f"✅ {len(imagenes_extraidas)} imágenes extraídas y guardadas")
                            
                    except Exception as e:
                        print(f"⚠️ Error extrayendo imágenes del Excel: {e}")
                        df_excel.imagenes = []
                else:
                    df_excel.imagenes = []
                    print("⚠️ El archivo no es .xlsx, no se pueden extraer imágenes")
            
            except Exception as e:
                print(f"❌ Error cargando Excel: {e}")
                return {
                    'success': False,
                    'mensaje': f"Error al cargar el archivo Excel: {str(e)}"
                }
            
            # ===== LÓGICA DE BÚSQUEDA (EXACTAMENTE IGUAL QUE ANTES) =====
            print(f"\n🔍 INICIO BÚSQUEDA EN EXCEL REMOTO: '{sap_material_no}'")
            
            # Hacer una copia para no modificar el original
            df_busqueda = df_excel.copy()
            
            # Convertir todo a texto y limpiar
            for col in df_busqueda.columns:
                df_busqueda[col] = df_busqueda[col].astype(str).str.strip()
            
            # BUSCAR EN COLUMNA 'NUMERO SAP'
            columna_busqueda = None
            if 'NUMERO SAP' in df_busqueda.columns:
                columna_busqueda = 'NUMERO SAP'
                print(f"  ✅ Columna encontrada: 'NUMERO SAP'")
            else:
                # Buscar columnas alternativas
                columnas_con_sap = [col for col in df_busqueda.columns if 'SAP' in col.upper()]
                if columnas_con_sap:
                    columna_busqueda = columnas_con_sap[0]
                    print(f"  ✅ Usando columna alternativa: '{columna_busqueda}'")
                else:
                    columna_busqueda = df_busqueda.columns[0]
                    print(f"  ⚠️  Usando primera columna: '{columna_busqueda}'")
            
            # 1. Búsqueda exacta
            mask_exacta = df_busqueda[columna_busqueda] == sap_material_no
            resultados_exactos = df_busqueda[mask_exacta]
            
            if not resultados_exactos.empty:
                print(f"  ✅ ENCONTRADO EXACTO: {len(resultados_exactos)} registro(s)")
                resultados = resultados_exactos.copy()
                resultados['FilaExcel'] = resultados.index + 1
            else:
                print(f"  ⚠️  No encontrado exactamente. Buscando variaciones...")
                
                # 2. Búsqueda por parte media (para códigos con guiones)
                if '-' in sap_material_no:
                    partes = sap_material_no.split('-')
                    if len(partes) >= 2:
                        parte_media = partes[1]
                        print(f"  🔍 Buscando parte media: '{parte_media}'")
                        
                        mask_media = df_busqueda[columna_busqueda].str.contains(parte_media, na=False)
                        resultados_media = df_busqueda[mask_media]
                        
                        if not resultados_media.empty:
                            print(f"  ✅ ENCONTRADO POR PARTE MEDIA: {len(resultados_media)} registro(s)")
                            resultados = resultados_media.copy()
                            resultados['FilaExcel'] = resultados.index + 2
                        else:
                            resultados = None
                    else:
                        resultados = None
                else:
                    resultados = None
                
                # 3. Si aún no hay resultados, buscar en TODAS las columnas
                if resultados is None or resultados.empty:
                    print(f"  🔍 Último intento: buscando en TODAS las columnas...")
                    
                    for col in df_busqueda.columns:
                        if col != columna_busqueda:
                            try:
                                mask = df_busqueda[col].str.contains(sap_material_no.replace('-', ''), na=False)
                                resultados_col = df_busqueda[mask]
                                
                                if not resultados_col.empty:
                                    print(f"  ⚠️  Encontrado en columna alternativa: '{col}'")
                                    resultados = resultados_col.copy()
                                    resultados['FilaExcel'] = resultados.index + 2
                                    break
                            except:
                                continue
            
            # Verificar si encontramos algo
            if resultados is None or resultados.empty:
                print(f"\n❌ NO SE ENCONTRÓ EL CÓDIGO '{sap_material_no}' en el Excel remoto")
                
                return {
                    'success': False, 
                    'mensaje': f"CÓDIGO SAP '{sap_material_no}' NO ENCONTRADO EN EL EXCEL REMOTO"
                }
            
            # ===== PROCESAR RESULTADOS =====
            print(f"\n✅ ¡ÉXITO! Encontrados {len(resultados)} registro(s) en Excel remoto")
            
            # Si hay múltiples registros, mostrar selector
            if len(resultados) > 1:
                print(f"⚠️  Múltiples registros encontrados ({len(resultados)}), mostrando selector...")
                
                registro_seleccionado, fila_excel = seleccionar_fila_excel(
                    resultados, 
                    sap_material_no,
                    f"Seleccionar registro Excel para SAP: {sap_material_no}"
                )
                
                if registro_seleccionado is None:
                    return {'success': False, 'mensaje': "Usuario canceló la selección"}
                
                registro_dict = registro_seleccionado.to_dict()
            else:
                # Solo un registro
                registro_dict = resultados.iloc[0].to_dict()
                fila_excel = int(resultados.iloc[0]['FilaExcel'])
                print(f"✅ Único registro encontrado - Fila Excel: {fila_excel}")
            
            # Buscar código del cliente
            indice_fila = resultados.index[0] if len(resultados) == 1 else resultados[resultados['FilaExcel'] == fila_excel].index[0]
            codigo_cliente_excel = self.buscar_codigo_cliente_en_excel(df_excel, indice_fila)
            
            # Obtener STD Pack
            std_pack = 72  # Valor por defecto
            if 'STD Pack' in df_excel.columns:
                try:
                    std_pack_raw = df_excel.iloc[indice_fila]['STD Pack']
                    if pd.notna(std_pack_raw):
                        std_pack = int(float(std_pack_raw))
                except:
                    pass
            
            print(f"\n{'='*50}")
            print(f"✅ ENCONTRADO EN EXCEL REMOTO:")
            print(f"   • Ruta: {ruta_completa}")
            print(f"   • SAP buscado: {sap_material_no}")
            print(f"   • FILA EXCEL: {fila_excel}")
            print(f"   • CÓDIGO CLIENTE: {codigo_cliente_excel}")
            print(f"   • STD Pack: {std_pack}")
            print(f"{'='*50}\n")
            
            return {
                'success': True,
                'fila_excel': fila_excel,
                'std_pack': std_pack,
                'codigo_cliente': codigo_cliente_excel,
                'archivo': ruta_completa,
                'df_excel': df_excel  # Devolver el DataFrame con las imágenes
            }
            
        except Exception as e:
            print(f"❌ Error en buscar_en_excel: {e}")
            import traceback
            traceback.print_exc()
            error_msg = str(e)
            return {'success': False, 'mensaje': error_msg}


    def mostrar_orden_no_disponible(self, sap_material_no):
        """
        Muestra un mensaje indicando que la orden no está disponible para esta zona
        y REACTIVA la ventana MOUSE
        """
        try:
            ventana = tk.Toplevel(self.root_mouse)
            ventana.title("⚠️ ORDEN NO DISPONIBLE")
            ventana.geometry("1920x1080+0+0")
            ventana.configure(bg='#ffebee')
            ventana.attributes("-topmost", True)
            ventana.resizable(False, False)
            
            # Hacerla modal
            ventana.grab_set()
            ventana.focus_force()
            
            # Marco principal
            main_frame = tk.Frame(ventana, bg='#ffebee', padx=30, pady=30)
            main_frame.pack(fill="both", expand=True)
            
            # Icono de advertencia grande
            icono = tk.Label(main_frame, text="🚫", font=("Arial", 64, "bold"), 
                            bg='#ffebee', fg='#f44336')
            icono.pack(pady=(0, 15))
            
            # Título
            titulo = tk.Label(main_frame, 
                            text="¡ESTA ORDEN DE PRODUCCIÓN NO DISPONIBLE PARA LA ZONA DE TRABAJO ACTUAL!",
                            font=("Segoe UI", 24, "bold"),
                            bg='#ffebee', fg='#d32f2f')
            titulo.pack(pady=(0, 20))
            
            # Frame para la información
            info_frame = tk.Frame(main_frame, bg='white', padx=20, pady=20, 
                                bd=2, relief="ridge")
            info_frame.pack(fill="x", pady=(0, 25))
            
            # Código SAP
            tk.Label(info_frame, 
                    text=f"CÓDIGO SAP: {sap_material_no}",
                    font=("Consolas", 18, "bold"),
                    bg='white', fg='#f44336').pack(pady=(0, 15))
            
            # Mensaje principal
            #mensaje = tk.Label(info_frame,
            #                text="⚠️ ESTA ORDEN DE PRODUCCIÓN NO ESTÁ DISPONIBLE\nPARA LA ZONA DE TRABAJO ACTUAL ⚠️",
            #                font=("Segoe UI", 16, "bold"),
            #                bg='white', fg='#333333',
            #                justify="center")
            #mensaje.pack(pady=(0, 15))
            
            # Posibles causas
            causas_frame = tk.Frame(info_frame, bg='white')
            causas_frame.pack(fill="x", pady=(0, 15))
            
            tk.Label(causas_frame, text="Posible causa:",
                    font=("Segoe UI", 14, "bold"),
                    bg='white', fg='#555555').pack(anchor='w')
            
            causas = [
                "• La Orden de Produccion no se trabaja en esta zona de trabajo",

            ]
            
            for causa in causas:
                tk.Label(causas_frame, text=causa,
                        font=("Segoe UI", 12),
                        bg='white', fg='#666666',
                        anchor='w').pack(anchor='w', pady=2)
            
            # Instrucciones
            instrucciones = tk.Label(main_frame,
                                    text="Por favor, escribe una orden válida para esta zona de trabajo\n"
                                        "o contacta al supervisor si crees que esto es un error.",
                                    font=("Segoe UI", 12),
                                    bg='#ffebee', fg='#333333',
                                    justify="center")
            instrucciones.pack(pady=(0, 25))
            
            # 🔥 FUNCIÓN MEJORADA PARA CERRAR Y REACTIVAR TODO
            def cerrar_y_reactivar():
                ventana.destroy()
                
                # ✅ REACTIVAR COMPLETAMENTE LA VENTANA MOUSE
                self.reactivar_mouse_completo()
            
            # Botón de cerrar
            btn_aceptar = tk.Button(main_frame,
                                text="ENTENDIDO",
                                command=cerrar_y_reactivar,
                                font=("Segoe UI", 16, "bold"),
                                bg="#f44336",
                                fg="white",
                                padx=40,
                                pady=10,
                                relief="flat",
                                cursor="hand2")
            btn_aceptar.pack()
            btn_aceptar.focus()
            
            # Atajo de teclado
            ventana.bind("<Return>", lambda e: cerrar_y_reactivar())
            ventana.bind("<Escape>", lambda e: cerrar_y_reactivar())
            
            # 🔊 Sonido de error
            try:
                import winsound
                winsound.MessageBeep(winsound.MB_ICONHAND)
            except:
                pass
            
            print(f"⚠️ Mostrando mensaje: Orden {sap_material_no} no disponible")
            
        except Exception as e:
            print(f"❌ Error mostrando mensaje: {e}")
            # Si hay error, igual intentar reactivar
            self.reactivar_mouse_completo()


    def reactivar_mouse_completo(self):
        """
        Reactiva completamente la ventana MOUSE después de un error
        """
        try:
            print("🔄 REACTIVANDO VENTANA MOUSE COMPLETAMENTE...")
            
            # ✅ 1. RESTAURAR ESTADO DE LA VENTANA
            self.root_mouse.deiconify()
            self.root_mouse.lift()
            self.root_mouse.focus_force()
            
            # ✅ 2. HABILITAR ENTRADA
            self.entrada_mouse.config(state="normal")
            self.entrada_mouse.delete(0, tk.END)
            
            # ✅ 3. FORZAR EL FOCO
            self.entrada_mouse.focus_set()
            self.entrada_mouse.focus_force()
            self.entrada_mouse.icursor(tk.END)
            
            # ✅ 4. REINICIAR PARPADEO
            self.iniciar_parpadeo_mouse()
            
            # ✅ 5. MOSTRAR VENTANA PEQUEÑA
            self.mostrar_ventana_pequena()
            
            # ✅ 6. RESETEAR ETIQUETA PRINCIPAL
            self.resetear_etiqueta_principal()
            
            # ✅ 7. REINICIAR VARIABLES DE ESTADO
            self.etiqueta_cargada = False
            self.etiqueta_actual = None
            
            # ✅ 8. BORRAR CACHE DE ERRORES
            self._ultimo_error = None
            
            # ✅ 9. ASEGURAR QUE EL TECLADO ESTÉ BLOQUEADO CORRECTAMENTE
            bloqueador.desactivar_bloqueo_teclado()
            bloqueador.activar_bloqueo_teclado_especial()
            bloqueador.desactivar_bloqueo_mouse()
            
            print("✅ VENTANA MOUSE REACTIVADA - Lista para nuevo escaneo")
            
        except Exception as e:
            print(f"❌ Error reactivando mouse: {e}")
            import traceback
            traceback.print_exc()


    def buscar_codigo_cliente_en_excel(self, df, indice_fila):
        """Busca el código del cliente en la misma fila del Excel"""
        try:
            # Posibles nombres de columna para código de cliente
            columnas_cliente = [
                'No Part Cliente', 'NoPartCliente', 'CODIGO CLIENTE', 
                'Código Cliente', 'Codigo Cliente', 'CLIENTE', 'Cliente',
                'No.Part.Cliente', 'NUMERO PARTE CLIENTE', 'CódigoCliente',
                'CODIGO_CLIENTE', 'codigo_cliente', 'Part Number', 'PART NUMBER'
            ]
            
            # Buscar la columna que contenga estos nombres
            columna_encontrada = None
            for col in df.columns:
                col_upper = str(col).upper().strip()
                for posible in columnas_cliente:
                    if posible.upper() in col_upper:
                        columna_encontrada = col
                        print(f"🔍 Columna de cliente encontrada: '{col}'")
                        break
                if columna_encontrada:
                    break
            
            if columna_encontrada:
                valor = df.iloc[indice_fila][columna_encontrada]
                if pd.notna(valor) and str(valor).strip():
                    codigo_cliente = str(valor).strip()
                    print(f"✅ Código cliente obtenido: '{codigo_cliente}'")
                    return codigo_cliente
                else:
                    print(f"⚠️ Valor vacío en columna '{columna_encontrada}'")
                    return f"CLIENTE_{sap_material_no}"  # Fallback
            else:
                print(f"⚠️ No se encontró columna de cliente. Columnas disponibles: {list(df.columns)}")
                # Buscar cualquier columna que pueda contener un código
                for col in df.columns:
                    valor = df.iloc[indice_fila][col]
                    if pd.notna(valor) and str(valor).strip() and len(str(valor).strip()) > 3:
                        print(f"⚠️ Usando columna '{col}' como fallback con valor: {valor}")
                        return str(valor).strip()
                
                return f"CLIENTE_{sap_material_no}"  # Fallback final
                
        except Exception as e:
            print(f"❌ Error buscando código cliente: {e}")
            return f"CLIENTE_ERROR"


    def finalizar_proceso_aufnr(self, fila_excel, fila_znl, fila_sql, 
                            codigo_cliente_excel,    # <-- AHORA ESTE ES EL 4TO ARGUMENTO
                            sap_material_no,         # <-- ESTE PASA A SER EL 5TO
                            std_pack):
        """Finaliza el proceso: guarda datos y envía a NiceLabel"""
        
        # ✅ PASO 1: OCULTAR VENTANA PEQUEÑA INMEDIATAMENTE
        print("👁️ Ocultando ventana pequeña para dar paso a NiceLabel...")
        self.ocultar_ventana_pequena()
        
        # Guardar STD Pack
        try:
            with open(recurso_absoluto("meta_value.txt"), "w") as f:
                f.write(str(std_pack))
            print(f"💾 STD Pack guardado: {std_pack}")
        except Exception as e:
            print(f"⚠️ Error guardando STD Pack: {e}")
        
        # Establecer parte cargada en UI con el CÓDIGO CLIENTE
        self.establecer_parte_cargada()
        
        # Enviar a NiceLabel con la nueva secuencia
        letrero = self.mostrar_letrero_mouse("🖱️ ENVIANDO A NICELABEL...")
        
        ok = self.ejecutar_secuencia_nicelabel_con_bloqueo(
            fila_excel, 
            fila_znl, 
            fila_sql, 
            1  # cantidad_copias = 1 (solo un ENTER al final)
        )
        
        if letrero:
            letrero.cerrar_letrero()
        
        if ok:
            print("✅ Envío a NiceLabel exitoso")
            
            # Configurar aplicación principal con el CÓDIGO CLIENTE como parte_fija
            if hasattr(self, 'app_bloqueo') and self.app_bloqueo:
                # ✅ CAMBIO CLAVE: Usar codigo_cliente_excel en lugar de sap_material_no
                self.app_bloqueo.establecer_parte_fija_desde_mouse(codigo_cliente_excel)
                self.app_bloqueo.meta = std_pack
                
                # Actualizar contador en ventana blanca
                if hasattr(self.app_bloqueo, 'control_visibilidad'):
                    if hasattr(self.app_bloqueo.control_visibilidad, 'ventana_blanca'):
                        self.app_bloqueo.control_visibilidad.ventana_blanca.actualizar_contador(
                            std_pack, 0)
            
            # Cambiar estado
            with open(recurso_absoluto("estado_bloqueo.txt"), "w") as f:
                f.write("IMPRESION_ACTIVA")
            
            # Enfocar ventana de bloqueo
            self.enfocar_ventana_bloqueo()
            
            # Iniciar parpadeo en escáner
            if self.app_bloqueo:
                self.app_bloqueo.iniciar_parpadeo_escanero()
            
            print("✅ Proceso completado - Ventana pequeña permanece oculta")
            bloqueador.desactivar_bloqueo_mouse()
            
        else:
            # ❌ Error: volver a mostrar ventana pequeña para reintentar
            print("❌ Error en envío a NiceLabel - Mostrando ventana pequeña")
            self.mostrar_ventana_pequena()
            self.rehabilitar_entrada()
            self.mostrar_error_envio_nicelabel()

    def ejecutar_secuencia_nicelabel_con_bloqueo(self, fila_excel, fila_znl, fila_sql, cantidad_copias):
        """Ejecuta la secuencia completa en NiceLabel con bloqueo separado"""
        print(f"\n🎬 INICIANDO SECUENCIA NICELABEL CON BLOQUEO SEPARADO:")
        print(f"  • Fila Excel: {fila_excel}")
        print(f"  • Fila ZNL: {fila_znl}")
        print(f"  • Fila SQL: {fila_sql}")
        print(f"  • Copias (ENTERs): {cantidad_copias}")
        
        import pyautogui
        import pyperclip
        import time
        
        # Función para escribir fila con bloqueo controlado del mouse
        def escribir_fila_con_bloqueo(valor_fila):
            print(f"  📝 Escribiendo fila: {valor_fila}")
            bloqueador.activar_bloqueo_teclado()
            # Bloqueamos SOLO el mouse durante la escritura
            bloqueador.activar_bloqueo_mouse()
            self.ocultar_ventana_pequena()
            try:
                pyautogui.moveTo(COORD_X, COORD_Y)
                # DESBLOQUEAR mouse para permitir el doble clic
                bloqueador.desactivar_bloqueo_mouse()
                pyautogui.click(clicks=2)  # Doble clic para seleccionar todo
                # VOLVER A BLOQUEAR mouse después del clic
                bloqueador.activar_bloqueo_mouse()
                
                pyautogui.hotkey("ctrl", "a")
                time.sleep(0.1)
                pyautogui.press("delete")
                time.sleep(0.1)
                pyperclip.copy(str(valor_fila))
                pyautogui.hotkey("ctrl", "v")
                time.sleep(0.1)
                pyautogui.press("enter")
                time.sleep(TIEMPO_BLOQUEO_ESCRITURA)
            finally:
                # DESACTIVAR solo el bloqueo del mouse después de escritura
                time.sleep(0.5)
            self.mostrar_ventana_pequena()
            bloqueador.desactivar_bloqueo_mouse()

        # Función para presionar TABs con bloqueo de mouse
        def presionar_tabs_con_bloqueo(num_tabs, flecha_derecha=False):
            # BLOQUEAR solo mouse para TABs
            bloqueador.activar_bloqueo_teclado()
            bloqueador.activar_bloqueo_mouse()
            print(f"  ↪️  {num_tabs} TAB + {'Flecha derecha' if flecha_derecha else ''}")

            try:
                pyautogui.press("tab", presses=num_tabs, interval=0.2)
                time.sleep(0.3)
                
                if flecha_derecha:
                    pyautogui.press("right")
                    time.sleep(TIEMPO_BLOQUEO_TAB)
                else:
                    time.sleep(0.5)
            finally:
                # DESBLOQUEAR mouse después de TABs
                time.sleep(0.5)
        
        # Función para presionar ENTERs con bloqueo de mouse
        def presionar_enter_con_bloqueo(cantidad):
            # BLOQUEAR solo mouse para ENTERs
            bloqueador.activar_bloqueo_teclado()
            bloqueador.activar_bloqueo_mouse()
            print(f"  ⏎  ENTER(s) para copias: {cantidad}")
            
            try:
                for i in range(cantidad):
                    print(f"    ENTER {i+1}/{cantidad}")
                    pyautogui.press("enter")
                    time.sleep(TIEMPO_BLOQUEO_ENTER)
            finally:
                # DESBLOQUEAR mouse después de ENTERs
                time.sleep(0.5)
        
        # ✅ Verificar que NiceLabel esté enfocado
        if not self.enfocar_nicelabel():
            print("❌ No se pudo enfocar NiceLabel")
            return False
        
        # PASO 1: Fila Excel
        print(f"\n1️⃣  PASO 1 - Fila Excel (teclado bloqueado, mouse controlado):")
        escribir_fila_con_bloqueo(fila_excel)
        
        # 9 TAB + Flecha derecha (como en el original)
        presionar_tabs_con_bloqueo(9, flecha_derecha=True)
        
        # PASO 2: Fila ZNL
        print(f"\n2️⃣  PASO 2 - Fila ZNL (teclado bloqueado, mouse controlado):")
        escribir_fila_con_bloqueo(fila_znl)
        
        # 9 TAB + Flecha derecha
        presionar_tabs_con_bloqueo(9, flecha_derecha=True)
        
        # PASO 3: Fila SQL
        print(f"\n3️⃣  PASO 3 - Fila SQL (AUFNR) (teclado bloqueado, mouse controlado):")
        escribir_fila_con_bloqueo(fila_sql)
        
        # 2 TAB (sin flecha derecha)
        presionar_tabs_con_bloqueo(1, flecha_derecha=False)
        
        pyautogui.write("a")
        pyautogui.press("enter")
        
        # PASO 4: ENTERs para copias (usando cantidad_copias = 1 por ahora)
        
        print(f"\n✅ Secuencia con bloqueo separado completada")
        return True

    def rehabilitar_entrada(self):
        """Rehabilita la entrada de mouse después de un error"""
        try:
            self.entrada_mouse.config(state="normal")
            self.entrada_mouse.delete(0, tk.END)
            self.entrada_mouse.focus()
            self.iniciar_parpadeo_mouse()
        except:
            pass

    # ================= MÉTODOS PARA MOSTRAR ERRORES =================

    def mostrar_error_conexion(self, letrero):
        if letrero:
            letrero.cerrar_letrero()
        messagebox.showerror("Error de Conexión", 
                            "No se pudo conectar al servidor SQL.\nVerifique su conexión de red.")
        self.rehabilitar_entrada()

    def mostrar_aufnr_no_encontrado(self, aufnr, letrero):
        if letrero:
            letrero.cerrar_letrero()
        messagebox.showerror("AUFNR No Encontrado", 
                            f"No se encontró el AUFNR '{aufnr}' en la base de datos.")
        self.rehabilitar_entrada()

    def mostrar_sin_ubicaciones(self, sap_material_no, letrero):
        if letrero:
            letrero.cerrar_letrero()
        messagebox.showerror("Sin Ubicaciones", 
                            f"No se encontraron ubicaciones para el material:\n{sap_material_no}")
        self.rehabilitar_entrada()

    def mostrar_sin_rutas(self, letrero):
        if letrero:
            letrero.cerrar_letrero()
        messagebox.showerror("Sin Rutas Válidas", 
                            "Las ubicaciones encontradas no tienen rutas válidas.")
        self.rehabilitar_entrada()

    def mostrar_error_excel(self, mensaje, letrero):
        if letrero:
            letrero.cerrar_letrero()
        messagebox.showerror("Error en Excel", mensaje)
        self.rehabilitar_entrada()

    def mostrar_cancelado_por_usuario(self, letrero):
        if letrero:
            letrero.cerrar_letrero()
        messagebox.showinfo("Operación Cancelada", "Selección de ubicación cancelada.")
        self.rehabilitar_entrada()

    def mostrar_timeout_error(self, letrero):
        if letrero:
            letrero.cerrar_letrero()
        messagebox.showerror("Timeout", "La operación ha excedido el tiempo de espera.")
        self.rehabilitar_entrada()

    def mostrar_error_general(self, error, letrero):
        if letrero:
            letrero.cerrar_letrero()
        messagebox.showerror("Error", f"Ocurrió un error inesperado:\n{error}")
        self.rehabilitar_entrada()

    def mostrar_error_envio_nicelabel(self):
        messagebox.showerror("Error", "No se pudo enviar a NiceLabel.\nVerifique que NiceLabel esté abierto.")


    def mostrar_alerta_parte_no_encontrada(self, codigo):
        """Muestra alerta cuando no se encuentra el código de parte en la base de datos"""
        ventana_alerta = tk.Toplevel(self.root_mouse)
        ventana_alerta.title("❌ CÓDIGO NO ENCONTRADO")
        ventana_alerta.geometry("600x400+500+300")
        ventana_alerta.configure(bg='#fff3cd')
        ventana_alerta.attributes("-topmost", True)
        ventana_alerta.resizable(False, False)
        
        ventana_alerta.grab_set()
        ventana_alerta.focus_force()
        
        frame_principal = tk.Frame(ventana_alerta, bg='#fff3cd', padx=25, pady=25)
        frame_principal.pack(fill="both", expand=True)
        
        icono_label = tk.Label(frame_principal, text="⚠️", font=("Arial", 32), 
                              bg='#fff3cd', fg='#856404')
        icono_label.pack(pady=(0, 15))
        
        titulo_label = tk.Label(frame_principal, text="CÓDIGO NO ENCONTRADO", 
                              font=("Segoe UI", 18, "bold"), 
                              bg='#fff3cd', fg='#856404')
        titulo_label.pack(pady=(0, 20))
        
        mensaje_label = tk.Label(frame_principal, 
                               text=f"No se encontró el código en la base de datos:\n\n"
                                    f"📋 CÓDIGO ESCANEADO: {codigo}\n\n"
                                    f"🔍 El código no existe en la base de datos 'Etiqueta AUDI interna.xls'\n\n"
                                    f"📝 Verifique que el código sea correcto o contacte al administrador.",
                               font=("Segoe UI", 12), 
                               bg='#fff3cd', fg='#333333',
                               justify="left", wraplength=500)
        mensaje_label.pack(pady=(0, 25))
        
        def cerrar_alerta():
            ventana_alerta.destroy()
            self.entrada_mouse.delete(0, tk.END)
            self.entrada_mouse.focus()
        
        btn_ok = tk.Button(frame_principal, text="ENTENDIDO", 
                         command=cerrar_alerta,
                         font=("Segoe UI", 12, "bold"),
                         bg="#856404", fg="white",
                         padx=30, pady=10,
                         relief="flat")
        btn_ok.pack(pady=10)
        btn_ok.focus()
        
        ventana_alerta.bind("<Return>", lambda e: cerrar_alerta())
        ventana_alerta.lift()
        ventana_alerta.attributes('-topmost', True)
        
        try:
            import winsound
            winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
        except:
            pass

    def limpiar_codigo(self, texto):
        texto = texto.upper()
        
        patron_codigo = r'(8M[ABCMS]\d{6}[A-Z0-9]{3})'
        match = re.search(patron_codigo, texto)
        
        if match:
            codigo_correcto = match.group(1)
            print(f"✅ Código limpio exacto: {codigo_correcto}")
            return codigo_correcto
        
        texto_sin_espacios = texto.replace(" ", "")
        match_sin_espacios = re.search(patron_codigo, texto_sin_espacios)
        if match_sin_espacios:
            codigo_correcto = match_sin_espacios.group(1)
            print(f"✅ Código limpio exacto (sin espacios): {codigo_correcto}")
            return codigo_correcto
        
        patron_flexible = r'(8M[ABCMS]\d{6}[A-Z0-9]{2,4})'
        match_flexible = re.search(patron_flexible, texto_sin_espacios)
        if match_flexible:
            codigo_flexible = match_flexible.group(1)
            if len(codigo_flexible) > 12:
                codigo_flexible = codigo_flexible[:12]
            print(f"✅ Código limpio flexible: {codigo_flexible}")
            return codigo_flexible
        
        fallback = re.findall(r'8M[A-Z0-9]{9,}', texto_sin_espacios)
        if fallback:
            codigo_fallback = fallback[0][:12]
            print(f"✅ Código limpio fallback: {codigo_fallback}")
            return codigo_fallback
        
        return texto_sin_espacios

    def formatear_codigo(self, codigo):
        if ' ' in codigo:
            return codigo
            
        pattern = re.match(r'(8M[ABCMS])(\d{3})(\d{3})([A-Z0-9]{2,5})', codigo)
        if pattern:
            partes = list(filter(None, pattern.groups()))
            if len(partes) == 4:
                return f"{partes[0]} {partes[1]} {partes[2]} {partes[3]}"
            elif len(partes) == 3:
                return f"{partes[0]} {partes[1]} {partes[2]}"
            else:
                return ' '.join(partes)
        return codigo

    def buscar_mejor_codigo(self, codigo_formateado):
        try:
            codigo_busqueda = self.normalizar_codigo_para_busqueda(codigo_formateado)
            print(f"🔍 Buscando en Excel: '{codigo_busqueda}'")
            
            # Buscar en el DataFrame (archivo Excel)
            if not hasattr(self, 'df') or self.df.empty:
                print("❌ DataFrame no cargado")
                return None
            
            # Buscar en la columna de códigos
            if not hasattr(self, 'columna_codigos'):
                print("❌ Columna de códigos no identificada")
                return None
            
            # Buscar coincidencia exacta
            coincidencias = []
            for i, codigo_lista in enumerate(self.lista_codigos):
                if codigo_busqueda == codigo_lista:
                    print(f"✅ Coincidencia EXACTA encontrada en posición {i}: '{codigo_lista}'")
                    return self.procesar_coincidencia(i)
                elif codigo_busqueda in codigo_lista:
                    coincidencias.append((i, codigo_lista))
            
            # Si no hay coincidencia exacta, usar la primera parcial
            if coincidencias:
                print(f"✅ Coincidencia PARCIAL encontrada en posición {coincidencias[0][0]}: '{coincidencias[0][1]}'")
                return self.procesar_coincidencia(coincidencias[0][0])
            
            # Si no hay nada, usar fuzzy matching
            if self.lista_codigos:
                from fuzzywuzzy import process
                resultado = process.extractOne(codigo_busqueda, self.lista_codigos)
                if resultado and resultado[1] > 80:  # Umbral del 80%
                    mejor_match, score = resultado
                    print(f"🎯 Mejor match fuzzy: '{mejor_match}' (Score: {score})")
                    
                    for i, codigo_lista in enumerate(self.lista_codigos):
                        if codigo_lista == mejor_match:
                            print(f"✅ Coincidencia FUZZY aceptada en posición {i} (fila {i+1})")
                            return self.procesar_coincidencia(i)
            
            print(f"❌ Código no encontrado en Excel: {codigo_busqueda}")
            
            # Mostrar los códigos disponibles para diagnóstico
            print(f"📋 Códigos disponibles en Excel ({len(self.lista_codigos)}):")
            for i, cod in enumerate(self.lista_codigos[:10]):  # Mostrar primeros 10
                print(f"   {i+1}. {cod}")
            
            return None
                
        except Exception as e:
            print(f"❌ Error buscando en Excel: {e}")
            import traceback
            traceback.print_exc()
            return None

    def normalizar_codigo_para_busqueda(self, codigo):
        codigo_limpio = re.sub(r'\s+', '', str(codigo).upper())
        return codigo_limpio

    def procesar_coincidencia(self, index):
            try:
                if index < 0 or index >= len(self.df):
                    print(f"❌ Índice inválido: {index}")
                    return None
                    
                print(f"📊 Procesando fila {index+1} del DataFrame")
                print(f"📋 DataFrame tiene {len(self.df)} filas")
                
                # ===== 1. PROCESAR STD PACK (YA EXISTE) =====
                std_pack = None
                try:
                    std_pack_raw = self.df.iloc[index]['STD Pack']
                    if pd.isna(std_pack_raw):
                        std_pack = None
                        print(f"⚠️ STD Pack está vacío en fila {index+1}")
                    else:
                        try:
                            std_pack = int(std_pack_raw)
                            print(f"📦 STD Pack encontrado: {std_pack}")
                        except Exception as e:
                            std_pack = std_pack_raw
                            print(f"📦 STD Pack (no numérico): {std_pack}")
                except Exception as e:
                    print(f"⚠️ Error obteniendo STD Pack: {e}")
                    std_pack = None

                try:
                    if std_pack is not None:
                        meta_path = recurso_absoluto("meta_value.txt")
                        with open(meta_path, "w", encoding="utf-8") as f:
                            f.write(str(std_pack))
                        print(f"💾 STD Pack guardado: {std_pack}")
                    else:
                        if os.path.exists("meta_value.txt"):
                            os.remove("meta_value.txt")
                            print("📦 STD Pack removido (no disponible)")
                except Exception as e:
                    print(f"⚠️ Error guardando meta value: {e}")

                # ===== 2. NUEVO: MOSTRAR IMAGEN =====
                try:
                    # Obtener la ruta del archivo Excel actual
                    ruta_excel = recurso_absoluto('Etiqueta AUDI interna.xls')
                    
                    # Verificar si existe (si no, buscar otras extensiones)
                    if not os.path.exists(ruta_excel):
                        # Buscar otras posibles extensiones
                        for ext in ['.xlsx', '.xlsm', '.xlsb']:
                            ruta_temp = recurso_absoluto(f'Etiqueta AUDI interna{ext}')
                            if os.path.exists(ruta_temp):
                                ruta_excel = ruta_temp
                                break
                    
                    if os.path.exists(ruta_excel):
                        # Mostrar imagen (index es la posición 0-based, pero las imágenes 
                        # en el ZIP están en orden 0-based también)
                        self.mostrar_imagen_desde_excel(index, ruta_excel)
                    else:
                        print(f"⚠️ No se encontró el archivo Excel para buscar imagen")
                        
                except Exception as e:
                    print(f"⚠️ Error al intentar mostrar imagen: {e}")

                return index + 1
                
            except Exception as e:
                print(f"❌ Error procesando coincidencia: {e}")
                return None


    def extraer_parte_principal(self, codigo):
        patron = r'(8M[ABCMS]\d{6})'
        match = re.match(patron, codigo)
        if match:
            return match.group(1)
        
        if len(codigo) >= 9:
            return codigo[:9]
        
        return codigo

    def verificar_posiciones(self, codigo_buscado):
        codigo_busqueda = self.normalizar_codigo_para_busqueda(codigo_buscado)
        parte_principal = self.extraer_parte_principal(codigo_busqueda)
        
        print(f"🔍 VERIFICACIÓN DE POSICIONES:")
        print(f"   Código buscado: '{codigo_buscado}'")
        print(f"   Código normalizado: '{codigo_busqueda}'")
        print(f"   Parte principal: '{parte_principal}'")
        
        coincidencias = []
        for i, codigo_lista in enumerate(self.lista_codigos):
            parte_lista = self.extraer_parte_principal(codigo_lista)
            if parte_principal == parte_lista:
                coincidencias.append((i, codigo_lista))
        
        print(f"   Coincidencias encontradas: {len(coincidencias)}")
        for pos, codigo in coincidencias:
            print(f"     Posición {pos}: '{codigo}' (fila {pos+1})")
        
        return coincidencias

    def buscar_por_parte_fija(self, parte_fija):
        try:
            if not parte_fija or not self.lista_codigos:
                print("❌ No hay parte fija o lista de códigos vacía")
                return None
                
            parte_fija_normalizada = self.normalizar_codigo_para_busqueda(parte_fija)
            print(f"🔍 Buscando por parte fija: '{parte_fija}' -> '{parte_fija_normalizada}'")
            
            for i, codigo_lista in enumerate(self.lista_codigos):
                if parte_fija_normalizada in codigo_lista:
                    print(f"✅ Coincidencia encontrada en posición {i}: '{codigo_lista}'")
                    return self.procesar_coincidencia(i)
            
            resultado = process.extractOne(parte_fija_normalizada, self.lista_codigos)
            if resultado and resultado[1] > 90:
                mejor_match, score = resultado
                print(f"🎯 Mejor match fuzzy: '{mejor_match}' (Score: {score})")
                
                for i, codigo_lista in enumerate(self.lista_codigos):
                    if codigo_lista == mejor_match:
                        print(f"✅ Coincidencia FUZZY aceptada en posición {i} (fila {i+1})")
                        return self.procesar_coincidencia(i)
            
            print(f"❌ No se encontró coincidencia para parte fija: {parte_fija}")
            return None
            
        except Exception as e:
            print(f"❌ Error en buscar_por_parte_fija: {e}")
            return None

    def procesar_parte_fija_cargada(self, parte_fija):
        print(f"🔄 PROCESANDO PARTE FIJA CARGADA: {parte_fija}")
        
        letrero_instance = self.mostrar_letrero_mouse("🔍 BUSCANDO PARTE FIJA EN BASE DE DATOS...")
        
        self.ocultar_ventana_pequena()
        
        self.detener_parpadeo_mouse()
        
        numero = self.buscar_por_parte_fija(parte_fija)
        
        if letrero_instance:
            letrero_instance.cerrar_letrero()
        
        if numero is not None:
            print(f"🎯 Número encontrado para parte fija: Fila {numero}")
            
            self.actualizar_etiqueta_principal("✅ Número de Parte Cargado")
            
            self.establecer_parte_cargada()
            
            ok = self.enviar_a_nicelabel(numero)
            if ok:
                with open(recurso_absoluto("estado_bloqueo.txt"), "w", encoding="utf-8") as f:
                    f.write("IMPRESION_ACTIVA")
                
                self.enfocar_ventana_bloqueo()
                
                return True
            else:
                self.resultado_mouse.config(text="❌ No se pudo cargar la etiqueta", foreground="red")
                self.iniciar_parpadeo_mouse()
                self.mostrar_ventana_pequena()
                return False
        else:
            print(f"❌ No se encontró la parte fija en la base de datos: {parte_fija}")
            self.resultado_mouse.config(text="❌ Parte fija no encontrada en BD", foreground="red")
            self.iniciar_parpadeo_mouse()
            self.mostrar_ventana_pequena()
            return False

    def actualizar_etiqueta_principal(self, nuevo_texto):
        try:
            if hasattr(self, 'etiqueta_principal'):
                self.etiqueta_principal.config(text=nuevo_texto)
                print(f"✅ Texto actualizado a: {nuevo_texto}")
        except Exception as e:
            print(f"❌ Error actualizando etiqueta principal: {e}")

    def mostrar_imagen_desde_excel(self, fila_index, ruta_excel_remoto=None, df_excel=None):
        """
        Muestra la imagen de la fila específica del Excel
        Ahora puede trabajar con archivo remoto o DataFrame
        """
        try:
            # Caso 1: Tenemos un DataFrame con imágenes (nuevo método)
            if df_excel is not None and hasattr(df_excel, 'imagenes') and fila_index < len(df_excel.imagenes):
                # Usar imágenes ya extraídas del Excel remoto
                imagen_pil = df_excel.imagenes[fila_index]
                self.establecer_parte_cargada(imagen_pil)
                print(f"✅ Imagen cargada desde DataFrame para fila {fila_index + 1}")
                return True
                
            # Caso 2: Tenemos la ruta al archivo remoto (método tradicional)
            elif ruta_excel_remoto and os.path.exists(ruta_excel_remoto):
                # Verificar si es un archivo .xlsx (que puede contener imágenes)
                if ruta_excel_remoto.lower().endswith('.xlsx'):
                    try:
                        with zipfile.ZipFile(ruta_excel_remoto, 'r') as archivo_zip:
                            archivos_media = [f for f in archivo_zip.namelist() if f.startswith("xl/media/")]
                            archivos_media.sort()
                            
                            if not archivos_media:
                                print("⚠️ No hay imágenes en el archivo")
                                return False
                            
                            if fila_index < len(archivos_media):
                                nombre_imagen = archivos_media[fila_index]
                                datos_imagen = archivo_zip.read(nombre_imagen)
                                imagen = Image.open(io.BytesIO(datos_imagen))
                                
                                self.establecer_parte_cargada(imagen)
                                
                                print(f"✅ Imagen cargada desde archivo remoto: {nombre_imagen} para fila {fila_index + 1}")
                                return True
                            else:
                                print(f"⚠️ No hay imagen para la fila {fila_index + 1}")
                                return False
                    except Exception as e:
                        print(f"⚠️ Error extrayendo imagen del Excel remoto: {e}")
                        return False
                else:
                    print(f"⚠️ El archivo {ruta_excel_remoto} no es un .xlsx, no se pueden extraer imágenes")
                    return False
            else:
                print("⚠️ No se proporcionó ruta válida ni DataFrame con imágenes")
                return False
                
        except Exception as e:
            print(f"❌ Error mostrando imagen: {e}")
            import traceback
            traceback.print_exc()
            return False


    def establecer_parte_cargada(self, imagen_pil=None):
        try:
            # Cambiar texto
            self.etiqueta_principal.config(text=self.texto_parte_cargada)
            
            # OCULTAR elementos que no necesitamos
            self.label_icono.place_forget()
            self.entrada_mouse.place_forget()
            self.resultado_mouse.place_forget()
            
            # DETENER PARPADEO
            self.detener_parpadeo_mouse()
            
            # MOSTRAR IMAGEN
            if imagen_pil:
                # Redimensionar para que quepa
                imagen_pil.thumbnail((760, 540), Image.Resampling.LANCZOS)
                
                self.imagen_actual = ImageTk.PhotoImage(imagen_pil)
                self.label_imagen.config(image=self.imagen_actual, text="")
                
                # Asegurar que el frame de imagen sea visible
                self.frame_imagen.place(x=20, y=80, width=760, height=540)  # Más grande y más arriba
            
            self.etiqueta_cargada = True
            print("✅ Modo imagen activado")
        except Exception as e:
            print(f"❌ Error: {e}")

    def resetear_etiqueta_principal(self):
            try:
                # Restaurar texto
                self.etiqueta_principal.config(text=self.texto_original)
                #------------comienza para las imagenes---------------
                # VOLVER A MOSTRAR elementos en sus posiciones originales
                self.label_icono.place(x=390, y=120, anchor="center")
                self.entrada_mouse.place(x=390, y=190, width=740, height=60, anchor="center")
                self.entrada_mouse.config(state="normal")
                self.entrada_mouse.delete(0, tk.END)
                self.resultado_mouse.place(x=390, y=230, anchor="center")
                
                # RESTAURAR posición de la imagen
                self.frame_imagen.place(x=20, y=280, width=740, height=480)
                self.label_imagen.config(image="", text="")
                #------------Termino para las imagenes

                # REINICIAR PARPADEO
                self.iniciar_parpadeo_mouse()
                
                self.etiqueta_cargada = False
                self.imagen_actual = None
                
                print("✅ Modo espera restaurado - Todo en su lugar")
            except Exception as e:
                print(f"❌ Error: {e}")

    def finalizar_procesamiento(self, numero, codigo_original):
        if numero is not None:
            print(f"🎯 Número final enviado a NiceLabel: {numero}")
            
            letrero_nice = self.mostrar_letrero_mouse("🖱️ ENVIANDO A NICELABEL...")
            
            ok = self.enviar_a_nicelabel(numero)
            
            if letrero_nice:
                letrero_nice.cerrar_letrero()
            
            if ok:
                self.establecer_parte_cargada()
                
                parte_fija = self.detectar_parte_fija(codigo_original)
                if hasattr(self, 'app_bloqueo') and self.app_bloqueo:
                    self.app_bloqueo.establecer_parte_fija_desde_mouse(parte_fija)
                
                with open(recurso_absoluto("estado_bloqueo.txt"), "w", encoding="utf-8") as f:
                    f.write("IMPRESION_ACTIVA")
                
                self.enfocar_ventana_bloqueo()
                
            else:
                self.resultado_mouse.config(text="❌ No se pudo enviar el código, Abre NiceLabel", foreground="red")
                self.entrada_mouse.config(state="normal")
                self.entrada_mouse.focus()
                self.resetear_etiqueta_principal()
                self.mostrar_ventana_pequena()
        else:
            self.entrada_mouse.config(state="normal")
            self.entrada_mouse.focus()
            self.resetear_etiqueta_principal()
            self.mostrar_ventana_pequena()
            self.mostrar_alerta_parte_no_encontrada(codigo_original)

    def get_std_pack_from_file(self):
        """Obtiene el STD Pack del archivo meta_value.txt"""
        try:
            meta_path = recurso_absoluto("meta_value.txt")
            if os.path.exists(meta_path):
                with open(meta_path, 'r', encoding='utf-8') as f:
                    content = f.read().strip()
                    if content:
                        return int(float(content))
        except:
            pass
        return 0

    def inicializar_datos(self):
        try:
            db_path = recurso_absoluto('Etiqueta AUDI interna.xls')
            
            # Verificar si el archivo existe
            if not os.path.exists(db_path):
                # Intentar con diferentes extensiones
                archivos_posibles = [
                    'Etiqueta AUDI interna.xls',
                    'Etiqueta AUDI interna.xlsx', 
                    'Etiqueta AUDI interna.db',
                    'Etiqueta AUDI interna.sqlite'
                ]
                
                for archivo in archivos_posibles:
                    ruta_alternativa = recurso_absoluto(archivo)
                    if os.path.exists(ruta_alternativa):
                        db_path = ruta_alternativa
                        print(f"✅ Archivo encontrado: {db_path}")
                        break
                else:
                    print("Advertencia: No se encontró ningún archivo de datos")
                    self.df = pd.DataFrame()
                    self.lista_codigos = []
                    return

            # Detectar el tipo de archivo
            _, extension = os.path.splitext(db_path)
            extension = extension.lower()

            if extension in ['.xls', '.xlsx']:
                # Es un archivo Excel
                self.df = pd.read_excel(db_path)
                print(f"✅ Archivo Excel cargado: {db_path}")
                
            elif extension in ['.db', '.sqlite', '.sqlite3']:
                # Es una base de datos SQLite
                conn = sqlite3.connect(db_path)
                cursor = conn.cursor()
                
                # Obtener nombres de tablas
                cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
                tablas = cursor.fetchall()
                
                if tablas:
                    tabla_nombre = tablas[0][0]  # Usar la primera tabla
                    self.df = pd.read_sql_query(f"SELECT * FROM {tabla_nombre}", conn)
                    print(f"✅ Base de datos cargada: {db_path}, tabla: {tabla_nombre}")
                else:
                    print("Advertencia: No se encontraron tablas en la base de datos")
                    self.df = pd.DataFrame()
                    
                conn.close()
                
            else:
                # Detección automática
                try:
                    self.df = pd.read_excel(db_path)
                    print(f"✅ Archivo Excel detectado automáticamente: {db_path}")
                except:
                    try:
                        conn = sqlite3.connect(db_path)
                        cursor = conn.cursor()
                        cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
                        tablas = cursor.fetchall()
                        
                        if tablas:
                            tabla_nombre = tablas[0][0]
                            self.df = pd.read_sql_query(f"SELECT * FROM {tabla_nombre}", conn)
                            print(f"✅ Base de datos detectada automáticamente: {db_path}")
                        conn.close()
                    except Exception as e:
                        print(f"Error en detección automática: {e}")
                        self.df = pd.DataFrame()

            # Buscar la columna de códigos (flexible con el nombre)
            columnas_posibles = ['Codigo cliente', 'Código cliente', 'Codigo', 'Código', 'codigo_cliente', 'Código Cliente']
            columna_encontrada = None
            
            for columna in columnas_posibles:
                if columna in self.df.columns:
                    columna_encontrada = columna
                    break
            
            if columna_encontrada:
                self.columna_codigos = columna_encontrada
                # Normalizar todos los códigos para búsqueda
                self.lista_codigos = [self.normalizar_codigo_para_busqueda(str(codigo)) 
                                    for codigo in self.df[self.columna_codigos]]
                print(f"✅ {len(self.lista_codigos)} códigos cargados de la columna '{columna_encontrada}'")
                print(f"📋 Códigos disponibles: {self.lista_codigos}")
            else:
                self.lista_codigos = []
                if not self.df.empty:
                    print(f"Advertencia: No se encontró columna de códigos. Columnas disponibles: {list(self.df.columns)}")
                else:
                    print("Advertencia: DataFrame vacío")
                
        except Exception as e:
            print(f"Error inicializando datos: {e}")
            import traceback
            traceback.print_exc()
            self.df = pd.DataFrame()
            self.lista_codigos = []



    def detectar_parte_fija(self, codigo):
        codigo_limpio = self.limpiar_codigo(codigo)
        print(f"🎯 Detectando parte fija de: '{codigo}' -> '{codigo_limpio}'")
        
        patron = r'(8M[ABCMS]\d{6}[A-Z0-9]{3})'
        match = re.search(patron, codigo_limpio)
        
        if match:
            parte_fija = match.group(1)
            print(f"🎯 Parte fija detectada en MOUSE: {parte_fija}")
            return parte_fija
        
        patron_flexible = r'(8M[ABCMS]\d{6}[A-Z0-9]{2,4})'
        match_flexible = re.search(patron_flexible, codigo_limpio)
        
        if match_flexible:
            parte_fija = match_flexible.group(1)
            print(f"🎯 Parte fija flexible detectada: {parte_fija}")
            return parte_fija
        
        patron_principal = r'(8M[ABCMS]\d{6})'
        match_principal = re.search(patron_principal, codigo_limpio)
        
        if match_principal:
            parte_principal = match_principal.group(1)
            print(f"🎯 Parte principal detectada (fallback): {parte_principal}")
            return parte_principal
        
        if len(codigo_limpio) >= 12:
            parte_fija = codigo_limpio[:12]
            print(f"🎯 Parte fija fallback (12 chars): {parte_fija}")
            return parte_fija
        
        print(f"🎯 Parte fija usando código completo limpio: {codigo_limpio}")
        return codigo_limpio

    def ocultar_ventana_pequena(self):
        if hasattr(self, 'app_bloqueo') and hasattr(self.app_bloqueo, 'control_visibilidad'):
            if hasattr(self.app_bloqueo.control_visibilidad, 'ventana_pequena'):
                self.app_bloqueo.control_visibilidad.ventana_pequena.ocultar()
    
    def mostrar_ventana_pequena(self):
        if hasattr(self, 'app_bloqueo') and hasattr(self.app_bloqueo, 'control_visibilidad'):
            if hasattr(self.app_bloqueo.control_visibilidad, 'ventana_pequena'):
                self.app_bloqueo.control_visibilidad.ventana_pequena.mostrar()

    def obtener_hwnd_nicelabel(self):
        """Obtiene el HWND de la ventana de la etiqueta usando el nombre guardado"""
        global NOMBRE_VENTANA_ETIQUETA
        
        # Si no tenemos el nombre guardado, intentar cargarlo
        if NOMBRE_VENTANA_ETIQUETA is None:
            NOMBRE_VENTANA_ETIQUETA = cargar_nombre_ventana_guardado()
        
        hwnd_result = None
        
        def callback(hwnd, _):
            nonlocal hwnd_result
            if hwnd_result:
                return
            try:
                if win32gui.IsWindowVisible(hwnd):
                    titulo = win32gui.GetWindowText(hwnd)
                    
                    # ✅ PRIORIDAD 1: Buscar por el nombre exacto de la etiqueta guardado
                    if NOMBRE_VENTANA_ETIQUETA and NOMBRE_VENTANA_ETIQUETA.lower() in titulo.lower():
                        hwnd_result = hwnd
                        print(f"🎯 Ventana encontrada por nombre guardado: '{titulo}'")
                        return
                    
                    # ✅ PRIORIDAD 2: Buscar por patrón genérico de NiceLabel
                    if "nicelabel" in titulo.lower() or "print" in titulo.lower():
                        hwnd_result = hwnd
                        print(f"🎯 Ventana encontrada por patrón genérico: '{titulo}'")
                        return
                        
            except Exception as e:
                pass
        
        win32gui.EnumWindows(callback, None)
        
        if not hwnd_result:
            print("⚠️ No se encontró la ventana de NiceLabel/Etiqueta")
            # Listar ventanas disponibles para diagnóstico
            print("🔍 Ventanas disponibles:")
            def listar(hwnd, _):
                try:
                    if win32gui.IsWindowVisible(hwnd):
                        titulo = win32gui.GetWindowText(hwnd)
                        if titulo and len(titulo) > 0 and len(titulo) < 100:
                            print(f"   📌 '{titulo}'")
                except:
                    pass
            win32gui.EnumWindows(listar, None)
        
        return hwnd_result

    def enfocar_nicelabel(self):
        """Enfoca la ventana de la etiqueta (NiceLabel)"""
        bloqueador.activar_bloqueo_mouse()
        bloqueador.activar_bloqueo_teclado()
        hwnd = self.obtener_hwnd_nicelabel()
        if hwnd:
            try:
                # Si está minimizada, restaurar
                if win32gui.IsIconic(hwnd):
                    win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
                    time.sleep(0.3)
                
                # Traer al frente
                win32gui.SetForegroundWindow(hwnd)
                win32gui.BringWindowToTop(hwnd)
                time.sleep(0.5)
                return True
            except Exception as e:
                print(f"⚠️ Error enfocando ventana: {e}")
        return False

    def enviar_con_doble_clic(self, numero):
        import pyautogui
        import signal
        import time
        import ctypes
        
        # Constantes de Windows API
        KEYEVENTF_KEYUP = 0x0002
        MOUSEEVENTF_LEFTDOWN = 0x0002
        MOUSEEVENTF_LEFTUP = 0x0004
        
        bloqueador.activar_bloqueo_teclado()
        bloqueador.activar_bloqueo_mouse()

        # Configuración ULTRARRÁPIDA
        pyautogui.FAILSAFE = False
        pyautogui.PAUSE = 0
        pyautogui.MINIMUM_DURATION = 0
        pyautogui.MINIMUM_SLEEP = 0

        VENTANA_DOBLE_ESCANEO = 0.1

        if self._mutex_activo:
            return False

        ahora = time.perf_counter()

        if (
            self._ultimo_codigo == numero and
            (ahora - self._ultimo_tiempo) < VENTANA_DOBLE_ESCANEO
        ):
            return False

        self._mutex_activo = True
        self._ultimo_codigo = numero
        self._ultimo_tiempo = ahora

        signal.signal(signal.SIGINT, signal.SIG_IGN)

        atomic_ok = False
        letrero = None

        try:
            letrero = self.mostrar_letrero_mouse("⚡")

            if not self.enfocar_nicelabel():
                return False

            # ✅ POSICIÓN DEL MOUSE
            ctypes.windll.user32.SetCursorPos(206, 1006)
            
            bloqueador.desactivar_bloqueo_mouse()
            
            # ✅ CLICK CON API
            ctypes.windll.user32.mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, 0)
            ctypes.windll.user32.mouse_event(MOUSEEVENTF_LEFTUP, 0, 0, 0, 0)
            
            bloqueador.activar_bloqueo_mouse()
            
            # ✅ CTRL+A con API
            ctypes.windll.user32.keybd_event(0x11, 0, 0, 0)  # Ctrl down
            ctypes.windll.user32.keybd_event(0x41, 0, 0, 0)  # A down
            ctypes.windll.user32.keybd_event(0x41, 0, KEYEVENTF_KEYUP, 0)  # A up
            ctypes.windll.user32.keybd_event(0x11, 0, KEYEVENTF_KEYUP, 0)  # Ctrl up
            
            # ✅ DELETE con API (2 veces)
            ctypes.windll.user32.keybd_event(0x2E, 0, 0, 0)  # Delete down
            ctypes.windll.user32.keybd_event(0x2E, 0, KEYEVENTF_KEYUP, 0)  # Delete up
            ctypes.windll.user32.keybd_event(0x2E, 0, 0, 0)  # Delete down
            ctypes.windll.user32.keybd_event(0x2E, 0, KEYEVENTF_KEYUP, 0)  # Delete up

            # ✅ ESCRIBIR NÚMERO INSTANTÁNEAMENTE con API
            for char in str(numero):
                vk_code = ord(char.upper())
                ctypes.windll.user32.keybd_event(vk_code, 0, 0, 0)  # Key down
                ctypes.windll.user32.keybd_event(vk_code, 0, KEYEVENTF_KEYUP, 0)  # Key up
            
            # ✅ ENTER con API
            ctypes.windll.user32.keybd_event(0x0D, 0, 0, 0)  # Enter down
            ctypes.windll.user32.keybd_event(0x0D, 0, KEYEVENTF_KEYUP, 0)  # Enter up
            
            # ✅ TAB con API
            ctypes.windll.user32.keybd_event(0x09, 0, 0, 0)  # Tab down
            ctypes.windll.user32.keybd_event(0x09, 0, KEYEVENTF_KEYUP, 0)  # Tab up

            atomic_ok = True

        finally:
            if not atomic_ok:
                try:
                    # Limpiar campo si hay error
                    ctypes.windll.user32.keybd_event(0x11, 0, 0, 0)  # Ctrl down
                    ctypes.windll.user32.keybd_event(0x41, 0, 0, 0)  # A down
                    ctypes.windll.user32.keybd_event(0x41, 0, KEYEVENTF_KEYUP, 0)  # A up
                    ctypes.windll.user32.keybd_event(0x11, 0, KEYEVENTF_KEYUP, 0)  # Ctrl up
                    ctypes.windll.user32.keybd_event(0x2E, 0, 0, 0)  # Delete down
                    ctypes.windll.user32.keybd_event(0x2E, 0, KEYEVENTF_KEYUP, 0)  # Delete up
                except:
                    pass

            self._mutex_activo = False
            signal.signal(signal.SIGINT, signal.default_int_handler)
        
        bloqueador.desactivar_bloqueo_mouse()
        return atomic_ok

    def enviar_a_nicelabel(self, numero):
        resultado = self.enviar_con_doble_clic(numero)
        
        if resultado:
            self.root_mouse.after(1000, self.mostrar_ventana_pequena)
        else:
            self.mostrar_ventana_pequena()
            
        return resultado

    def enfocar_ventana_bloqueo(self):
        def callback(hwnd, _):
            if "Escáner de Códigos" in win32gui.GetWindowText(hwnd):
                try:
                    if win32gui.IsIconic(hwnd):
                        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
                    win32gui.SetForegroundWindow(hwnd)
                    win32gui.BringWindowToTop(hwnd)
                except Exception:
                    pass
        win32gui.EnumWindows(callback, None)

    def observar_estado_bloqueo(self):
        ruta = "estado_bloqueo.txt"
        estado_anterior = None

        while True:
            try:
                archivo_path = recurso_absoluto(ruta)
                if os.path.exists(archivo_path):
                    with open(archivo_path, "r", encoding="utf-8") as f:
                        estado = f.read().strip()

                    if estado != estado_anterior:
                        estado_anterior = estado

                        if estado == "IMPRESION_ACTIVA":
                            if self.root_mouse.winfo_exists():
                                self.root_mouse.after(0, self._desactivar_entrada_mouse)

                        elif estado == "MOUSE_ACTIVO":
                            if self.root_mouse.winfo_exists():
                                self.root_mouse.after(0, self._activar_entrada_mouse)
            except Exception:
                pass

            time.sleep(1)

    def _desactivar_entrada_mouse(self):
        try:
            self.entrada_mouse.config(state="disabled")
        except Exception:
            pass

    def _activar_entrada_mouse(self):
        try:
            self.entrada_mouse.config(state="normal")
            self.root_mouse.configure(bg="SystemButtonFace")
        except Exception:
            pass

    def intentar_cerrar_mouse(self):
        def validar():
            if entry.get() == CONTRASENA_CERRAR:
                print("🔴 CERRANDO MOUSE APP...")
                
                if hasattr(self, 'app_bloqueo') and self.app_bloqueo and self.app_bloqueo.codigos:
                    print(f"💾 Guardando sesión desde MOUSE: {len(self.app_bloqueo.codigos)} códigos")
                    guardar_sesion_actual(self.app_bloqueo.codigos, self.app_bloqueo.parte_fija, self.app_bloqueo.meta)
                
                self.resetear_etiqueta_principal()
                
                ventana_cierre.destroy()
                
                self.root_mouse.destroy()
                
                if not hasattr(self, 'app_bloqueo') or not self.app_bloqueo.root.winfo_exists():
                    cerrar_todo_al_salir()
                    
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry.delete(0, tk.END)
                entry.focus()

        ventana_cierre = tk.Toplevel(self.root_mouse)
        ventana_cierre.title("Cerrar MOUSE")
        ventana_cierre.geometry("330x150+600+400")
        ventana_cierre.grab_set()
        ventana_cierre.resizable(False, False)
        ventana_cierre.attributes("-topmost", True)

        label = ttk.Label(ventana_cierre, text="Ingresa la contraseña para cerrar la Aplicacion:")
        label.pack(pady=10)

        entry = ttk.Entry(ventana_cierre, show="*")
        entry.pack(padx=20, fill="x")
        entry.focus()
        entry.bind("<Return>", lambda e: validar())

        ttk.Button(ventana_cierre, text="Validar", command=validar).pack(pady=10)

def _titulo(hwnd):
    try:
        return win32gui.GetWindowText(hwnd)
    except:
      return ""

def ventana_nicelabel():
    """Obtiene el HWND de la ventana de la etiqueta usando el nombre guardado"""
    global NOMBRE_VENTANA_ETIQUETA
    
    # Cargar el nombre guardado si no lo tenemos
    if NOMBRE_VENTANA_ETIQUETA is None:
        NOMBRE_VENTANA_ETIQUETA = cargar_nombre_ventana_guardado()
    
    hwnd_result = None
    
    def callback(hwnd, _):
        nonlocal hwnd_result
        if hwnd_result:
            return
        try:
            if win32gui.IsWindowVisible(hwnd):
                titulo = win32gui.GetWindowText(hwnd)
                
                # ✅ PRIORIDAD 1: Buscar por el nombre guardado
                if NOMBRE_VENTANA_ETIQUETA and NOMBRE_VENTANA_ETIQUETA.lower() in titulo.lower():
                    hwnd_result = hwnd
                    print(f"🎯 Ventana encontrada por nombre guardado: '{titulo}'")
                    return
                
                # ✅ PRIORIDAD 2: Buscar por patrón genérico
                if "nicelabel" in titulo.lower() or "print" in titulo.lower():
                    hwnd_result = hwnd
                    print(f"🎯 Ventana encontrada por patrón genérico: '{titulo}'")
                    return
        except:
            pass
    
    win32gui.EnumWindows(callback, None)
    return hwnd_result

def enfocar(hwnd):
    bloqueador.activar_bloqueo_mouse()
    bloqueador.activar_bloqueo_teclado()
    try:
        if hwnd:
            if win32gui.IsIconic(hwnd):
                win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
            win32gui.SetForegroundWindow(hwnd)
            win32gui.BringWindowToTop(hwnd)
            return True
    except Exception:
        pass
    return False

def imprimir_en_nicelabel(ventana_escaner=None):
    """Imprime en NiceLabel usando el nombre de ventana guardado"""
    global NOMBRE_VENTANA_ETIQUETA
    
    # Cargar el nombre guardado si no lo tenemos
    if NOMBRE_VENTANA_ETIQUETA is None:
        NOMBRE_VENTANA_ETIQUETA = cargar_nombre_ventana_guardado()
    
    bloqueador.activar_bloqueo_teclado()
    bloqueador.activar_bloqueo_mouse()
    
    # Buscar la ventana por nombre guardado o patrón
    hwnd_nice = None
    
    def buscar_ventana(hwnd, _):
        nonlocal hwnd_nice
        if hwnd_nice:
            return
        try:
            if win32gui.IsWindowVisible(hwnd):
                titulo = win32gui.GetWindowText(hwnd)
                
                # ✅ PRIORIDAD 1: Buscar por el nombre guardado de la etiqueta
                if NOMBRE_VENTANA_ETIQUETA and NOMBRE_VENTANA_ETIQUETA.lower() in titulo.lower():
                    hwnd_nice = hwnd
                    print(f"🎯 Ventana encontrada por nombre guardado: '{titulo}'")
                    return
                
                # ✅ PRIORIDAD 2: Buscar por patrón genérico de NiceLabel
                if "nicelabel" in titulo.lower() or "print" in titulo.lower():
                    hwnd_nice = hwnd
                    print(f"🎯 Ventana encontrada por patrón genérico: '{titulo}'")
                    return
        except:
            pass
    
    win32gui.EnumWindows(buscar_ventana, None)

    if not hwnd_nice:
        # Mostrar ventanas disponibles para diagnóstico
        print("❌ No se encontró la ventana de NiceLabel")
        print("🔍 Ventanas disponibles:")
        def listar_ventanas(hwnd, _):
            try:
                if win32gui.IsWindowVisible(hwnd):
                    titulo = win32gui.GetWindowText(hwnd)
                    if titulo and len(titulo) > 0 and len(titulo) < 100:
                        print(f"   📌 '{titulo}'")
            except:
                pass
        win32gui.EnumWindows(listar_ventanas, None)
        
        messagebox.showerror("Error", 
            f"No se encontró la ventana de la etiqueta.\n\n"
            f"Buscando: '{NOMBRE_VENTANA_ETIQUETA or 'NiceLabel'}'")
        bloqueador.desactivar_bloqueo_teclado()
        bloqueador.desactivar_bloqueo_mouse()
        return False

    # Enfocar la ventana encontrada
    try:
        print(f"🪟 Enfocando ventana: '{win32gui.GetWindowText(hwnd_nice)}'")
        
        # Si está minimizada, restaurar
        if win32gui.IsIconic(hwnd_nice):
            win32gui.ShowWindow(hwnd_nice, win32con.SW_RESTORE)
            time.sleep(0.5)
        
        # Traer al frente
        win32gui.SetForegroundWindow(hwnd_nice)
        win32gui.BringWindowToTop(hwnd_nice)
        time.sleep(1)
        
    except Exception as e:
        print(f"⚠️ Error enfocando ventana: {e}")
        bloqueador.desactivar_bloqueo_teclado()
        bloqueador.desactivar_bloqueo_mouse()
        return False

    # Abrir ventana imprimir (Ctrl+P o navegar con TAB + ENTER)
    print("🖨️ Abriendo diálogo de impresión...")
    
    # Método 1: Ctrl+P (atajo estándar de impresión)
    pyautogui.hotkey('ctrl', 'p')
    time.sleep(1)
    
    # Si Ctrl+P no funciona, usar navegación con TAB
    # Verificar si el diálogo se abrió
    dialogo_abierto = False
    
    def verificar_dialogo_impresion(hwnd, _):
        nonlocal dialogo_abierto
        try:
            if win32gui.IsWindowVisible(hwnd):
                titulo = win32gui.GetWindowText(hwnd).lower()
                if "imprimir" in titulo or "print" in titulo:
                    dialogo_abierto = True
        except:
            pass
    
    win32gui.EnumWindows(verificar_dialogo_impresion, None)

    
    # Navegación más estable en el diálogo de impresión
    print("📄 Configurando opciones de impresión...")
    pyautogui.press('tab', presses=1)
    time.sleep(0.6)
    
    # Hacer clic en imprimir
    print("🖨️ Ejecutando impresión...")
    pyautogui.press('enter')

    time.sleep(12)

    # Navegar al botón de imprimir
    pyautogui.press('tab', presses=10, interval=0.20)
    pyautogui.write("a")
    pyautogui.press('enter')
    time.sleep(0.8)
    

    
    # Mover mouse y hacer doble clic para salir si es necesario
    mover_mouse_y_doble_clic()

    # Regresar foco al escáner
    if ventana_escaner:
        try:
            hwnd_escaner = ventana_escaner.winfo_id()
            win32gui.ShowWindow(hwnd_escaner, win32con.SW_RESTORE)
            win32gui.SetForegroundWindow(hwnd_escaner)
        except:
            pass

    bloqueador.desactivar_bloqueo_teclado()
    bloqueador.desactivar_bloqueo_mouse()

    print("✅ Impresión completada")
    return True

class VentanaBlanca:
    def __init__(self, parent):
        self.parent = parent
        self.total_meta = 0
        self.actual_contador = 0
        self.crear_ventana_blanca()
        
    def crear_ventana_blanca(self):
        self.ventana = tk.Toplevel(self.parent)
        self.ventana.geometry("780x199+0+220")
        self.ventana.configure(bg='white')
        self.ventana.resizable(False, False)
        self.ventana.overrideredirect(True)
        self.ventana.attributes("-topmost", True)
        self.ventana.protocol("WM_DELETE_WINDOW", lambda: None)
        
        main_frame = tk.Frame(self.ventana, bg='white')
        main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        self.frame_contadores = tk.Frame(main_frame, bg='white')
        self.frame_contadores.pack(fill="x", pady=(0, 15))

        self.frame_contadores.grid_columnconfigure(0, weight=1)
        self.frame_contadores.grid_columnconfigure(1, weight=1)
        self.frame_contadores.grid_rowconfigure(0, weight=1)

        self.frame_total = tk.Frame(self.frame_contadores, bg='#2e7d32', bd=2, relief=tk.RIDGE)
        self.frame_total.grid(row=0, column=0, sticky="nsew", padx=(10, 5), pady=5)

        self.label_total = tk.Label(
            self.frame_total,
            text="TOTAL CODIGOS A ESCANEAR:",
            font=("Segoe UI", 16, "bold"),
            bg='#2e7d32', fg='white'
        )
        self.label_total.pack(pady=(20,5))

        self.contador_total = tk.Label(
            self.frame_total,
            text="0",
            font=("Segoe UI", 40, "bold"),
            bg='#2e7d32', fg='white'
        )
        self.contador_total.pack(pady=(5,20))

        self.frame_faltantes = tk.Frame(self.frame_contadores, bg='white', bd=2, relief=tk.RIDGE)
        self.frame_faltantes.grid(row=0, column=1, sticky="nsew", padx=(5,10), pady=5)

        self.label_faltantes = tk.Label(
            self.frame_faltantes, 
            text="FALTAN CODIGOS POR ESCANEAR:",
            font=("Segoe UI", 16, "bold"),
            bg='white', fg='#d32f2f'
        )
        self.label_faltantes.pack(pady=(20,5))

        self.contador_faltantes = tk.Label(
            self.frame_faltantes,
            text="0",
            font=("Segoe UI", 40, "bold"),
            bg='white', fg='#d32f2f'
        )
        self.contador_faltantes.pack(pady=(5,20))

        self.ventana.deiconify()
        self.ventana.lift()
    
    def actualizar_contador(self, total_meta, actual_escaneados):
        self.total_meta = total_meta
        self.actual_contador = actual_escaneados
        faltantes = total_meta - actual_escaneados

        if faltantes < 0:
            faltantes = 0

        self.contador_faltantes.config(text=str(faltantes))

        self.contador_total.config(text=str(total_meta))

        self.label_total.config(text="TOTAL CODIGOS A ESCANEAR:")

        if faltantes == 0:
            self.contador_faltantes.config(fg='#d32f2f')
            self.label_faltantes.config(text="TOTAL CODIGOS POR ESCANEAR:", fg='#d32f2f')
        elif faltantes > 0:
            self.contador_faltantes.config(fg='#d32f2f')
            self.label_faltantes.config(text="FALTAN CODIGOS POR ESCANEAR:", fg='#d32f2f')
        else:
            self.contador_faltantes.config(fg='#FF9800')
            self.label_faltantes.config(text="ESTADO INCONSISTENTE", fg='#FF9800')
        
        print(f"📊 Contador actualizado: Meta={total_meta}, Escaneados={actual_escaneados}, Faltantes={faltantes}")

class VentanaBlanca2:
    def __init__(self, parent):
        self.parent = parent
        self.crear_ventana_blanca2()
        
    def mantener_arriba_sin_foco(self):
        if self.ventana.winfo_exists():
            self.ventana.lift()
            self.ventana.attributes("-topmost", True)
            self.ventana.after(500, self.mantener_arriba_sin_foco)

    def crear_ventana_blanca2(self):
        self.ventana = tk.Toplevel(self.parent)
        self.ventana.geometry("1920x80+0+1020")
        self.ventana.configure(bg='white')
        self.ventana.resizable(False, False)
        self.ventana.overrideredirect(True)
        self.ventana.protocol("WM_DELETE_WINDOW", lambda: None)

        main_frame = tk.Frame(self.ventana, bg='white')
        main_frame.pack(fill="both", expand=True, padx=30, pady=30)

        info_frame = tk.Frame(main_frame, bg='white')
        info_frame.pack(fill="both", expand=True)

        label_footer = tk.Label(
            main_frame, 
            text="© 2025 Luis Enrique Santiago Pérez. Todos los derechos reservados.", 
            font=("Arial", 10, "bold"), 
            fg="gray",
            bg='white'
        )
        label_footer.pack(side="bottom", pady=0)

        self.actualizar_informacion()

        self.ventana.deiconify()
        self.ventana.lift()
        self.ventana.attributes("-topmost", True)
        self.mantener_arriba_sin_foco()
        
    def actualizar_informacion(self):
        try:
            self.ventana.after(5000, self.actualizar_informacion)
            
        except Exception:
            pass
    
    def mostrar(self):
        if self.ventana.winfo_exists():
            self.ventana.deiconify()
            self.ventana.lift()
    
    def ocultar(self):
        if self.ventana.winfo_exists():
            self.ventana.withdraw()

class VentanaTransparente:
    def __init__(self, parent):
        self.parent = parent
        self.crear_ventana_transparente()
        
    def crear_ventana_transparente(self):
        self.ventana = tk.Toplevel(self.parent)
        self.ventana.geometry("1160x860+780+234")
        self.ventana.configure(bg='black')
        self.ventana.overrideredirect(True)
        self.ventana.attributes("-topmost", True)
        self.ventana.attributes("-alpha", 0.2)
        self.ventana.protocol("WM_DELETE_WINDOW", lambda: None)
        
        self.configurar_click_through()
        
        self.ventana.deiconify()
        
    def configurar_click_through(self):
        try:
            import ctypes
            from ctypes import wintypes
            
            hwnd = ctypes.windll.user32.GetParent(self.ventana.winfo_id())
            
            GWL_EXSTYLE = -20
            WS_EX_LAYERED = 0x00080000
            WS_EX_TRANSPARENT = 0x00000020
            
            ex_style = ctypes.windll.user32.GetWindowLongW(hwnd, GWL_EXSTYLE)
            
            nuevo_style = ex_style | WS_EX_LAYERED | WS_EX_TRANSPARENT
            
            ctypes.windll.user32.SetWindowLongW(hwnd, GWL_EXSTYLE, nuevo_style)
            
            ctypes.windll.user32.SetWindowPos(hwnd, 0, 0, 0, 0, 0, 0x0020)
            
            print("✅ Ventana configurada correctamente para pasar clics")
            
        except Exception as e:
            print(f"❌ Error configurando click-through: {e}")
            self.ventana.attributes("-alpha", 0.0)
    
    def mostrar(self):
        if self.ventana.winfo_exists():
            self.ventana.deiconify()
            self.ventana.lift()
    
    def ocultar(self):
        if self.ventana.winfo_exists():
            self.ventana.withdraw()

class VentanaPequena:
    def __init__(self, parent):
        self.parent = parent
        self.visible = False
        self.crear_ventana_pequena()
        
        self.mostrar_inmediato()
        
    def crear_ventana_pequena(self):
        self.ventana = tk.Toplevel(self.parent)
        
        ancho = 1000
        alto = 100
        x = 150 + (260 - ancho) // 2
        y = 234 + (1600 - alto) // 2
        
        self.ventana.geometry(f"{ancho}x{alto}+{x}+{y}")
        self.ventana.configure(bg='white')
        self.ventana.overrideredirect(True)
        self.ventana.attributes("-topmost", True)
        self.ventana.protocol("WM_DELETE_WINDOW", lambda: None)
        
        main_frame = tk.Frame(self.ventana, bg='white', padx=10, pady=10)
        main_frame.pack(fill="both", expand=True)
        
        self.mensaje = tk.Label(
            main_frame,
            text="🖱️ ESCANEA EN MOUSE",
            font=("Segoe UI", 14, "bold"),
            bg='white',
            fg='#2c3e50'
        )
        self.mensaje.pack(expand=True)
        
        print("✅ Ventana pequeña creada")
    
    def mostrar_inmediato(self):
        if self.ventana.winfo_exists() and not self.visible:
            self.ventana.deiconify()
            self.ventana.lift()
            self.visible = True
            print("👁️ Ventana pequeña MOSTRADA (inmediato)")
            bloqueador.desactivar_bloqueo_teclado()
            bloqueador.activar_bloqueo_teclado_especial()
    
    def mostrar(self):
        if self.ventana.winfo_exists() and not self.visible:
            self.ventana.deiconify()
            self.ventana.lift()
            self.visible = True
            print("👁️ Ventana pequeña MOSTRADA")
            bloqueador.desactivar_bloqueo_teclado()
            bloqueador.activar_bloqueo_teclado_especial()
    
    def ocultar(self):
        if self.ventana.winfo_exists() and self.visible:
            self.ventana.withdraw()
            self.visible = False
            print("👁️ Ventana pequeña OCULTADA")

class AppBloqueo:
    def __init__(self, root, cantidad=5, control_visibilidad=None):
        self.root = root
        self.codigos = []
        
        # ✅ VARIABLES NUEVAS PARA CAJA VIRTUAL
        self.caja_virtual_id = None
        self.std_pack_guardado = 0
        
        self.sistema_db = SistemaAuditekDB()
        self.contador_cajas = ContadorCajas(self.sistema_db)
        self.numero_caja_actual = self.contador_cajas.obtener_ultimo_numero_caja()
        self.caja_id_actual = None
        
        self.parciales_manager = ParcialesManager(root, self)
        self.meta = 0
        self.parte_fija = None
        self.control_visibilidad = control_visibilidad
        self.sesion_cargada = False
        
        self.parpadeo_escanero_activo = False
        self.parpadeando_escanero = False
        self.colores_borde_escanero = ['#2196F3', '#2196F3']
        self.grosor_borde_escanero = [4, 10]

        self.letrero_temporal = LetreroTemporal(self.root)

        try:
            meta_path = recurso_absoluto("meta_value.txt")
            if os.path.exists(meta_path):
                os.remove(meta_path)
                print("🗑️ Archivo meta_value.txt eliminado para empezar en 0")
        except:
            pass
        
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(0, 0)

        self.root.title("Escáner de Códigos")
        self.root.geometry("1922x235+0+0")  
        self.root.configure(bg="#f5f5f5")
        self.root.attributes("-topmost", True)
        self.root.overrideredirect(True)
        self.root.protocol("WM_DELETE_WINDOW", self.intentar_cerrar)

        style = ttk.Style()
        style.configure("TButton", font=("Segoe UI", 11), padding=6)
        style.configure("TEntry", font=("Segoe UI", 12))
        style.configure("TLabel", font=("Segoe UI", 12), background="#f5f5f5")
        style.configure("Danger.TButton", background="#d9534f", foreground="black")

        main_frame = tk.Frame(self.root, bg="#f5f5f5", padx=20, pady=10)
        main_frame.pack(expand=True, fill="both")

        self.bloque_frame = tk.Frame(main_frame, bg="#ffffff", width=400, relief=tk.RIDGE, bd=2)
        self.bloque_frame.pack(side="left", fill="y", padx=(0, 20), pady=5)

        try:
            img = Image.open(recurso_absoluto("logo.png"))
            img = img.resize((200, 120), Image.Resampling.LANCZOS)
            self.logo_img = ImageTk.PhotoImage(img)
            lbl_logo = tk.Label(self.bloque_frame, image=self.logo_img, bg="white")
            lbl_logo.pack(pady=(5, 5))
        
            btn_cerrar_programa = tk.Button(
                self.bloque_frame,
                text="❌ Cerrar Programa",
                command=self.intentar_cerrar,
                bg="#d9534f",           # rojo fuerte (peligro)
                fg="white",             # texto blanco
                activebackground="#c9302c",  # rojo más oscuro al presionar
                activeforeground="white",     # mantiene el texto visible al presionar
                font=("Segoe UI", 12, "bold"),  # tamaño grande y negrita
                padx=15,
                pady=8,
                relief="flat",
                bd=0,
                cursor="hand2"          # cursor tipo mano
            )
            btn_cerrar_programa.pack(pady=(5, 5))

            
        except Exception:
            btn_cerrar_programa = tk.Button(
                self.bloque_frame,
                text="❌ Cerrar Programa",
                command=self.intentar_cerrar,
                bg="#d9534f",           # rojo fuerte (peligro)
                fg="white",             # texto blanco
                activebackground="#c9302c",  # rojo más oscuro al presionar
                activeforeground="white",     # mantiene el texto visible al presionar
                font=("Segoe UI", 13, "bold"),  # tamaño grande y negrita
                padx=15,
                pady=8,
                relief="flat",
                bd=0,
                cursor="hand2"          # cursor tipo mano
            )
            btn_cerrar_programa.pack(pady=(0, 5))

        self.escaner_frame = tk.Frame(main_frame, bg="#f5f5f5")
        self.escaner_frame.pack(side="left", expand=True, fill="both", padx=15, pady=5)

        self.frame_parte_fija = tk.Frame(
            self.escaner_frame,
            bg="#e8f4fd",
            relief=tk.RIDGE,
            bd=2,
            height=60
        )
        self.frame_parte_fija.pack(fill="x", pady=(0, 5))
        self.frame_parte_fija.pack_propagate(False)

        self.frame_parte_fija.grid_rowconfigure(0, weight=0)
        self.frame_parte_fija.grid_rowconfigure(1, weight=1)
        self.frame_parte_fija.grid_columnconfigure(0, weight=1)

        self.label_instruccion = ttk.Label(
            self.frame_parte_fija,
            text="🔍 Esperando Número de Parte...",
            font=("Segoe UI", 10, "bold"),
            background="#e8f4fd",
            anchor="w"
        )
        self.label_instruccion.grid(row=0, column=0, sticky="nw", padx=10, pady=(2, 0))

        self.label_parte_fija = ttk.Label(
            self.frame_parte_fija,
            text="NINGUNO",
            font=("Consolas", 63, "bold"),
            foreground="red",
            background="#e8f4fd",
            anchor="center"
        )
        self.label_parte_fija.grid(row=0, column=0, sticky="nsew", padx=500, pady=(0, 0))

        top_section_frame = tk.Frame(self.escaner_frame, bg="#f5f5f5", height=50)
        top_section_frame.pack(fill="x", pady=(0, 0))
        top_section_frame.pack_propagate(False)

        letrero_frame = tk.Frame(top_section_frame, bg="#fff3cd")
        letrero_frame.pack(side="left", fill="both", expand=True, padx=(1, 1), pady=1)

        self.icono_manita_escanero = tk.Label(
            letrero_frame,
            text="",
            font=("Segoe UI", 24),
            bg="#fff3cd",
            fg="#000000"
        )
        self.icono_manita_escanero.pack(side="left", padx=(10, 5))

        letrero_zona = tk.Label(
            letrero_frame,
            text="⚠️ ZONA DE ESCANEO DE CÓDIGOS A CONTAR ⚠️",
            font=("Segoe UI", 20, "bold"),
            bg="#fff3cd",
            fg="#856404",
            relief=tk.RIDGE,
            bd=1,
            padx=1,
            pady=1
        )
        letrero_zona.pack(side="left", fill="both", expand=True)

        botones_derecha = tk.Frame(top_section_frame, bg="#f5f5f5")
        botones_derecha.pack(side="right")        
        
        btn_eliminar_caja = tk.Button(
            botones_derecha,
            text="🗑️Eliminar Caja",
            command=self.mostrar_parciales,
            bg="#FF69B4",
            fg="white",
            activebackground="#FFC0CB",
            activeforeground="white",
            font=("Segoe UI", 18, "bold"),
            padx=20,
            pady=10,
            relief="flat",   # 👈 sin borde clásico
            bd=0,
            cursor="hand2"   # 👈 cambia el cursor al pasar el mouse
        )
        btn_eliminar_caja.pack(side="left", padx=(0, 1))


        btn_buscar = tk.Button(
            botones_derecha,
            text="🔍 Buscar",
	        command=self.mostrar_buscador,
            bg="#007bff",
            fg="white",
            activebackground="#0069d9",
            font=("Segoe UI", 18, "bold"),
            padx=15,
            pady=8,
            relief="flat",
            bd=0,
            cursor="hand2"
        )
        btn_buscar.pack(side="left", padx=(0, 1))

        # Restablecer
        btn_restablecer = tk.Button(
            botones_derecha,
            text="🔄 Restablecer",
	        command=self.solicitar_resetear_sesion,
            bg="#FFA500",
            fg="white",
            activebackground="#e96b00",
            font=("Segoe UI", 18, "bold"),
            padx=15,
            pady=8,
            relief="flat",
            bd=0,
            cursor="hand2"
        )
        btn_restablecer.pack(side="left", padx=(0, 1))

        self.entry = tk.Entry(
            self.escaner_frame, 
            font=("Segoe UI", 15),
            relief="flat",
            highlightbackground='SystemButtonFace',
            highlightcolor='SystemButtonFace',
            highlightthickness=1,
            bg='white',
            fg='black'
        )
        self.entry.pack(fill="x", pady=(0, 0), ipady=8)
        self.entry.focus()
        self.entry.bind("<Return>", self.agregar_codigo)

        self.lista = tk.Listbox(self.escaner_frame, height=4, font=("Segoe UI", 10))
        self.lista.pack(fill="both", expand=True, pady=(0, 5))

        style.configure("Warning.TButton", background="#f0ad4e", foreground="black")
        style.configure("Danger.TButton", background="#d9534f", foreground="black")
        
        threading.Thread(target=self.observar_cambios_meta, daemon=True).start()
        threading.Thread(target=self.observar_estado_bloqueo, daemon=True).start()

        self.letrero_temporal = None
        try:
            self.letrero_temporal = LetreroTemporal(self.root)
        except Exception as e:
            print(f"⚠️ Error creando letrero temporal principal: {e}")
            self.letrero_temporal = None

        self.root.after(1000, self.ejecutar_mouse_inicio)
        self.root.after(2000, self.verificar_inicio_parpadeo)

    def verificar_asociacion_codigos_caja(self, numero_caja):
        """Verifica que los códigos estén correctamente asociados a una caja"""
        try:
            conn = sqlite3.connect(self.sistema_db.db_path)
            cursor = conn.cursor()
            
            cursor.execute('SELECT id FROM contador_cajas WHERE numero_caja = ?', (numero_caja,))
            caja_id = cursor.fetchone()
            
            if caja_id:
                cursor.execute('SELECT COUNT(*) FROM escaneos WHERE sesion_id = ?', (caja_id[0],))
                count = cursor.fetchone()[0]
                
                cursor.execute('SELECT codigo FROM escaneos WHERE sesion_id = ? LIMIT 5', (caja_id[0],))
                ejemplos = cursor.fetchall()
                
                conn.close()
                
                print(f"🔍 VERIFICACIÓN CAJA #{numero_caja}:")
                print(f"   ID de caja: {caja_id[0]}")
                print(f"   Códigos asociados: {count}")
                if count > 0:
                    print(f"   Primeros 5 códigos:")
                    for i, (codigo,) in enumerate(ejemplos, 1):
                        print(f"   {i}. {codigo}")
                return count
            else:
                print(f"❌ Caja #{numero_caja} no encontrada")
                return 0
                
        except Exception as e:
            print(f"❌ Error verificando asociación: {e}")
            return 0

    def mostrar_parciales(self):
        """Muestra la ventana de gestión de parciales"""
        self.parciales_manager.mostrar_eliminacion_caja_por_codigo()

    def mostrar_letrero_seguro(self, mensaje, duracion=3000):
        if not self.letrero_temporal:
            try:
                self.letrero_temporal = LetreroTemporal(self.root)
            except Exception as e:
                print(f"❌ No se pudo crear letrero temporal: {e}")
                return None
        
        try:
            return self.letrero_temporal.mostrar_letrero(mensaje, duracion)
        except Exception as e:
            print(f"❌ Error mostrando letrero: {e}")
            return None

    def eliminar_sesion_sin_cargar(self, codigos):
        if codigos:
            print(f"🔥 Eliminando {len(codigos)} códigos de la base de datos...")
            for codigo in codigos:
                try:
                    self.sistema_db.eliminar_escaneo(codigo)
                    print(f"✅ Código eliminado de BD: {codigo}")
                except Exception as e:
                    print(f"❌ ERROR eliminando {codigo} de BD: {e}")

        eliminar_sesion_guardada()

    def intentar_cerrar(self):
        def validar():
            if entry.get() == CONTRASENA_CERRAR:
                print("🔴 CERRANDO APLICACIÓN COMPLETA...")
                
                if self.codigos:
                    print(f"💾 Guardando sesión antes de cerrar: {len(self.codigos)} códigos")
                    guardar_sesion_actual(self.codigos, self.parte_fija, self.meta)
                
                if hasattr(self, 'mouse_app') and self.mouse_app:
                    self.mouse_app.resetear_etiqueta_principal()
                
                ventana_cierre.destroy()
                
                self.root.quit()
                self.root.destroy()
                
                cerrar_todo_al_salir()
            else:
                error_label.config(text="❌ Contraseña incorrecta")
                entry.delete(0, tk.END)
                entry.focus()

        ventana_cierre = tk.Toplevel(self.root)
        ventana_cierre.title("Cerrar Programa")
        ventana_cierre.geometry("900x300+500+300")
        ventana_cierre.grab_set()
        ventana_cierre.resizable(False, False)
        ventana_cierre.attributes("-topmost", True)
        
        ventana_cierre.configure(bg="#f0f0f0")

        # Label principal
        label = ttk.Label(
            ventana_cierre, 
            text="Ingresa la contraseña para cerrar la aplicación:", 
            font=("Arial", 30)
        )
        label.pack(pady=(20, 5), padx=20)

        # Entrada de contraseña
        entry = ttk.Entry(ventana_cierre, show="*", font=("Arial", 25))
        entry.pack(padx=20, fill="x")
        entry.focus()
        entry.bind("<Return>", lambda e: validar())

        # Label de error
        error_label = ttk.Label(ventana_cierre, text="", foreground="red", font=("Arial", 10))
        error_label.pack(pady=(5, 5))

        # Botones
        botones_frame = ttk.Frame(ventana_cierre)
        botones_frame.pack(pady=10)
        
        ttk.Button(botones_frame, text="Validar", command=validar).pack(side="left", padx=5)
        ttk.Button(botones_frame, text="Cancelar", command=ventana_cierre.destroy).pack(side="left", padx=5)

    def mostrar_opciones_caja_detectada(caja_info, codigo_escaneado):
        ventana_opciones = tk.Toplevel()
        ventana_opciones.title("⚠️ CÓDIGO EXISTENTE")
        ventana_opciones.geometry("650x550+500+250")
        ventana_opciones.configure(bg='#fff3cd')
        ventana_opciones.attributes("-topmost", True)
        ventana_opciones.resizable(False, False)
        ventana_opciones.grab_set()
        ventana_opciones.focus_force()

        # Marco principal con padding
        main_frame = tk.Frame(ventana_opciones, bg='#fff3cd', padx=30, pady=30)
        main_frame.pack(fill="both", expand=True)

        # Icono alerta
        icono = tk.Label(main_frame, text="⚠️", font=("Arial", 48, "bold"),
                        bg='#fff3cd', fg='#d9534f')
        icono.pack(pady=(0, 10))

        # Título destacado
        titulo = tk.Label(main_frame, text="¡Código pertenece a caja existente!",
                        font=("Segoe UI", 28, "bold"),
                        bg='#fff3cd', fg='#d9534f')
        titulo.pack(pady=(0, 20))

        # Frame tipo tarjeta
        tarjeta = tk.Frame(main_frame, bg='white', padx=20, pady=20, bd=2, relief="ridge")
        tarjeta.pack(fill="both", expand=True)

        # Info de la caja con colores
        info_texts = [
            ("🔖 Código Escaneado:", codigo_escaneado, "#007bff"),
            ("📦 Caja:", f"#{caja_info['numero_caja']}", "#28a745"),
            ("🔢 Identificador:", caja_info['codigo_identificador'], "#6f42c1"),
            ("📋 Parte:", caja_info['parte_fija'], "#fd7e14"),
            ("📊 Total Piezas:", caja_info['total_escaneados'], "#20c997"),
            ("📅 Fecha:", caja_info['fecha_completado'], "#17a2b8")
        ]

        for label, value, color in info_texts:
            fila = tk.Frame(tarjeta, bg='white')
            fila.pack(anchor='w', pady=5)
            tk.Label(fila, text=label, font=("Segoe UI", 16, "bold"), fg=color, bg='white').pack(side="left")
            tk.Label(fila, text=value, font=("Segoe UI", 16), fg="#333333", bg='white').pack(side="left", padx=(10,0))

        # Separador
        ttk.Separator(main_frame, orient='horizontal').pack(fill='x', pady=20)

        # Pregunta y botones
        pregunta = tk.Label(main_frame, text="¿Qué deseas hacer?", 
                            font=("Segoe UI", 20, "bold"), 
                            bg='#fff3cd', fg="#333333")
        pregunta.pack(pady=(0,15))

        botones_frame = tk.Frame(main_frame, bg='#fff3cd')
        botones_frame.pack()

        btn_abrir = tk.Button(botones_frame, text="Abrir Caja", bg="#28a745", fg="white", font=("Segoe UI", 16), width=15)
        btn_abrir.pack(side="left", padx=10)

        btn_cancelar = tk.Button(botones_frame, text="Cancelar", bg="#dc3545", fg="white", font=("Segoe UI", 16), width=15)
        btn_cancelar.pack(side="left", padx=10)

        
        def ver_detalles():
            ventana_opciones.destroy()
            self.parciales_manager.mostrar_detalle_caja(caja_info)
        
        def eliminar_caja():
            ventana_opciones.destroy()
            self.parciales_manager.eliminar_caja_desde_detalle(caja_info)
        
        def continuar():
            ventana_opciones.destroy()
            self.entry.delete(0, tk.END)
            self.entry.focus()
            messagebox.showinfo("Continuar", 
                              "Puedes continuar escaneando normalmente.\n"
                              "Este código no será agregado ya que pertenece a una caja existente.")
        
        btn_frame = tk.Frame(main_frame, bg='#fff3cd')
        btn_frame.pack(fill='x', pady=(0, 15))
        
        btn_detalles = tk.Button(btn_frame, text="👁️ Ver Detalles",
                               command=ver_detalles,
                               font=("Segoe UI", 11),
                               bg="#2196F3", fg="white",
                               padx=15, pady=8,
                               width=15)
        btn_detalles.pack(side='left', padx=(0, 10))
        
        btn_eliminar = tk.Button(btn_frame, text="🗑️ Eliminar Caja",
                               command=eliminar_caja,
                               font=("Segoe UI", 11),
                               bg="#f44336", fg="white",
                               padx=15, pady=8,
                               width=15)
        btn_eliminar.pack(side='left', padx=(0, 10))
        
        btn_continuar = tk.Button(main_frame, text="Continuar Escaneando",
                                command=continuar,
                                font=("Segoe UI", 11, "bold"),
                                bg="#4CAF50", fg="white",
                                padx=20, pady=8)
        btn_continuar.pack()
        btn_continuar.focus()
        
        ventana_opciones.bind("<Return>", lambda e: continuar())

    def iniciar_parpadeo_escanero(self):
        """Inicia el efecto de parpadeo para el borde de ESCANEO"""
        if not self.parpadeo_escanero_activo:
            self.parpadeo_escanero_activo = True
            self.parpadeando_escanero = True
            self.ejecutar_parpadeo_escanero()
            # MOSTRAR MANITA AL INICIAR PARPADEO
            bloqueador.desactivar_bloqueo_teclado()
            bloqueador.activar_bloqueo_teclado_especial()
            self.mostrar_manita_escanero()  # <-- Esto debe llamar al método definido
            print("🎯 INICIANDO PARPADEO DE BORDE EN ESCANEO")

    def detener_parpadeo_escanero(self):
        """Detiene el efecto de parpadeo para el borde de ESCANEO"""
        self.parpadeo_escanero_activo = False
        self.parpadeando_escanero = False
        # Restaurar borde normal
        try:
            self.entry.config(
                highlightbackground='SystemButtonFace', 
                highlightcolor='SystemButtonFace',
                highlightthickness=1
            )
            # OCULTAR MANITA AL DETENER PARPADEO
            self.ocultar_manita_escanero()  # <-- Esto debe llamar al método definido
            print("⏹️ DETENIENDO PARPADEO DE BORDE EN ESCANEO")
        except:
            pass

    def mostrar_manita_escanero(self):
        """Muestra el icono de manita en el escaneo"""
        if hasattr(self, 'icono_manita_escanero'):
            try:
                self.icono_manita_escanero.config(text="👇")
                print("✅ Manita mostrada en escaneo")
            except Exception as e:
                print(f"⚠️ Error mostrando manita: {e}")

    def ocultar_manita_escanero(self):
        """Oculta el icono de manita en el escaneo"""
        if hasattr(self, 'icono_manita_escanero'):
            try:
                self.icono_manita_escanero.config(text="")
                print("✅ Manita ocultada en escaneo")
            except Exception as e:
                print(f"⚠️ Error ocultando manita: {e}")


    def ejecutar_parpadeo_escanero(self):
        """Ejecuta el efecto de parpadeo para el borde de ESCANEO"""
        if not self.parpadeo_escanero_activo or not self.entry.winfo_exists():
            return

        if self.parpadeando_escanero:
            # Estado 1 - borde verde grueso
            color = self.colores_borde_escanero[0]  # Verde
            grosor = self.grosor_borde_escanero[1]  # 8px (grueso)
        else:
            # Estado 2 - borde naranja menos grueso
            color = self.colores_borde_escanero[1]  # Naranja
            grosor = self.grosor_borde_escanero[0]  # 4px (menos grueso)
        
        # Aplicar borde con efecto de parpadeo
        self.entry.config(
            highlightbackground=color,
            highlightcolor=color,
            highlightthickness=grosor
        )
        
        self.parpadeando_escanero = not self.parpadeando_escanero
        # Parpadeo más rápido (500ms = medio segundo)
        self.root.after(500, self.ejecutar_parpadeo_escanero)

    def ejecutar_mouse_inicio(self):
        """Ejecuta el movimiento del mouse al iniciar el programa"""
        print("🖱️ Ejecutando movimiento de mouse al inicio...")
        # Mostrar letrero durante la operación
        #self.letrero_temporal.mostrar_letrero("🖱️ INICIALIZANDO POSICIÓN DE MOUSE...", 1500)
        #mover_mouse_y_doble_clic()

    def mostrar_ventana_pequena_despues_reset(self):
        """Muestra la ventana pequeña después de resetear"""
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_pequena'):
            self.control_visibilidad.ventana_pequena.mostrar()
            
        # ✅ Asegurar que el mouse esté enfocado
        if hasattr(self, 'mouse_app') and self.mouse_app:
            try:
                self.mouse_app.root_mouse.lift()
                self.mouse_app.root_mouse.focus_force()
                self.mouse_app.entrada_mouse.focus()
                print("✅ Mouse enfocado después de mostrar ventana pequeña")
            except Exception as e:
                print(f"⚠️ Error enfocando mouse: {e}")
    def guardar_sesion_actual(self):
        """Guarda la sesión actual llamando a la función externa"""
        try:
            success = guardar_sesion_actual(self.codigos, self.parte_fija, self.meta)
            if success:
                print(f"💾 Sesión guardada: {len(self.codigos)} códigos, parte: {self.parte_fija}")
            else:
                print("❌ Error al guardar sesión")
        except Exception as e:
            print(f"❌ Error en guardar_sesion_actual: {e}")

    def verificar_sesion_disponible(self, forzar_ahora=False):
        """Verifica si hay una sesión guardada disponible al iniciar el programa"""
        print("🔍 EJECUTANDO VERIFICACIÓN DE SESIÓN AL INICIAR...")
        
        # Verificar si MOUSE está habilitado antes de mostrar el diálogo
        if not forzar_ahora:
            if hasattr(self, 'mouse_app'):
                try:
                    # Verificar si el campo de MOUSE está deshabilitado (todavía en carga)
                    if self.mouse_app.entrada_mouse.cget('state') == 'disabled':
                        print("⏳ MOUSE aún deshabilitado, esperando...")
                        # Intentar nuevamente en 2 segundos
                        self.root.after(2000, self.verificar_sesion_disponible)
                        return
                except Exception as e:
                    print(f"⚠️ Error verificando estado de MOUSE: {e}")
        
        # Diagnóstico adicional
        verificar_contenido_sesion_db()
        
        codigos, parte_fija, meta = cargar_sesion_guardada()
        
        print(f"🔍 RESULTADO CARGA SESIÓN: {len(codigos) if codigos else 0} códigos, parte: {parte_fija}, meta: {meta}")
        
        if codigos and len(codigos) > 0:
            # ✅ OCULTAR VENTANA PEQUEÑA MIENTRAS SE PREGUNTA AL USUARIO
            # self.ocultar_ventana_pequena()
            
            # ✅ MOSTRAR ALERTA EN PRIMER PLANO CON MÁS OPCIONES
            #respuesta = self.mostrar_dialogo_sesion_guardada(len(codigos), parte_fija, meta)
            
            if respuesta == "cargar":
                self.cargar_sesion_en_programa(codigos, parte_fija, meta)
            elif respuesta == "eliminar_sin_cargar":
                self.eliminar_sesion_sin_cargar(codigos)
            else:  # "eliminar"
                print("🔍 Usuario decidió solo eliminar el archivo de sesión")
                eliminar_sesion_guardada()
                # ✅ MOSTRAR VENTANA PEQUEÑA SI EL USUARIO DECIDIÓ NO CARGAR
                self.mostrar_ventana_pequena()
        else:
            print("🔍 No se encontró sesión para cargar al iniciar")
            # ✅ MOSTRAR VENTANA PEQUEÑA SI NO HAY SESIÓN
            self.mostrar_ventana_pequena()

    def mostrar_dialogo_sesion_guardada(self, cantidad_codigos, parte_fija, meta):
        """Muestra el diálogo de sesión guardada con mejor manejo de foco"""
        # Crear ventana de diálogo
        dialogo = tk.Toplevel(self.root)
        dialogo.title("📂 SESIÓN GUARDADA DISPONIBLE")
        dialogo.geometry("550x500+500+300")  # Más alto para incluir nueva opción
        dialogo.configure(bg='#e8f4fd')
        dialogo.attributes("-topmost", True)
        dialogo.resizable(False, False)
        
        # Centrar en la pantalla
        dialogo.update_idletasks()
        width = dialogo.winfo_width()
        height = dialogo.winfo_height()
        x = (dialogo.winfo_screenwidth() // 2) - (width // 2)
        y = (dialogo.winfo_screenheight() // 2) - (height // 2)
        dialogo.geometry(f'{width}x{height}+{x}+{y}')
        
        # Hacerla modal
        dialogo.grab_set()
        dialogo.focus_force()
        dialogo.lift()
        
        frame_principal = tk.Frame(dialogo, bg='#FFD700', padx=20, pady=20)
        frame_principal.pack(fill="both", expand=True)
        
        # Icono
        icono = tk.Label(frame_principal, text="📂", font=("Arial", 32), 
                        bg='#FFD700', fg='#2196F3')
        icono.pack(pady=(0, 10))
        
        # Título
        titulo = tk.Label(frame_principal, text="!! SESION DE CAJA PARCIAL \n NO BORRADA HA SIDO ENCONTRADA!!", 
                        font=("Segoe UI", 20, "bold"), 
                        bg='#FFD700', fg='#f32121')
        titulo.pack(pady=(0, 15))
        
        # Información
        info_text = f"• {cantidad_codigos} códigos escaneados\n"
        if parte_fija:
            info_text += f"• Parte fija: {parte_fija}\n"
        info_text += f"• Meta: {meta}\n\n"
        info_text += "¿Qué deseas hacer?\n\n"
        
        info = tk.Label(frame_principal, text=info_text, 
                        font=("Segoe UI", 11), 
                        bg='#FFD700', fg='#333333',
                        justify="left")
        info.pack(pady=(0, 25))
        
        respuesta = [None]  # Usar lista para modificar desde funciones internas
        
        def cargar_sesion():
            respuesta[0] = "cargar"
            dialogo.destroy()
        
        def eliminar_sin_cargar():
            respuesta[0] = "eliminar_sin_cargar"
            dialogo.destroy()
        
        # Frame para botones
        frame_botones = tk.Frame(frame_principal, bg='#e8f4fd')
        frame_botones.pack()
        
        # Botón 1: Cargar sesión
        btn_cargar = tk.Button(frame_botones, text="SÍ, CARGAR", 
                            command=cargar_sesion,
                            font=("Segoe UI", 11, "bold"),
                            bg="#4CAF50", fg="white",
                            padx=20, pady=8,
                            relief="flat",
                            width=15)
        btn_cargar.grid(row=0, column=0, padx=(0, 10), pady=5)
        
        # Botón 2: Eliminar sin cargar
        btn_eliminar_sc = tk.Button(frame_botones, text="NO, ELIMINAR CÓDIGOS", 
                                command=eliminar_sin_cargar,
                            font=("Segoe UI", 11),
                            bg="#f44336", fg="white",
                            padx=20, pady=8,
                            relief="flat",
                            width=15)
        btn_eliminar_sc.grid(row=0, column=1, padx=(0, 10), pady=5)
        
        # Configurar atajos de teclado
        dialogo.bind('<Return>', lambda e: cargar_sesion())
        dialogo.bind('<Escape>', lambda e: eliminar_sesion())
        
        # Traer al frente y mantener foco
        dialogo.lift()
        #dialogo.focus_force()
        
        # Esperar a que se cierre el diálogo
        dialogo.wait_window()
        
        return respuesta[0]

    def cargar_sesion_en_programa(self, codigos, parte_fija, meta):
        """Carga la sesión en el programa con el proceso secuencial correcto"""
        print("🔄 INICIANDO CARGA SECUENCIAL DE SESIÓN...")
        
        # ✅ OCULTAR VENTANA PEQUEÑA AL COMENZAR A CARGAR SESIÓN
        self.ocultar_ventana_pequena()
        self.root.after(2000, self.verificar_inicio_parpadeo)
        
        # PASO 1: PRIMERO PROCESAR LA PARTE FIJA EN MOUSE
        if parte_fija and hasattr(self, 'mouse_app'):
            print(f"📤 PASO 1: Enviando parte fija a MOUSE: {parte_fija}")
            
            # DETENER PARPADEO DE MOUSE ANTES DE PROCESAR
            self.mouse_app.detener_parpadeo_mouse()
            
            # Procesar la parte fija en MOUSE
            resultado_mouse = self.mouse_app.procesar_parte_fija_cargada(parte_fija)
            
            if not resultado_mouse:
                # ✅ MOSTRAR VENTANA PEQUEÑA SI HUBO ERROR
                self.mostrar_ventana_pequena()
                # REINICIAR PARPADEO DE MOUSE SI HUBO ERROR
                self.mouse_app.iniciar_parpadeo_mouse()
                messagebox.showerror("Error", 
                                f"No se pudo cargar la etiqueta para la parte fija:\n\n"
                                f"📋 {parte_fija}\n\n"
                                f"Verifique que la parte exista en la base de datos.")
                return
            else:
                # ✅ PARTE FIJA PROCESADA EXITOSAMENTE - CAMBIAR ICONO A 👍
                print("✅ Parte fija procesada exitosamente - Cambiando icono a 'bien hecho'")
        
        # PASO 2: LIMPIAR SESIÓN ANTERIOR Y CARGAR NUEVA
        print(f"📥 PASO 2: Cargando {len(codigos)} códigos en la sesión")
        
        # Limpiar sesión actual completamente
        self.codigos.clear()
        self.lista.delete(0, tk.END)
        
        # Cargar nueva sesión
        self.codigos = codigos.copy()
        self.parte_fija = parte_fija
        self.meta = meta
        self.sesion_cargada = True

        # Actualizar interfaz
        for i, codigo in enumerate(self.codigos, 1):
            self.lista.insert(tk.END, f"{i}. {codigo}")
        
        # Actualizar letrero de parte fija
        if self.parte_fija:
            self.label_instruccion.config(text="✅ Número de parte detectado - Escanea los códigos que contengan:")
            self.label_parte_fija.config(text=self.parte_fija, foreground="green")
        else:
            self.label_instruccion.config(text="🔍 Esperando Número de Parte...")
            self.label_parte_fija.config(text="NINGUNO", foreground="red")
        
        # PASO 3: ELIMINAR SESIÓN GUARDADA (PERO NO LOS CÓDIGOS DEL HISTORIAL)
        print("🗑️ PASO 3: Eliminando sesión guardada...")
        
        # Eliminar sesión guardada de la base de datos
        eliminar_sesion_guardada()
        
        # Actualizar contador
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, len(self.codigos))
        
        # ✅ VERIFICAR SI EL ICONO SE CAMBIÓ CORRECTAMENTE
        if parte_fija and hasattr(self, 'mouse_app'):
            # Verificar si el icono está en estado "bien hecho"
            if (hasattr(self.mouse_app, 'label_icono') and 
                self.mouse_app.label_icono.cget('text') != "👍"):
                print("⚠️ Icono no cambió correctamente, forzando cambio...")
                self.mouse_app.establecer_parte_cargada()
        
        # ✅ MANEJO DE PARPADEO SEGÚN ESTADO DE LA SESIÓN
        if len(self.codigos) >= self.meta:
            self.entry.config(state=tk.DISABLED)
            # SI YA ESTÁ COMPLETA, DETENER PARPADEO DE ESCANEO Y REINICIAR MOUSE
            self.detener_parpadeo_escanero()
            self.mouse_app.iniciar_parpadeo_mouse()
            # Mostrar ventana pequeña inmediatamente
            self.mostrar_ventana_pequena()
            messagebox.showinfo("Sesión Cargada", 
                            f"Sesión cargada exitosamente.\n"
                            f"Ya se alcanzó la meta de {self.meta} códigos.\n"
                            f"Presiona 'Restablecimiento de sesión' si deseas empezar de nuevo.")
        else:
            self.entry.config(state=tk.NORMAL)
            # SI NO ESTÁ COMPLETA, ESCANEO DEBE SEGUIR PARPADEANDO
            self.iniciar_parpadeo_escanero()
            print("✅ Sesión cargada - Escaneo listo para continuar")
        
        print("✅ CARGA SECUENCIAL COMPLETADA")

    def normalizar_codigo(self, codigo):
        """
        Normaliza código para comparación consistente
        - Convierte a mayúsculas
        - Elimina TODOS los espacios
        - Elimina TODOS los caracteres especiales (guiones, puntos, etc.)
        - Mantiene solo letras y números
        """
        if not codigo:
            return ""
        
        # Convertir a mayúsculas y eliminar espacios
        codigo_normalizado = str(codigo).upper().replace(" ", "")
        
        # Eliminar TODOS los caracteres no alfanuméricos
        codigo_normalizado = re.sub(r'[^A-Z0-9]', '', codigo_normalizado)
        
        print(f"🔧 NORMALIZACIÓN: '{codigo}' -> '{codigo_normalizado}'")
        return codigo_normalizado


    def establecer_parte_fija_desde_mouse(self, parte_fija):
        """Establece la parte fija detectada por MOUSE y la muestra en el letrero"""
        
        # ✅ LIMPIEZA COMPLETA
        if parte_fija:
            # Eliminar espacios, tabs, saltos de línea
            import re
            parte_fija = re.sub(r'\s+', '', parte_fija)  # Elimina TODOS los espacios en blanco
            # También podrías convertir a mayúsculas si es necesario
            parte_fija = parte_fija.upper()
        
        # Los códigos de cliente pueden tener longitudes variables
        if len(parte_fija) > 20:
            parte_fija = parte_fija[:20]
        
        self.parte_fija = parte_fija
        
        print(f"✅ PARTE FIJA (CÓDIGO CLIENTE) ESTABLECIDA: {parte_fija}")
        
        self.label_instruccion.config(text="✅ Código de Cliente detectado - Escanea los códigos de producto:")
        self.label_parte_fija.config(text=parte_fija, foreground="green")
        
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, len(self.codigos))

        # INICIAR PARPADEO EN ESCANEO CUANDO SE ESTABLECE LA PARTE FIJA
        self.iniciar_parpadeo_escanero()
        
        # Guardar sesión actual
        self.guardar_sesion_actual()

    def validar_contra_parte_fija(self, codigo_normalizado):
        """Valida que el código normalizado contenga la parte fija establecida"""
        if not self.parte_fija:
            return False, "No se ha detectado formato desde MOUSE.\n\nPrimero escanee un código en la ventana MOUSE para detectar el formato."
        
        # Normalizar también la parte fija para comparación
        parte_fija_normalizada = self.normalizar_codigo(self.parte_fija)
        
        if parte_fija_normalizada in codigo_normalizado:
            return True, "OK"
        else:
            mensaje = f"""EL CÓDIGO ESCANEADO NO COINCIDE CON EL FORMATO REQUERIDO

📋 FORMATO ESPERADO: {self.parte_fija}
🔧 FORMATO NORMALIZADO: {parte_fija_normalizada}
📥 CÓDIGO RECIBIDO: {codigo_normalizado}

🚫 SOLO SE ACEPTAN CÓDIGOS QUE CONTENGAN: {self.parte_fija}

Por favor, escanee únicamente códigos que correspondan al formato detectado."""
            return False, mensaje

    def solicitar_resetear_sesion(self):
        """Solicita contraseña para reestablecer COMPLETAMENTE y buscar nueva etiqueta"""
        ventana_pass = tk.Toplevel(self.root)
        ventana_pass.title("🔒 Contraseña Requerida")
        ventana_pass.geometry("800x400+600+400")
        ventana_pass.attributes("-topmost", True)
        ventana_pass.resizable(False, False)

        # Marco principal
        main_frame = tk.Frame(ventana_pass, bg="#f0f2f5", padx=20, pady=20)
        main_frame.pack(fill="both", expand=True)

        # Icono de candado
        icono = tk.Label(main_frame, text="🔒", font=("Arial", 40, "bold"), bg="#f0f2f5", fg="#007bff")
        icono.pack(pady=(0,10))

        # Título
        titulo = tk.Label(main_frame, text="Contraseña de administrador", font=("Segoe UI", 20, "bold"),
                        bg="#f0f2f5", fg="#333333")
        titulo.pack(pady=(0,15))

        # Tarjeta para entrada de contraseña
        tarjeta = tk.Frame(main_frame, bg="white", bd=2, relief="ridge", padx=15, pady=15)
        tarjeta.pack(fill="x", padx=20)

        ttk.Label(tarjeta, text="Ingresa la contraseña:", font=("Segoe UI", 25)).pack(pady=(0,5))

        entry_pass = ttk.Entry(main_frame, show="*", font=("Segoe UI", 22))  # Fuente más grande

        entry_pass.pack(pady=(0,5), fill="x")

        # Asegurar que el Entry reciba foco
        ventana_pass.update_idletasks()
        entry_pass.focus_set()

        # Función para verificar contraseña
        def verificar():
            if entry_pass.get() == CONTRASENA_CORRECTA:
                ventana_pass.destroy()
                self.resetear_sesion_completo()  # ✅ Ejecuta acción de reset
            else:
                tk.messagebox.showerror("Error", "Contraseña incorrecta")
                entry_pass.delete(0, tk.END)
                entry_pass.focus_set()

        entry_pass.bind("<Return>", lambda e: verificar())

        # Botón aceptar
        btn_aceptar = tk.Button(main_frame, text="Aceptar", bg="#007bff", fg="white",
                                font=("Segoe UI", 14), width=15, command=verificar)
        btn_aceptar.pack(pady=15)

        # Modal y cerrar ventana con X
        ventana_pass.grab_set()
        ventana_pass.protocol("WM_DELETE_WINDOW", lambda: ventana_pass.destroy())


    def resetear_sesion_completo(self):
        """Resetea TODO, después de cargar orden permite NUEVA BÚSQUEDA en MOUSE"""
        print("🔄 RESETEANDO SESIÓN, NICELABEL Y PREPARANDO ETIQUETA...")
        
        # 1. Confirmar
        if not messagebox.askyesno("⚠️ CONFIRMAR RESET", 
                                "¿Estás seguro de resetear TODO?\n\n"
                                "• Se borrarán TODOS los códigos escaneados\n"
                                "• Se reiniciará NiceLabel\n"
                                "• La parte fija se ELIMINARÁ\n"
                                "• Se usará el sistema de bloqueo inicial\n\n"
                                "¿Continuar?"):
            return
        
        # ===== BLOQUEO TOTAL INMEDIATO =====
        print("🔒 ACTIVANDO BLOQUEO TOTAL...")
        bloqueador.activar_bloqueo_teclado()
        bloqueador.activar_bloqueo_mouse()
        
        # Deshabilitar TODAS las entradas manualmente
        self.entry.config(state=tk.DISABLED)
        self.detener_parpadeo_escanero()
        
        # Guardar valores para mensaje
        parte_fija_anterior = self.parte_fija
        meta_anterior = self.meta
        
        # 🔥 CASO 3: Restablecer → Eliminar códigos actuales de BD general
        if self.codigos:
            print(f"🗑️ Eliminando {len(self.codigos)} códigos de BD general...")
            for codigo in self.codigos:
                try:
                    self.sistema_db.eliminar_escaneo(codigo)
                    print(f"✅ Código eliminado: {codigo}")
                except Exception as e:
                    print(f"❌ Error eliminando {codigo}: {e}")
        
        # ===== LIMPIAR TODO =====
        print("🧹 Limpiando sesión...")
        self.codigos.clear()
        self.lista.delete(0, tk.END)
        self.parte_fija = None
        self.meta = 0
        
        # Actualizar interfaz
        self.label_instruccion.config(text="🔒 REINICIANDO SISTEMA...", foreground="red")
        self.label_parte_fija.config(text="CARGANDO...", foreground="orange")
        
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(0, 0)
        
        # Eliminar archivos de sesión
        #eliminar_sesion_guardada()
        try:
            meta_path = recurso_absoluto("meta_value.txt")
            if os.path.exists(meta_path):
                os.remove(meta_path)
        except:
            pass
        
        # ===== REINICIAR NICELABEL =====
        print("🔴 Cerrando NiceLabel...")
        cerrar_nicelabel()
        
        # Mostrar letrero de espera
        letrero = self.mostrar_letrero_seguro("🔄 REINICIANDO NICELABEL...", 0)
        time.sleep(2)
        
        print("🟢 Abriendo NiceLabel...")
        abrir_nicelabel_y_configurar()
        
        if letrero:
            letrero.cerrar_letrero()
        
        # ===== RESETEAR MOUSE COMPLETAMENTE =====
        print("🖱️ RESETEANDO MOUSE PARA NUEVA BÚSQUEDA...")
        
        if hasattr(self, 'mouse_app') and self.mouse_app:
            mouse = self.mouse_app
            
            # ✅ Llamar al método que resetea completamente MOUSE
            mouse.resetear_etiqueta_completo()
            
            # ✅ AHORA SÍ, activar el sistema de bloqueo inicial
            mouse.deshabilitar_entrada_inicial()
            
            print("✅ MOUSE reseteado y bloqueo inicial activado")
            print("⏳ MOUSE se habilitará después de la cuenta regresiva")
            print("🔄 Después, podrá buscar NUEVAS etiquetas")
        else:
            print("❌ No hay mouse_app disponible")
        
        # ===== ACTUALIZAR ESTADOS =====
        self.entry.config(state=tk.DISABLED)
        self.label_instruccion.config(text="⏳ MOUSE EN BLOQUEO INICIAL - Escáner bloqueado", 
                                    foreground="orange")
        self.label_parte_fija.config(text="NINGUNO", foreground="RED")
        
        # Cambiar estado
        with open(recurso_absoluto("estado_bloqueo.txt"), "w", encoding="utf-8") as f:
            f.write("MOUSE_ACTIVO")
        
        # Desbloquear solo lo necesario
        bloqueador.desactivar_bloqueo_teclado()
        bloqueador.activar_bloqueo_teclado_especial()
        bloqueador.desactivar_bloqueo_mouse()
        
        # Mensaje final
        messagebox.showinfo("✅ SISTEMA LISTO - MOUSE LISTO PARA NUEVA BÚSQUEDA", 
                        f"🖱️ MOUSE PREPARADO PARA NUEVA BÚSQUEDA\n\n"
                        f"• Parte anterior: {parte_fija_anterior}\n"
                        f"• Meta anterior: {meta_anterior}\n\n"
                        f"📋 INSTRUCCIONES:\n"
                        f"1. La ventana MOUSE mostrará un contador de 25 segundos\n"
                        f"2. NO podrás escanear nada durante ese tiempo\n"
                        f"3. Después del contador, MOUSE se habilitará\n"
                        f"4. PODRÁS ESCANEAR UNA NUEVA ORDEN en MOUSE\n"
                        f"5. El escáner permanecerá bloqueado hasta nueva orden\n\n"
                        f"⏳ ESPERA LA CUENTA REGRESIVA PARA COMENZAR")
        
        print("✅ Reset completado - MOUSE listo para nueva búsqueda después de cuenta regresiva")




    def habilitar_mouse_para_nueva_etiqueta(self):
        """Habilita la ventana MOUSE completamente para escanear nueva etiqueta"""
        print("🖱️ HABILITANDO MOUSE PARA NUEVA ETIQUETA...")
        
        if not hasattr(self, 'mouse_app') or not self.mouse_app:
            print("❌ No hay instancia de mouse_app")
            return
        
        try:
            mouse = self.mouse_app
            
            # ✅ 1. Mostrar ventana MOUSE
            mouse.root_mouse.deiconify()
            mouse.root_mouse.lift()
            mouse.root_mouse.focus_force()
            
            # ✅ 2. Resetear la interfaz de MOUSE a estado inicial
            mouse.resetear_etiqueta_principal()
            
            # ✅ 3. HABILITAR entrada de MOUSE
            mouse.entrada_mouse.config(state="normal")
            mouse.entrada_mouse.delete(0, tk.END)
            
            # ✅ 4. Forzar foco en MOUSE
            mouse.entrada_mouse.focus_set()
            mouse.entrada_mouse.focus_force()
            
            # ✅ 5. Iniciar parpadeo en MOUSE
            mouse.iniciar_parpadeo_mouse()
            
            # ✅ 6. Resetear variables de estado de MOUSE
            mouse.etiqueta_cargada = False
            mouse.etiqueta_actual = None
            
            # ✅ 7. Asegurar que la ventana pequeña esté visible
            if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_pequena'):
                self.control_visibilidad.ventana_pequena.mostrar()
            
            print("✅ MOUSE completamente habilitado - Listo para nueva etiqueta")
            
        except Exception as e:
            print(f"❌ Error habilitando MOUSE: {e}")
            import traceback
            traceback.print_exc()
        

    def mostrar_buscador(self):
        """Muestra la ventana de búsqueda usando el buscador_codigos"""
        if hasattr(self, 'buscador_codigos') and self.buscador_codigos:
            self.buscador_codigos.mostrar_buscador()
        else:
            print("❌ Error: Buscador no inicializado")
            messagebox.showerror("Error", "El buscador de códigos no está disponible")
    
    def mostrar_control(self):
        if hasattr(self, 'control_visibilidad'):
            self.control_visibilidad.mostrar_control_visibilidad()

    def observar_estado_bloqueo(self):
        ruta_estado = "estado_bloqueo.txt"
        while True:
            try:
                archivo_path = recurso_absoluto(ruta_estado)
                if os.path.exists(archivo_path):
                    with open(archivo_path, "r", encoding="utf-8") as f:
                        estado = f.read().strip()
                    
                    if estado == "MOUSE_ACTIVO":
                        if self.root.winfo_exists():
                            self.root.after(0, self._desactivar_entrada)
                    elif estado == "IMPRESION_ACTIVA":
                        if self.root.winfo_exists():
                            self.root.after(0, self._activar_entrada)
                            
            except Exception:
                pass

            time.sleep(1)

    def _desactivar_entrada(self):
        try:
            self.entry.config(state=tk.DISABLED)
        except Exception:
            pass

    def _activar_entrada(self):
        try:
            self.entry.config(state=tk.NORMAL)
            self.entry.focus()
        except Exception:
            pass

    def observar_cambios_meta(self):
        ruta_meta = "meta_value.txt"
        tiempo_anterior = None

        while True:
            try:
                archivo_path = recurso_absoluto(ruta_meta)
                if os.path.exists(archivo_path):
                    tiempo_mod = os.path.getmtime(archivo_path)
                    if tiempo_anterior is None or tiempo_mod != tiempo_anterior:
                        tiempo_anterior = tiempo_mod

                        with open(archivo_path, "r", encoding="utf-8") as f:
                            contenido = f.read().strip()
                        
                        if contenido:
                            try:
                                nueva_meta = int(float(contenido))
                                if nueva_meta != self.meta:
                                    self.meta = nueva_meta
                                    if self.root.winfo_exists():
                                        self.root.after(0, self._actualizar_label_meta)
                                    if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
                                        self.control_visibilidad.ventana_blanca.actualizar_contador(nueva_meta, len(self.codigos))
                                    self.guardar_sesion_actual()
                            except ValueError:
                                pass
            except Exception:
                pass

            time.sleep(1)

    def _actualizar_label_meta(self):
        pass

    def validar_contrasena(self, event=None):
        if self.entry_pass.get() == CONTRASENA_CORRECTA:
            self.root.destroy()
            os._exit(0)
        else:
            messagebox.showerror("Contraseña incorrecta", "La contraseña ingresada no es válida.")
            self.entry_pass.delete(0, tk.END)
            self.entry_pass.focus()

    def verificar_inicio_parpadeo(self):
        """Verifica si debe iniciar el parpadeo al cargar sesión"""
        if self.parte_fija and len(self.codigos) < self.meta:
            self.iniciar_parpadeo_escanero()
            print("✅ Iniciando parpadeo por sesión cargada")



# ---------- MODIFICAR EL MÉTODO agregar_codigo EN AppBloqueo ----------
    def agregar_codigo(self, event=None):
        
        codigo = self.entry.get().strip()
        
        print(f"🔍 CÓDIGO RECIBIDO: '{codigo}'")
        
        if not codigo:
            return

        # 1. NORMALIZAR
        codigo_normalizado = self.normalizar_codigo(codigo)
        
        print(f"🔍 CÓDIGO NORMALIZADO: '{codigo_normalizado}'")

        # 2. VERIFICAR PARTE FIJA
        if not hasattr(self, 'parte_fija') or not self.parte_fija:
            print("⚠️ No hay parte fija establecida")
            self.mostrar_mensaje_emergente("ESPERANDO MOUSE", 
                                        "Primero escanea un código en la ventana MOUSE para detectar el formato.")
            self.entry.delete(0, tk.END)
            self.entry.focus()
            return

        # 3. VALIDAR CONTRA PARTE FIJA
        es_valido, mensaje = self.validar_contra_parte_fija(codigo_normalizado)
        
        if not es_valido:
            self.mostrar_mensaje_emergente("CÓDIGO INVÁLIDO", mensaje)
            self.entry.delete(0, tk.END)
            self.entry.focus()

            return

        # 4. VERIFICAR DUPLICADO EN SESIÓN ACTUAL
        codigos_sesion_normalizados = [self.normalizar_codigo(c) for c in self.codigos]
        
        es_duplicado_sesion = codigo_normalizado in codigos_sesion_normalizados
        
        if es_duplicado_sesion:
            self.mostrar_mensaje_emergente("CÓDIGO DUPLICADO EN SESIÓN", 
                                        f"Este código ya fue escaneado en esta sesión actual.")
            self.entry.delete(0, tk.END)
            self.entry.focus()
            return

        # 5. VERIFICAR EN BASE DE DATOS
        print(f"🔍 Verificando en BD: '{codigo}'...")
        
        info_bd = self.sistema_db.verificar_codigo_completo(codigo)
        
        if info_bd['existe']:
            # ⚠️ BLOQUEAR CUALQUIER CÓDIGO DUPLICADO DE LA BD
            # Si el código ya existe en la base de datos (incluso si no es scrap)
            # NO DEJARLO AGREGAR NUEVAMENTE
            
            mensaje_bloqueo = f"""🚫 CÓDIGO YA REGISTRADO EN HISTORIAL - NO SE PUEDE ESCANEAR

📋 CÓDIGO: {codigo}
📊 TOTAL DE VECES ESCANEADO: {info_bd['total_veces']} veces

ℹ️ INFORMACIÓN DEL HISTORIAL:"""

            # Agregar información del historial
            if info_bd['primer_escaneo']:
                try:
                    fecha_primer = datetime.fromisoformat(info_bd['primer_escaneo'].replace('Z', '+00:00'))
                    fecha_primer_str = fecha_primer.strftime('%Y-%m-%d %H:%M:%S')
                except:
                    fecha_primer_str = info_bd['primer_escaneo']
                
                mensaje_bloqueo += f"\n📅 PRIMER ESCANEO: {fecha_primer_str}"
            
            if info_bd['ultimo_escaneo']:
                try:
                    fecha_ultimo = datetime.fromisoformat(info_bd['ultimo_escaneo'].replace('Z', '+00:00'))
                    fecha_ultimo_str = fecha_ultimo.strftime('%Y-%m-%d %H:%M:%S')
                except:
                    fecha_ultimo_str = info_bd['ultimo_escaneo']
                
                mensaje_bloqueo += f"\n📅 ÚLTIMO ESCANEO: {fecha_ultimo_str}"
            
            if info_bd['es_scrap']:
                mensaje_bloqueo += "\n\n⚠️ ESTE CÓDIGO ESTÁ MARCADO COMO SCRAP"
            
            mensaje_bloqueo += "\n\n❌ **ESTE CÓDIGO NO PUEDE SER ESCANEADO NUEVAMENTE**"
            
            self.mostrar_mensaje_emergente("CÓDIGO BLOQUEADO - YA REGISTRADO", mensaje_bloqueo)
            self.entry.delete(0, tk.END)
            self.entry.focus()
            return

        # 6. GUARDAR CÓDIGO (solo si no existe en ninguna parte)
    # 6. GUARDAR CÓDIGO (solo si no existe en ninguna parte)
        print(f"✅ Código NUEVO ACEPTADO: {codigo}")
        self.codigos.append(codigo)
        self.lista.insert(tk.END, f"{len(self.codigos)}. {codigo}")

        # Obtener ID de la caja actual si existe
        sesion_id = None
        if hasattr(self, 'caja_id_actual') and self.caja_id_actual:
            sesion_id = self.caja_id_actual
        
        # Guardar en BD como nuevo registro
        escaneo_id, es_duplicado_bd = self.sistema_db.guardar_escaneo(
            codigo, 
            self.parte_fija, 
            'operador', 
            sesion_id,  # NUEVO: pasar sesion_id
            es_duplicado_sesion=False
        )
            
        # Guardar sesión
        self.guardar_sesion_actual()
        
        self.entry.delete(0, tk.END)
        self.entry.focus()

        # Actualizar contador
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, len(self.codigos))

        # Verificar si se alcanzó la meta
        if len(self.codigos) == self.meta:
            bloqueador.activar_bloqueo_teclado()
            bloqueador.activar_bloqueo_mouse()
            self.entry.config(state=tk.DISABLED)
            self.detener_parpadeo_escanero()
            self.imprimir_automatico()
            self.mostrar_letrero_seguro("⏳ IMPRIMIENDO POR FAVOR ESPERE..!!!!!", 10000)

    def mostrar_mensaje_duplicado_detallado(self, codigo, info_bd):
        """Muestra mensaje detallado de duplicado en BD"""
        mensaje = f"""📋 CÓDIGO: {codigo}
    📊 TOTAL DE VECES ESCANEADO: {info_bd['total_veces']} veces

    📅 HISTORIAL:
    """
        
        if 'todos_registros' in info_bd:
            for i, registro in enumerate(info_bd['todos_registros'], 1):
                cod_reg, fecha_reg, dup_reg, scrap_reg, parte_reg, usuario_reg = registro
                
                estado = []
                if dup_reg == 1:
                    estado.append("DUPLICADO")
                if scrap_reg == 1:
                    estado.append("SCRAP")
                if not estado:
                    estado.append("VÁLIDO")
                
                try:
                    fecha_dt = datetime.fromisoformat(fecha_reg.replace('Z', '+00:00'))
                    fecha_str = fecha_dt.strftime('%Y-%m-%d %H:%M:%S')
                except:
                    fecha_str = fecha_reg
                
                mensaje += f"\n{i}. {fecha_str} - {'/'.join(estado)} - Parte: {parte_reg}"
        
        self.mostrar_mensaje_emergente("HISTORIAL DE CÓDIGO", mensaje)

    def mostrar_mensaje_emergente(self, titulo, mensaje):
        ventana_mensaje = tk.Toplevel(self.root)
        ventana_mensaje.title(titulo)
        ventana_mensaje.geometry("1920x1080+0+0")
        ventana_mensaje.configure(bg='#ffebee')
        ventana_mensaje.resizable(False, False)
        ventana_mensaje.grab_set()
        ventana_mensaje.lift()
        ventana_mensaje.attributes("-topmost", True)
        bloqueador.activar_bloqueo_teclado()


        frame_principal = tk.Frame(ventana_mensaje, bg='#ffebee', padx=30, pady=30)
        frame_principal.pack(fill="both", expand=True)

        # 🔴 ICONO GRANDE
        icono_label = tk.Label(frame_principal, text="⚠️",
                            font=("Arial", 60, "bold"),
                            bg='#ffebee', fg='#b71c1c')
        icono_label.pack(pady=(0, 15))

        # 🔴 TITULO
        titulo_label = tk.Label(frame_principal, text=titulo,
                                font=("Segoe UI", 28, "bold"),
                                bg='#ffebee', fg='#d32f2f')
        titulo_label.pack(pady=(0, 20))

        # MENSAJE
        mensaje_label = tk.Label(frame_principal, text=mensaje,
                                font=("Segoe UI", 18),
                                bg='#ffebee', fg='#333333',
                                justify="center",
                                wraplength=500)
        mensaje_label.pack(pady=(0, 25))

        # 🔴 EFECTO PARPADEO
        parpadeo_activo = True

        def parpadear():
            if not ventana_mensaje.winfo_exists():
                return

            color_actual = icono_label.cget("fg")

            if color_actual == "#b71c1c":
                icono_label.config(fg="#FFFF00")
                titulo_label.config(fg="#FFFF00")
            else:
                icono_label.config(fg="#b71c1c")
                titulo_label.config(fg="#d32f2f")

            ventana_mensaje.after(300, parpadear)  # velocidad del parpadeo

        parpadear()

        # 🔊 Sonido de alerta repetido (Windows)
        try:
            import winsound
            winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
        except:
            pass

        def cerrar_mensaje():
            ventana_mensaje.destroy()
            self.entry.focus()

        # BOTÓN GRANDE
        btn_ok = tk.Button(frame_principal,
                        text="⚠️ ENTENDIDO",
                        command=cerrar_mensaje,
                        font=("Segoe UI", 30, "bold"),
                        bg="#d32f2f",
                        fg="white",
                        padx=40,
                        pady=15,
                        relief="flat",
                        activebackground="#b71c1c")
        btn_ok.pack(pady=10)
        bloqueador.desactivar_bloqueo_teclado()
        bloqueador.activar_bloqueo_teclado_especial()
        btn_ok.focus()

        ventana_mensaje.bind("<Return>", lambda e: cerrar_mensaje())


    # MODIFICAR ESTE MÉTODO EN LA CLASE AppBloqueo
    def imprimir_automatico(self):
        """Imprime automáticamente al completar la meta y prepara nueva caja"""
        
        # ✅ UN SOLO LETRERO - Dura todo el proceso
        letrero = self.mostrar_letrero_seguro("🖨️ IMPRIMIENDO ETIQUETA, ESPERE POR FAVOR...", 0)
        numero_caja_actual = None
        
        def cuenta(seg):
            nonlocal numero_caja_actual
            nonlocal letrero  # ← IMPORTANTE: declarar nonlocal
            
            if seg > 0:
                # Actualizar mensaje del letrero durante la cuenta regresiva
                if letrero:
                    letrero.mostrar_letrero(f"🖨️ IMPRIMIENDO EN {seg} SEGUNDOS...", 0)
                self.root.after(1000, cuenta, seg - 1)
            else:
                # ========== INICIO DEL PROCESO DE IMPRESIÓN ==========
                
                # ✅ Actualizar mensaje
                if letrero:
                    letrero.mostrar_letrero("🖨️ REGISTRANDO CAJA...", 0)
                
                # ✅ REGISTRAR CAJA COMPLETADA
                if self.parte_fija and len(self.codigos) >= self.meta:
                    resultado = self.contador_cajas.registrar_caja_completada(
                        parte_fija=self.parte_fija,
                        total_escaneados=len(self.codigos),
                        usuario='operador',
                        sesion_id=None
                    )
                    
                    if resultado:
                        numero_caja, codigo_identificador = resultado
                        numero_caja_actual = numero_caja
                        
                        # Obtener el ID de la caja recién creada
                        if codigo_identificador:
                            conn = sqlite3.connect(self.sistema_db.db_path)
                            cursor = conn.cursor()
                            cursor.execute('SELECT id FROM contador_cajas WHERE codigo_identificador = ?', 
                                        (codigo_identificador,))
                            caja_id = cursor.fetchone()
                            conn.close()
                            
                            if caja_id:
                                self.caja_id_actual = caja_id[0]
                                
                                # Actualizar todos los códigos escaneados
                                for codigo in self.codigos:
                                    conn = sqlite3.connect(self.sistema_db.db_path)
                                    cursor = conn.cursor()
                                    
                                    cursor.execute('SELECT id FROM escaneos WHERE codigo = ? ORDER BY id DESC LIMIT 1', (codigo,))
                                    escaneo_id = cursor.fetchone()
                                    
                                    if escaneo_id:
                                        cursor.execute('''
                                            UPDATE escaneos 
                                            SET sesion_id = ? 
                                            WHERE id = ?
                                        ''', (self.caja_id_actual, escaneo_id[0]))
                                    
                                    conn.commit()
                                    conn.close()
                                
                                print(f"✅ Caja #{numero_caja} registrada con ID {self.caja_id_actual}")
                                print(f"   📦 {len(self.codigos)} códigos asociados a la caja")
                
                # ✅ Actualizar mensaje
                if letrero:
                    letrero.mostrar_letrero("🖨️ ELIMINANDO SESIÓN...", 0)
                
                # ✅ ELIMINAR SESIÓN GUARDADA
                print("🗑️ Eliminando sesión guardada después de completar caja...")
                eliminar_sesion_guardada()
                
                # ✅ Actualizar mensaje
                if letrero:
                    letrero.mostrar_letrero("🖨️ ENVIANDO A IMPRESORA...", 0)
                
                # ✅ Ejecutar impresión
                imprimir_en_nicelabel(ventana_escaner=self.root)
                
                # ✅ Actualizar mensaje
                if letrero:
                    letrero.mostrar_letrero("🖨️ PREPARANDO NUEVA CAJA...", 0)
                
                # ✅ PREPARAR NUEVA CAJA (misma parte)
                self.preparar_nueva_caja()
                
                # ✅ Ejecutar movimiento de mouse (para cerrar diálogos)
                mover_mouse_y_doble_clic()
                
                # ✅ MANTENER ESTADO "IMPRESION_ACTIVA"
                with open(recurso_absoluto("estado_bloqueo.txt"), "w", encoding="utf-8") as f:
                    f.write("IMPRESION_ACTIVA")
                
                # ✅ FORZAR FOCO EN EL ESCÁNER
                self.entry.focus()
                self.iniciar_parpadeo_escanero()
                
                # ✅ CERRAR LETRERO AL FINALIZAR TODO
                if letrero:
                    letrero.cerrar_letrero()
                    letrero = None
                
                # ✅ Mostrar mensaje de confirmación (breve)
                self.mostrar_letrero_seguro(f"✅ Caja #{numero_caja_actual} completada", 1500)
                
                print(f"✅ Listo para escanear NUEVA CAJA de la misma parte: {self.parte_fija}")
                print(f"📊 Meta: {self.meta} piezas")
        
        # Iniciar cuenta regresiva de 2 segundos (ajusta el tiempo según necesites)
        cuenta(2)


    def preparar_nueva_caja(self):
        """Prepara una nueva caja manteniendo la misma parte fija"""
        print(f"📦 PREPARANDO NUEVA CAJA - Parte: {self.parte_fija}")
        
        # Guardar valores para el mensaje
        meta_actual = self.meta
        parte_actual = self.parte_fija
        
        # Limpiar códigos de la caja anterior
        codigos_anteriores = len(self.codigos)
        self.codigos.clear()
        self.lista.delete(0, tk.END)
        
        # Mantener escáner habilitado para la nueva caja
        self.entry.config(state=tk.NORMAL)
        self.entry.delete(0, tk.END)
        self.entry.focus()
        
        # Mantener parpadeo de escaneo activo
        if self.parte_fija:
            self.iniciar_parpadeo_escanero()
        
        # Actualizar contador a 0 (pero manteniendo la meta)
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, 0)
        
        # ✅ MOUSE PERMANECE DESHABILITADO (no se necesita para nueva caja)
        if hasattr(self, 'mouse_app') and self.mouse_app:
            # Asegurar que el mouse esté deshabilitado
            self.mouse_app.entrada_mouse.config(state="disabled")
            self.mouse_app.detener_parpadeo_mouse()
            # No reiniciar parpadeo del mouse
            print("✅ MOUSE permanece deshabilitado - No se necesita para nueva caja")
        
        # Mostrar mensaje de confirmación (opcional)
        self.mostrar_letrero_seguro(f"✅ Caja completada! Nueva caja lista. Meta: {meta_actual} piezas", 2000)
        
        print(f"✅ Nueva caja preparada - Parte: {parte_actual}, Meta: {meta_actual}")
        print(f"🗑️ Códigos anteriores eliminados: {codigos_anteriores}")
        

    def enfocar_mouse_despues_impresion(self):
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'mouse_app'):
            def enfocar():
                try:
                    self.control_visibilidad.mouse_app.root_mouse.lift()
                    self.control_visibilidad.mouse_app.root_mouse.focus_force()
                    self.control_visibilidad.mouse_app.entrada_mouse.focus()
                    
                    # Pequeña pausa antes de desbloquear
                    self.root.after(900, lambda: bloqueador.desactivar_bloqueo_teclado())
                    self.root.after(900, lambda: bloqueador.activar_bloqueo_teclado_especial())
                    
                except Exception:
                    pass
            
            self.root.after(500, enfocar)
            

    def resetear(self):
        bloqueador.desactivar_bloqueo_mouse()
        bloqueador.desactivar_bloqueo_teclado()
        bloqueador.activar_bloqueo_teclado_especial()
        print("🔄 RESETEANDO SESIÓN PARA NUEVA CAJA (MISMA PARTE)...")
        
        # ✅ MANTENER PARTE FIJA (NO resetear)
        print(f"✅ Manteniendo parte fija: {self.parte_fija}")
        
        # Limpiar solo los códigos escaneados
        codigos_anteriores = len(self.codigos)
        self.codigos.clear()
        self.lista.delete(0, tk.END)
        
        # ✅ IMPORTANTE: Mantener ESCANEO HABILITADO
        self.entry.config(state=tk.NORMAL)
        self.entry.delete(0, tk.END)
        self.entry.focus()
        
        # ✅ MANTENER PARPADEO DE ESCANEO ACTIVO
        if self.parte_fija:
            self.iniciar_parpadeo_escanero()
        
        # Actualizar contador a 0 (pero manteniendo la meta original)
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, 0)
        
        # ✅ NO cambiar estado a "MOUSE_ACTIVO" - mantener "IMPRESION_ACTIVA"
        with open(recurso_absoluto("estado_bloqueo.txt"), "w", encoding="utf-8") as f:
            f.write("IMPRESION_ACTIVA")
        
        # ✅ NO habilitar MOUSE - mantenerlo deshabilitado
        if hasattr(self, 'mouse_app') and self.mouse_app:
            self.mouse_app.entrada_mouse.config(state="disabled")
            self.mouse_app.detener_parpadeo_mouse()
        
        # ✅ Ocultar ventana pequeña (no es necesaria)
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_pequena'):
            self.control_visibilidad.ventana_pequena.ocultar()
        
        print(f"✅ Listo para nueva caja - Parte: {self.parte_fija}, Meta: {self.meta}")
        print(f"🗑️ Códigos anteriores eliminados: {codigos_anteriores}")

    def ocultar_ventana_pequena(self):
        """Oculta la ventana pequeña"""
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_pequena'):
            self.control_visibilidad.ventana_pequena.ocultar()
    
    def mostrar_ventana_pequena(self):
        """Muestra la ventana pequeña"""
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_pequena'):
            self.control_visibilidad.ventana_pequena.mostrar()

# ---------- INICIALIZACIÓN ----------
    def mostrar_estadisticas_cajas(self):
        """Muestra las estadísticas de cajas completadas"""
        try:
            stats = self.contador_cajas.obtener_estadisticas_cajas()
            
            ventana_stats = tk.Toplevel(self.root)
            ventana_stats.title("📊 ESTADÍSTICAS DE CAJAS")
            ventana_stats.geometry("400x300+500+300")
            ventana_stats.configure(bg='#f5f5f5')
            ventana_stats.attributes("-topmost", True)
            
            main_frame = tk.Frame(ventana_stats, bg='#f5f5f5', padx=20, pady=20)
            main_frame.pack(fill="both", expand=True)
            
            # Título
            titulo = tk.Label(main_frame, text="📊 ESTADÍSTICAS DE CAJAS", 
                            font=("Segoe UI", 16, "bold"),
                            bg='#f5f5f5', fg='#2c3e50')
            titulo.pack(pady=(0, 20))
            
            # Estadísticas
            stats_frame = tk.Frame(main_frame, bg='#f5f5f5')
            stats_frame.pack(fill="x", pady=10)
            
            tk.Label(stats_frame, text=f"📦 Total de cajas completadas:", 
                    font=("Segoe UI", 12, "bold"),
                    bg='#f5f5f5', fg='#333333', anchor='w').pack(fill='x')
            tk.Label(stats_frame, text=f"   {stats['total_cajas']} cajas", 
                    font=("Segoe UI", 14),
                    bg='#f5f5f5', fg='#2196F3').pack(fill='x', pady=(0, 10))
            
            tk.Label(stats_frame, text=f"📊 Total de piezas escaneadas:", 
                    font=("Segoe UI", 12, "bold"),
                    bg='#f5f5f5', fg='#333333', anchor='w').pack(fill='x')
            tk.Label(stats_frame, text=f"   {stats['total_piezas']} piezas", 
                    font=("Segoe UI", 14),
                    bg='#f5f5f5', fg='#2196F3').pack(fill='x', pady=(0, 10))
            
            tk.Label(stats_frame, text=f"🔢 Última caja registrada:", 
                    font=("Segoe UI", 12, "bold"),
                    bg='#f5f5f5', fg='#333333', anchor='w').pack(fill='x')
            tk.Label(stats_frame, text=f"   Caja #{stats['ultima_caja']}", 
                    font=("Segoe UI", 14),
                    bg='#f5f5f5', fg='#2196F3').pack(fill='x', pady=(0, 10))
            
            # Botón Cerrar
            btn_cerrar = tk.Button(main_frame, text="Cerrar", 
                                command=ventana_stats.destroy,
                                font=("Segoe UI", 12),
                                bg="#2196F3", fg="white",
                                padx=20, pady=5)
            btn_cerrar.pack(pady=(20, 0))
            
        except Exception as e:
            print(f"❌ Error mostrando estadísticas: {e}")

def establecer_estado_inicial():
    estado_path = recurso_absoluto("estado_bloqueo.txt")
    with open(estado_path, "w", encoding="utf-8") as f:
        f.write("MOUSE_ACTIVO")

if __name__ == "__main__":
    try:
        print("🚀 INICIANDO PROGRAMA...")
        print("=" * 50)
        
        # Configurar logging básico (si no existe)
        import logging
        logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
        global logger
        logger = logging.getLogger(__name__)
        
        # ===== VERIFICAR INSTANCIA ÚNICA CON MUTEX =====
        print("=== VERIFICANDO INSTANCIA ÚNICA (Mutex) ===")
        instance_controller = verificar_instancia_unica()
        
        # Registrar función para cerrar todo al salir
        atexit.register(cerrar_todo_al_salir)
        
        # INICIALIZAR BASE DE DATOS
        print("=== INICIALIZANDO BASE DE DATOS ===")
        sistema_db = SistemaAuditekDB()
        
        # ===== CONTINUAR CON EL RESTO DEL CÓDIGO ORIGINAL =====
        print("=== FASE 1: CONFIGURACIÓN DE NICELABEL ===")
        bloqueador.activar_bloqueo_teclado()
        bloqueador.activar_bloqueo_mouse()
        bloqueador.activar_bloqueo_teclado_especial()
        config_ok = abrir_nicelabel_y_configurar()
        
        if not config_ok:
            bloqueador.desactivar_bloqueo_teclado()
            bloqueador.desactivar_bloqueo_mouse()
            bloqueador.activar_bloqueo_teclado_especial()
            respuesta = messagebox.askyesno(                    
                
                "Configuración de NiceLabel",
                "No se pudo configurar NiceLabel automáticamente.\n\n"
                "¿Deseas continuar igual con la aplicación?\n\n"
                "Sí: Continuar sin NiceLabel\n"
                "No: Salir y configurar manualmente"
            )
            
            if not respuesta:
                print("👋 Usuario decidió salir")
                cerrar_nicelabel()
                instance_controller.release()
                sys.exit(0)
        
        print("=" * 50)
        print("=== FASE 2: INICIANDO APLICACIÓN PRINCIPAL ===")
        establecer_estado_inicial()
        
        # Crear tabla de sesión al inicio
        crear_tabla_sesion_db()
        
        root = tk.Tk()
        root.withdraw()
        
        # Crear letrero temporal global
        global letrero_temporal
        letrero_temporal = LetreroTemporal(root)
        
        control_visibilidad = ControlVisibilidad(root)
        bloqueador_pantalla = BloqueadorPantalla(root)
        
        app_bloqueo = AppBloqueo(root, cantidad=5, control_visibilidad=control_visibilidad)
        mouse_app = MouseApp(root, control_visibilidad=control_visibilidad)
        
        buscador_codigos = BuscadorCodigos(root, app_bloqueo)
        app_bloqueo.buscador_codigos = buscador_codigos
        
        # CREAR TODAS LAS VENTANAS
        print("🔄 Creando ventana blanca...")
        ventana_blanca = VentanaBlanca(root)

        print("🔄 Creando ventana blanca 2...")
        ventana_blanca2 = VentanaBlanca2(root)

        print("🔄 Creando ventana transparente...")
        ventana_transparente = VentanaTransparente(root)

        print("🔄 Creando ventana pequeña...")
        ventana_pequena = VentanaPequena(root)

        print("✅ TODAS las ventanas creadas exitosamente")
        
        # CONEXIÓN BIDIRECCIONAL
        mouse_app.app_bloqueo = app_bloqueo
        app_bloqueo.mouse_app = mouse_app
        
        # CONECTAR TODAS LAS VENTANAS AL CONTROL DE VISIBILIDAD
        control_visibilidad.set_apps(app_bloqueo, mouse_app, bloqueador_pantalla, 
                                   ventana_blanca, ventana_blanca2, ventana_transparente, ventana_pequena)
        app_bloqueo.control_visibilidad = control_visibilidad
        
        # INICIALIZAR CONTADOR EN 0 AL INICIAR EL PROGRAMA
        ventana_blanca.actualizar_contador(0, 0)
        
        root.deiconify()
        
        # Mostrar ventana pequeña después de que se habilite MOUSE
        root.after(8000, ventana_pequena.mostrar)
        
        # Mostrar letrero de inicio
        letrero_temporal.mostrar_letrero("🚀 SISTEMA INICIADO - LISTO EN 7 SEGUNDOS", 3000)
        
        def on_closing():
            """Función que se ejecuta cuando se cierra la ventana principal"""
            print("🔴 Cerrando NiceLabel (ventana principal cerrada)...")
            cerrar_nicelabel()
            instance_controller.release()
            root.destroy()
        
        root.protocol("WM_DELETE_WINDOW", on_closing)
        
        root.mainloop()
        
    except Exception as e:
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()
        cerrar_todo_al_salir()