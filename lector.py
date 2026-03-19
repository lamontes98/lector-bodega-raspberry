import gspread
from oauth2client.service_account import ServiceAccountCredentials
import datetime
import os
import csv
import time
from picamera2 import Picamera2
from openpyxl import Workbook, load_workbook

# ==========================================================
# 1. CONFIGURACIÓN DE RUTAS
# ==========================================================
BASE_DIR = "/home/ingceeas/Documents/lector barras"
JSON_FILE = os.path.join(BASE_DIR, "credenciales.json")
LOCAL_PHOTOS_BASE = os.path.join(BASE_DIR, "fotos_productos")
USB_PATH = "/media/ingceeas/USB_DATOS"
USB_PHOTOS_BASE = os.path.join(USB_PATH, "fotos_bodega")
RUTA_USB_EXCEL = os.path.join(USB_PATH, "respaldo_inventario.xlsx")

SHEET_NAME = "Inventario_Bodega" 

# ==========================================================
# 2. FUNCIONES DE APOYO
# ==========================================================

def conectar_google():
    """Conecta a Google y pone títulos si la hoja está vacía"""
    try:
        scope = ["https://spreadsheets.google.com/feeds", 'https://www.googleapis.com/auth/drive']
        creds = ServiceAccountCredentials.from_json_keyfile_name(JSON_FILE, scope)
        client = gspread.authorize(creds)
        hoja = client.open(SHEET_NAME).sheet1
        
        # Si la celda A1 está vacía, ponemos los títulos
        if not hoja.acell('A1').value:
            titulos = ["Fecha", "Hora", "Codigo", "Nombre_Foto"]
            hoja.insert_row(titulos, 1)
            print("[+] Títulos añadidos a Google Sheets.")
            
        return hoja
    except Exception as e:
        print(f"[-] Error de conexión a la nube: {e}")
        return None

def obtener_carpeta_diaria():
    fecha_hoy = datetime.datetime.now().strftime("%d_%m_%Y")
    ruta_local = os.path.join(LOCAL_PHOTOS_BASE, f"fotos_{fecha_hoy}")
    ruta_usb = os.path.join(USB_PHOTOS_BASE, f"fotos_{fecha_hoy}")
    
    for carpeta in [ruta_local, ruta_usb]:
        if not os.path.exists(carpeta):
            os.makedirs(carpeta, exist_ok=True)
    return ruta_local, ruta_usb

def capturar_foto(nombre_archivo):
    try:
        dir_local, dir_usb = obtener_carpeta_diaria()
        picam2 = Picamera2()
        picam2.start()
        
        ruta_f_local = os.path.join(dir_local, f"{nombre_archivo}.jpg")
        ruta_f_usb = os.path.join(dir_usb, f"{nombre_archivo}.jpg")
        
        picam2.capture_file(ruta_f_local)
        picam2.capture_file(ruta_f_usb)
        
        picam2.stop()
        picam2.close()
        print(f"  -> Foto guardada: {nombre_archivo}.jpg")
        return True
    except Exception as e:
        print(f"  -> [!] Error de cámara: {e}")
        return False

def guardar_en_excel_usb(datos):
    try:
        if not os.path.exists(RUTA_USB_EXCEL):
            wb = Workbook()
            ws = wb.active
            ws.append(["Fecha", "Hora", "Codigo", "Nombre_Foto"])
            wb.save(RUTA_USB_EXCEL)
        
        wb = load_workbook(RUTA_USB_EXCEL)
        ws = wb.active
        ws.append(datos)
        wb.save(RUTA_USB_EXCEL)
        print(f"  -> Registro en Excel USB exitoso.")
        return True
    except Exception as e:
        print(f"  -> [!] ERROR EXCEL USB: {e}")
        return False

# ==========================================================
# 3. FUNCIÓN PRINCIPAL
# ==========================================================

def registrar_producto(codigo, hoja_google):
    ahora = datetime.datetime.now()
    fecha = ahora.strftime('%d/%m/%Y')
    hora = ahora.strftime('%H:%M:%S')
    codigo_txt = str(codigo)
    nombre_archivo_foto = f"{codigo_txt}_{ahora.strftime('%H%M%S')}.jpg"

    print(f"\n[+] Procesando: {codigo_txt}...")

    capturar_foto(nombre_archivo_foto.replace(".jpg", ""))
    datos_registro = [fecha, hora, codigo_txt, nombre_archivo_foto]
    guardar_en_excel_usb(datos_registro)

    if hoja_google:
        try:
            hoja_google.append_row(datos_registro)
            print(f"  -> Sincronizado con Google Sheets.")
        except Exception as e:
            print(f"  -> [!] Error Google: {e}")
    else:
        print("  -> Salteando Google (Sin conexión activa).")

# ==========================================================
# 4. INICIO
# ==========================================================

print("\n" + "="*45)
print("  SISTEMA DE BODEGA - TÍTULOS ACTIVOS")
print("="*45)

hoja = conectar_google()

try:
    while True:
        codigo_leido = input("\nEscanee código de barras: ").strip()
        if codigo_leido:
            registrar_producto(codigo_leido, hoja)
            if hoja is None:
                hoja = conectar_google()
except KeyboardInterrupt:
    print("\n[!] Finalizado.")