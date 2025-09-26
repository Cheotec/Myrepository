import requests
import openpyxl
import os
from tabulate import tabulate
from openpyxl import Workbook
import datetime

# Rutas de archivos
DOCUMENTOS = r"C:\Users\Asus\OneDrive\Documentos"
API_FILE = r"C:\Users\Asus\OneDrive\Desktop\Curso Python\API.txt"
EXCEL_FILE = os.path.join(DOCUMENTOS, "Inventario_Vlans_IP_Sedes.xlsx")

# Obtener fecha y hora actual para el nombre del archivo
fecha_hora = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
REPORTE_EXCEL = os.path.join(DOCUMENTOS, f"Reporte_Connectivity_Meraki_{fecha_hora}.xlsx")

# Cargar API key
def cargar_api_key():
    try:
        with open(API_FILE, "r") as f:
            return f.read().strip()
    except Exception as e:
        print(f"Error al leer la API key: {e}")
        return None

# Cargar sedes desde Excel
def cargar_sedes_desde_excel():
    sedes = {}
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, values_only=True):
            numero, network_id, sede = row[:3]
            if sede and network_id:
                sedes[sede] = network_id
    except Exception as e:
        print(f"Error al leer el archivo Excel: {e}")
    return sedes

# Obtener destinos de monitoreo de conectividad
def obtener_destinos_conectividad(api_key, network_id):
    url = f"https://api.meraki.com/api/v1/networks/{network_id}/appliance/connectivityMonitoringDestinations"
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Accept": "application/json"
    }
    response = requests.get(url, headers=headers)
    if response.status_code == 200:
        return response.json()
    else:
        print(f"Error {response.status_code}: {response.text}")
        return []

def main():
    api_key = cargar_api_key()
    if not api_key:
        print("No se pudo cargar la API key.")
        return
    sedes = cargar_sedes_desde_excel()
    if not sedes:
        print("No se encontraron sedes en el archivo Excel.")
        return
    # Construir tabla para el nuevo formato
    tabla = []
    for nombre, network_id in sedes.items():
        destinos = obtener_destinos_conectividad(api_key, network_id)
        lista_destinos = destinos.get("destinations", []) if isinstance(destinos, dict) else destinos
        # Tomar solo las primeras 3 IPs
        ips = [d.get("ip", "-") for d in lista_destinos[:3]]
        # Rellenar con vacíos si hay menos de 3
        while len(ips) < 3:
            ips.append("")
        tabla.append([nombre] + ips)
    print(tabulate(tabla, headers=["Sede", "IP Test1", "IP Test2", "IP Test3"], tablefmt="grid", stralign="center"))

    # Exportar a Excel
    wb = Workbook()
    ws = wb.active
    ws.title = "Reporte Connectivity"
    ws.append(["Sede", "IP Test1", "IP Test2", "IP Test3"])
    for fila in tabla:
        ws.append(fila)
    try:
        wb.save(REPORTE_EXCEL)
        print(f"\nReporte exportado correctamente a: {REPORTE_EXCEL}")
    except Exception as e:
        print(f"\nError al exportar el reporte a Excel: {e}")

if __name__ == "__main__":
    main()
