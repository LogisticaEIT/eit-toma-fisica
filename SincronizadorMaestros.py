# -*- coding: utf-8 -*-
import os
import sys
import time
import atexit
import openpyxl
import requests
import urllib3

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

class _NullOut:
    encoding = "utf-8"
    def write(self, m): return len(str(m))
    def flush(self): pass
    def close(self): pass

def _blindar_streams():
    for st in (sys.stdout, sys.stderr):
        try:
            if st is not None and not getattr(st, "closed", False):
                st.flush()
        except OSError:
            pass
    sys.stdout = _NullOut()
    sys.stderr = _NullOut()

atexit.register(_blindar_streams)

WEB_APP_URL = "https://script.google.com/macros/s/AKfycbxGk8xG7zUy0vu-OUXwgg_qlUS8lmNlU1bh_CygmJkpieTt2jdfOkknoUjAKKis7EiA5g/exec"
NAC_PATH = r"D:\Bases\MICRO\NAC.xlsx"
PROD_PATH = r"D:\Bases\MICRO\PRODUCTO - PIVOT.xlsm"

def _limpiar_celda(c):
    if c is None:
        return ""
    if isinstance(c, bool):
        return c
    if isinstance(c, int):
        return c
    if isinstance(c, float):
        return 0.0 if c != c else round(c, 4)
    if hasattr(c, "strftime"):
        return c.strftime("%Y-%m-%d")
    return str(c).strip()

_LOG_FILE = r"D:\Bases\ADM LOG\BAT\sync_maestros.log"
def _log(msg):
    line = f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {msg}\n"
    try:
        with open(_LOG_FILE, "a", encoding="utf-8", errors="replace") as f:
            f.write(line)
    except Exception:
        pass
    try:
        sys.stdout.write(line)
        sys.stdout.flush()
    except OSError:
        pass

def enviar_a_nube(payload_data):
    try:
        headers = {"Content-Type": "application/json"}
        response = requests.post(WEB_APP_URL, json=payload_data, headers=headers, verify=False, timeout=300)
        _log("Servidor: " + str(response.text))
        return True
    except Exception as e:
        _log("Error conexion: " + str(e))
        return False

def sincronizar_nac():
    _log("Sincronizando NAC.xlsx...")
    wb = openpyxl.load_workbook(NAC_PATH, data_only=True, read_only=True)
    try:
        ws = wb.active
        datos = [[_limpiar_celda(c) for c in r] for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()
    enviar_a_nube({"tipo": "SYNC_NAC", "registros": datos})

def sincronizar_hojas_producto(hojas_tipos, tamano_lote=5000):
    wb = openpyxl.load_workbook(PROD_PATH, data_only=True, read_only=True)
    try:
        for nombre_hoja, tipo_sync in hojas_tipos:
            _log(f"Sincronizando {nombre_hoja} en bloques seguros de {tamano_lote}...")
            if nombre_hoja not in wb.sheetnames:
                _log(f"Hoja {nombre_hoja} no encontrada.")
                continue
            ws = wb[nombre_hoja]
            datos = [[_limpiar_celda(c) for c in r] for r in ws.iter_rows(values_only=True)]
            total = len(datos)
            for i in range(0, total, tamano_lote):
                lote = datos[i:i + tamano_lote]
                _log(f"Enviando {nombre_hoja} (filas {i} a {i + len(lote)})...")
                enviar_a_nube({
                    "tipo": f"APPEND_{tipo_sync}",
                    "indice_inicio": i,
                    "registros": lote
                })
                time.sleep(3)
            time.sleep(3)
    finally:
        wb.close()

if __name__ == "__main__":
    sincronizar_nac()
    time.sleep(3)
    sincronizar_hojas_producto([("SKU", "SYNC_SKU"), ("SUBSKU", "SYNC_SUBSKU")], 5000)
    _log("Sincronizacion completa y exitosa de todos los maestros.")
