# ==============================================================================
# -*- coding: utf-8 -*-
# Automatización Administración Logística Ventas y Saldos MICRO - Bitrix
# ==============================================================================
import os
import sys
import traceback
import openpyxl
import pandas as pd
import requests
import urllib3

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

WEB_APP_URL = "https://script.google.com/macros/s/AKfycbz3KsRvG0eCxDe3CQCbnXnXUWJ5LxouEV3dN06gL6jcEqQVtYiuQrmb7dlMOuIXYXei/exec"

NAC_PATH = r"D:\Bases\MICRO\NAC.xlsx"
FACTURA_PATH = r"D:\DISCO C\Mis documentos\Termoval 2012\SiGesT\Sistema de Gestión TERMOVAL\FACTURA 2012.xlsm"

BASE_DIR = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else os.getcwd()
LOG_ERROR_PATH = os.path.join(BASE_DIR, "error_log.txt")


def guardar_log_error(contexto, exc):
    tb = traceback.format_exc()
    try:
        with open(LOG_ERROR_PATH, "w", encoding="ascii", errors="backslashreplace") as f:
            f.write(f"Contexto: {contexto}\n")
            f.write(f"Tipo: {type(exc).__name__}\n")
            f.write(f"Detalle: {repr(exc)}\n\n")
            f.write(tb)
    except Exception:
        pass
    print("ERROR:", contexto, "|", type(exc).__name__, "|", repr(exc))
    print("Detalle guardado en:", LOG_ERROR_PATH)


import builtins as _bi, datetime as _dt
_orig_print = _bi.print
def _safe_print(*args, **kwargs):
    msg = " ".join(str(a) for a in args)
    ts = _dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
        with open(r"D:\Bases\ADM LOG\BAT\sync_ventas_bat.log", "a", encoding="utf-8", errors="replace") as _lf:
            _lf.write("[" + ts + "] " + msg + "\n")
    except Exception:
        pass
    try:
        _orig_print(*args, **kwargs)
    except Exception:
        pass
_bi.print = _safe_print
import sys as _s, os as _o
class _NullOut:
    encoding = "utf-8"
    def write(self, m): return len(str(m))
    def flush(self): pass
    def close(self): pass
_o.environ["PYTHONIOENCODING"] = "utf-8"

def enviar_a_servidor(payload):
    try:
        headers = {"Content-Type": "application/json"}
        session = requests.Session()
        response = session.post(
            WEB_APP_URL,
            json=payload,
            headers=headers,
            verify=False,
            timeout=300,
            allow_redirects=True,
        )
        try:
            print("Servidor:", response.text)
        except Exception:
            open(r"D:\\Bases\\ADM LOG\\BAT\\sync_ventas_bat.log","a",encoding="utf-8",errors="replace").write(("Servidor: " + response.text + "\n").encode("utf-8", errors="replace"))
    except Exception as e:
        guardar_log_error("Envío HTTP a Web App", e)


def _fmt_ec_num(val):
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        if pd.isna(val) or not (val == val):
            return 0.0
        return round(float(val), 4)
    s = str(val).strip().replace("$", "").replace("USD", "").replace(" ", "")
    if not s:
        return 0.0
    if "." in s and "," in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) <= 4:
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    try:
        n = float(s)
        return round(n, 4) if (n == n) else 0.0
    except Exception:
        return 0.0

def val_num(v, dec=4):
    if v is None or v == "" or (isinstance(v, float) and pd.isna(v)):
        return 0.0
    if isinstance(v, (int, float)):
        if pd.isna(v) or not (v == v):
            return 0.0
        return round(float(v), dec)
    s = str(v).strip().replace("$", "").replace(" ", "")
    if not s:
        return 0.0
    if "." in s and "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return round(float(s), dec)
    except Exception:
        return 0.0


def val_str(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    return str(v).strip()


def leer_filas_excel(ruta, nombre_hoja=None):
    # Intento 1: pandas con openpyxl
    try:
        hoja = nombre_hoja if nombre_hoja else 0
        df = pd.read_excel(ruta, sheet_name=hoja, engine="openpyxl")
        columnas = [tuple(df.columns)]
        filas = [tuple(x) for x in df.itertuples(index=False, name=None)]
        return columnas + filas
    except Exception as e_pd:
        print("Aviso pandas:", repr(e_pd), "-> intentando openpyxl directo...")

    # Intento 2: openpyxl directo
    wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
    try:
        ws = wb[nombre_hoja] if (nombre_hoja and nombre_hoja in wb.sheetnames) else wb.active
        return list(ws.iter_rows(values_only=True))
    finally:
        wb.close()


def procesar_bodegas_nac():
    print("Leyendo NAC.xlsx para procesar inventario y bodegas...")
    if not os.path.exists(NAC_PATH):
        print("No se encontro el archivo:", NAC_PATH)
        return

    try:
        rows = leer_filas_excel(NAC_PATH)
    except Exception as e:
        guardar_log_error("Lectura de NAC.xlsx", e)
        return

    if not rows or len(rows) <= 1:
        print("El archivo NAC.xlsx esta vacio o sin datos.")
        return

    datos_inventario = []
    datos_uio_matriz = []
    datos_gye = []
    datos_cuenca = []
    datos_uio_norte = []

    # Índices base 0 en NAC.xlsx:
    # A=0 (CODIGO), B=1 (NOMBRE), F=5 (01), G=6 (03), H=7 (04), I=8 (05)
    # L=11 (TOTAL DISPONIBLE), M=12 (PROVEEDOR), X=23 (COSTO TOTAL), Y=24 (UND)
    for row in rows[1:]:
        if not row or row[0] is None or (isinstance(row[0], float) and pd.isna(row[0])):
            continue

        codigo = val_str(row[0])
        if not codigo:
            continue

        nombre = val_str(row[1]) if len(row) > 1 else ""

        cant_01 = val_num(row[5]) if len(row) > 5 else 0
        cant_03 = val_num(row[6]) if len(row) > 6 else 0
        cant_04 = val_num(row[7]) if len(row) > 7 else 0
        cant_05 = val_num(row[8]) if len(row) > 8 else 0

        tot_disp = val_num(row[11], 2) if len(row) > 11 else 0.0
        proveedor = val_str(row[12]) if len(row) > 12 else ""
        costo_unit_raw = _fmt_ec_num(row[22]) if len(row) > 22 else 0.0
        costo_total = round(_fmt_ec_num(row[23]), 2) if len(row) > 23 else 0.0
        costo_unitario = round(costo_unit_raw, 4) if costo_unit_raw > 0 else (round(costo_total / tot_disp, 4) if tot_disp > 0 else 0.0)
        unidad = val_str(row[24]) if len(row) > 24 else ""

        # 1. INVENTARIO ACTUALIZADO (Columnas A:G)
        datos_inventario.append([codigo, nombre, tot_disp, costo_total, costo_unitario, unidad, proveedor])

        # 2-5. BODEGAS (Columnas A:C -> CODIGO, NOMBRE, CANTIDAD)
        datos_uio_matriz.append([codigo, nombre, cant_01])
        datos_gye.append([codigo, nombre, cant_03])
        datos_cuenca.append([codigo, nombre, cant_04])
        datos_uio_norte.append([codigo, nombre, cant_05])

    paquetes = [
        {"tipo": "SYNC_INV_ACTUALIZADO", "registros": datos_inventario},
        {"tipo": "SYNC_UIO_MATRIZ",      "registros": datos_uio_matriz},
        {"tipo": "SYNC_GYE",             "registros": datos_gye},
        {"tipo": "SYNC_CUENCA",          "registros": datos_cuenca},
        {"tipo": "SYNC_UIO_NORTE",       "registros": datos_uio_norte},
    ]

    for p in paquetes:
        print("Enviando", p["tipo"], "filas:", len(p["registros"]))
        enviar_a_servidor(p)


def procesar_ventas_eit():
    print("Leyendo FACTURA 2012.xlsm (Pestana: Ventas EIT) con mapeo A:H...")
    if not os.path.exists(FACTURA_PATH):
        print("No se encontro el archivo:", FACTURA_PATH)
        return

    try:
        rows = leer_filas_excel(FACTURA_PATH, nombre_hoja="Ventas EIT")
    except Exception as e:
        guardar_log_error("Lectura de FACTURA 2012.xlsm", e)
        return

    if not rows or len(rows) <= 1:
        print("El archivo FACTURA 2012.xlsm esta vacio o sin datos.")
        return

    datos_ventas = []

    # Índices base 0 en FACTURA 2012.xlsm:
    # A=0 (NUMFAC), B=1 (EMISION), C=2 (CODVEN), D=3 (NOMCLI), E=4 (BASE_A), F=5 (IMP_IVA), G=6 (TOT_FAC)
    for r in rows[1:]:
        if not r or r[0] is None or (isinstance(r[0], float) and pd.isna(r[0])):
            continue

        numfac = val_str(r[0])
        if not numfac:
            continue

        emision = r[1].strftime("%Y-%m-%d") if hasattr(r[1], "strftime") else val_str(r[1])
        ven = val_str(r[2]) if len(r) > 2 else ""
        cliente = val_str(r[3]) if len(r) > 3 else ""
        con_iva = val_num(r[4]) if len(r) > 4 else 0
        excentas = 0
        iva = val_num(r[5]) if len(r) > 5 else 0
        total = val_num(r[6]) if len(r) > 6 else 0

        # Columnas A:H -> No. FACT, FECHA, VEN, CLIENTE, CON IVA, EXCENTAS (0), IVA, TOTAL
        datos_ventas.append([
            numfac,
            emision,
            ven,
            cliente,
            con_iva,
            excentas,
            iva,
            total,
        ])

    payload = {
        "tipo": "SYNC_VENTAS",
        "registros": datos_ventas,
    }
    print("Enviando SYNC_VENTAS registros:", len(datos_ventas))
    enviar_a_servidor(payload)


if __name__ == "__main__":
    if os.path.exists(LOG_ERROR_PATH):
        try:
            os.remove(LOG_ERROR_PATH)
        except Exception:
            pass
    print("=== INICIANDO ADMIN LOG APP ===")
    procesar_bodegas_nac()
    procesar_ventas_eit()
    print("=== PROCESO FINALIZADO ===")