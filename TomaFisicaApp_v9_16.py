import threading
import pathlib as _pl
# ==============================================================================
# MÓDULO DE CUSTODIOS & TOMA FÍSICA: TomaFisicaApp.py (V9 gPro - ABCXYZ Producción)
# ==============================================================================
# cd /d "C:\Users\hp\TomaFisica_Oficial_GitHub" && python -m streamlit run streamlit_app.py
# ==============================================================================
# -*- coding: utf-8 -*-




import os
import json
import io
import csv
import time
import math
import html
import random
import urllib.parse
import urllib3
from datetime import date, datetime, timezone, timedelta
TZ_EC = timezone(timedelta(hours=-5))
def ahora_ec(): return datetime.now(TZ_EC).replace(tzinfo=None)
try:
    import openpyxl
except ImportError:
    openpyxl = None
try:
    from openpyxl.styles import Font, PatternFill, Alignment
except ImportError:
    Font = PatternFill = Alignment = None
import re
import requests
_GS_SESSION = requests.Session()

import streamlit as st
import streamlit.components.v1 as components
import pandas as pd

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

st.set_page_config(
page_title="Toma Física & Muestreo ABCXYZ V9 gPro",
    layout="wide",
    initial_sidebar_state="expanded",
)
_ = st.caption(f"Archivo: {__file__}")


st.markdown("""
<style>
div[data-testid="stToast"] {
  position: fixed !important;
  top: 36% !important;
  left: 50% !important;
  transform: translate(-50%, -50%) !important;
  min-width: 340px !important;
  max-width: 90vw !important;
  padding: 20px 26px !important;
  font-size: 1.25rem !important;
  font-weight: 800 !important;
  z-index: 999999 !important;
  border: 2px solid #34d399 !important;
}
.tx-wait-modal {
  position: fixed;
  inset: 0;
  background: rgba(2, 6, 23, 0.72);
  display: flex;
  align-items: center;
  justify-content: center;
  z-index: 999998;
}
.tx-wait-box {
  background: #0f172a;
  color: #f8fafc;
  border: 3px solid #38bdf8;
  border-radius: 16px;
  padding: 28px 34px;
  font-size: 1.45rem;
  font-weight: 900;
  text-align: center;
  max-width: 90vw;
  box-shadow: 0 20px 50px rgba(0,0,0,0.55);
}
</style>
""", unsafe_allow_html=True)
st.markdown("""
<style>
/* Scrollbars visibles en panel izquierdo y derecho */
section[data-testid="stSidebar"] ::-webkit-scrollbar,
div[data-testid="stAppViewContainer"] ::-webkit-scrollbar {
    width: 32px !important;
    height: 32px !important;
}
section[data-testid="stSidebar"] ::-webkit-scrollbar-track,
div[data-testid="stAppViewContainer"] ::-webkit-scrollbar-track {
    background: rgba(255, 106, 26, 0.22) !important;
    border-radius: 6px;
}
section[data-testid="stSidebar"] ::-webkit-scrollbar-thumb,
div[data-testid="stAppViewContainer"] ::-webkit-scrollbar-thumb {
    background: #FF6A1A !important;
    border-radius: 6px;
    border: 2px solid #7C2D12 !important;
}
section[data-testid="stSidebar"] ::-webkit-scrollbar-thumb:hover,
div[data-testid="stAppViewContainer"] ::-webkit-scrollbar-thumb:hover {
    background: #FF8C42 !important;
}
/* Contraste para contenedores de graficos */
[data-testid="stVegaLiteChart"], [data-testid="stPlotlyChart"], .js-plotly-plot {
    border-radius: 8px;
}
section[data-testid="stSidebar"], section[data-testid="stSidebar"] *, div[data-testid="stAppViewContainer"], div[data-testid="stAppViewContainer"] * {
    scrollbar-width: thick !important;
    scrollbar-color: #FF6A1A rgba(124, 45, 18, 0.25) !important;
}
</style>
""", unsafe_allow_html=True)
st.markdown("""<style>
html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"], .main, .block-container, [data-testid="stHeader"] {
    background-color: #0b1120 !important;
    color: #f8fafc !important;
}
[data-testid="stSidebar"], [data-testid="stSidebar"] > div {
    background-color: #111827 !important;
    border-right: 1px solid #1e293b !important;
}
[data-testid="stExpander"], [data-testid="stExpander"] details, [data-testid="stExpander"] summary, [data-testid="stExpander"] summary *, [data-testid="stExpanderDetails"] {
    background-color: #1e293b !important;
    color: #f8fafc !important;
}
[data-testid="stSidebar"] label, [data-testid="stSidebar"] p, [data-testid="stSidebar"] span, [data-testid="stSidebar"] div,
.stApp label, .stApp p, .stApp span, .stApp h1, .stApp h2, .stApp h3, [data-testid="stWidgetLabel"] * {
    color: #f8fafc !important;
    opacity: 1 !important;
}
[data-testid="stDateInput"] input, [data-testid="stDateInput"] div, [data-testid="stDateInput"] span {
    background-color: #1e293b !important;
    color: #ffffff !important;
    border-color: #475569 !important;
    opacity: 1 !important;
    font-weight: 700 !important;
}
.stApp input, .stApp textarea, [data-baseweb="select"] > div, [data-baseweb="input"] > div {
    background-color: #ffffff !important;
    color: #0f172a !important;
    border: 1.5px solid #2563eb !important;
    font-weight: 700 !important;
}
[data-baseweb="select"] * { color: #0f172a !important; }
[data-testid="stSidebar"] [data-baseweb="select"] > div {
    background-color: #1e293b !important;
    color: #1e3a8a !important;
    border-color: #f59e0b !important;
}
[data-testid="stSidebar"] [data-baseweb="select"] * { color: #1e3a8a !important; }
::placeholder { color: #475569 !important; opacity: 1 !important; }
[data-testid="stAlert"], [data-testid="stNotification"] {
    background-color: #1e293b !important;
    border: 1px solid #f59e0b !important;
    color: #1e3a8a !important;
}
[data-testid="stAlert"] *, [data-testid="stNotification"] * { color: #1e3a8a !important; opacity: 1 !important; -webkit-text-fill-color: #1e3a8a !important; }
.stButton > button, .stDownloadButton > button, button[kind="primary"], button[kind="secondary"] {
    background: linear-gradient(135deg, #c2410c 0%, #ea580c 100%) !important;
    color: #ffffff !important;
    border: 1px solid #fdba74 !important;
    font-weight: 700 !important;
    opacity: 1 !important;
    -webkit-text-fill-color: #ffffff !important;
}
.stButton > button *, .stDownloadButton > button *, button[kind="primary"] *, button[kind="secondary"] * {
    color: #ffffff !important;
    opacity: 1 !important;
    -webkit-text-fill-color: #ffffff !important;
}
[data-testid="stExpander"] summary { background-color: #1e293b !important; color: #f8fafc !important; border-radius: 8px !important; }
[data-testid="stExpander"] summary * { color: #f8fafc !important; -webkit-text-fill-color: #f8fafc !important; }
.main-title {
    background: #111827 !important;
    color: #ffffff !important;
    padding: 14px 18px;
    border-radius: 10px;
    font-size: 20px !important;
    font-weight: 800;
    border-bottom: 4px solid #f97316;
    margin-bottom: 8px;
}
.card-box, .chart-card {
    background: #111827 !important;
    border: 1px solid #334155 !important;
    border-radius: 10px;
    padding: 14px;
    margin-bottom: 12px;
    color: #f8fafc !important;
}
table.tf-table { width: 100%; border-collapse: collapse; background: #111827 !important; }
table.tf-table thead th {
    background-color: #0f172a !important;
    color: #ffffff !important;
    padding: 8px 10px !important;
    border: 1px solid #334155 !important;
}
table.tf-table tbody td {
    padding: 7px 10px !important;
    border: 1px solid #334155 !important;
    color: #f8fafc !important;
    background-color: #162033 !important;
}
.btn-celeste, .btn-celeste *, button[style*='#38bdf8'], button[style*='#7dd3fc'], button[style*='#bae6fd'], button[style*='#0ea5e9'], button[style*='skyblue'], button[style*='lightskyblue'] { color: #1e3a8a !important; -webkit-text-fill-color: #1e3a8a !important; font-weight: 800 !important; }
@media (max-width: 768px) { .block-container { padding-left: 0.75rem !important; padding-right: 0.75rem !important; } table.tf-table th, table.tf-table td { font-size: 12px !important; padding: 6px 6px !important; } }
</style>""", unsafe_allow_html=True)


st.markdown(
    """

""",
    unsafe_allow_html=True,
)

components.html(
    """
    <script>
    try {
      window.parent.document.documentElement.setAttribute("translate", "no");
      window.parent.document.documentElement.classList.add("notranslate");
      window.parent.document.body.setAttribute("translate", "no");
      window.parent.document.body.classList.add("notranslate");
    } catch (e) {}
    </script>
    """,
    height=0,
)

RUTA_SCRIPT = os.path.abspath(__file__)
BASE_DIR = os.path.dirname(RUTA_SCRIPT)
st.session_state["errores_ui"] = []
st.session_state.setdefault("cap_v", 0)
st.session_state.setdefault("mem_regs", [])
st.session_state.setdefault("pin_reverso_act", "7031")
st.session_state.setdefault("cola_etiquetas", [])
st.session_state.setdefault("cod_label_act", "LBL-EIT-A4")
st.session_state.setdefault("fuente_gs_url", "https://docs.google.com/spreadsheets/d/18wP5AIAaJU1zSMu5GSza7wOmMyZwpYWd1CxlFwBeW5M/gviz/tq?tqx=out:csv&sheet=NAC_Maestro")
st.session_state.setdefault("sku_pend_scan", "")
st.session_state.setdefault("scan_confirmado_cant", False)
st.session_state.setdefault("ultimo_disparo_ts", 0.0)
st.session_state.setdefault("ultimo_disparo_firma", "")
st.session_state.setdefault("ultimo_tx_resumen", "")
st.session_state.setdefault("ultima_q_valida", 1)
st.session_state.setdefault("lote_dia_idx", 1)
st.session_state.setdefault("tamano_lote_dia", 100)
st.session_state.setdefault("filtro_abcxyz_act", "TODOS")


def norm_mayus_limpio(v):
    return " ".join(str(v or "").strip().upper().split())


def normalizar_pin_4d(pin_val, defecto="7031"):
    digs = "".join(ch for ch in str(pin_val or "") if ch.isdigit())
    if not digs:
        digs = "".join(ch for ch in str(defecto or "7031") if ch.isdigit()) or "7031"
    return digs[:4].zfill(4)


def generar_pin_aleatorio_4d():
    return f"{random.randint(0, 9999):04d}"


def fmt_miles_comas(val, dec=2):
    n = float(val or 0.0)
    if not math.isfinite(n):
        n = 0.0
    signo = "-" if n < 0 else ""
    abs_n = abs(n)
    parte_ent = int(math.floor(abs_n))
    s_ent = f"{parte_ent:,}".replace(",", ".")
    if dec <= 0:
        return f"{signo}{s_ent}"
    factor = 10 ** dec
    parte_dec = int(round((abs_n - parte_ent) * factor))
    if parte_dec >= factor:
        parte_ent += 1
        parte_dec = 0
        s_ent = f"{parte_ent:,}".replace(",", ".")
    s_dec = f"{parte_dec:0{dec}d}"
    return f"{signo}{s_ent},{s_dec}"


def fmt_moneda_ec(val, dec=2):
    return f"USD {fmt_miles_comas(val, dec=dec)}"


def resolver_ruta(win_path, rel_name):
    if os.path.exists(win_path):
        return win_path
    rel_p = os.path.join(BASE_DIR, rel_name)
    if os.path.exists(rel_p):
        return rel_p
    return win_path


def fecha_arch(path):
    if path and os.path.exists(path):
        try:
            return datetime.fromtimestamp(os.path.getmtime(path)).strftime("%Y-%m-%d %H:%M:%S")
        except Exception:
            return "No accesible"
    return "No encontrado"


pivot_path = None
nac_path = None
json_path = resolver_ruta("toma_fisica_registros.json", "toma_fisica_registros.json")
enviados_path = resolver_ruta("tx_enviados_gs.json", "tx_enviados_gs.json")
logs_path = resolver_ruta("toma_fisica_logs.json", "toma_fisica_logs.json")
WEB_APP_URL = "https://script.google.com/macros/s/AKfycbxGk8xG7zUy0vu-OUXwgg_qlUS8lmNlU1bh_CygmJkpieTt2jdfOkknoUjAKKis7EiA5g/exec"
PESTANA_LOGS_GS = "Logs_UI"

BODEGAS_OFICIALES = ["01", "03", "04", "05", "3V", "5V"]
MAPEO_BOD_COL = {"01": 5, "03": 6, "04": 7, "05": 8, "3V": 9, "5V": 10}
IDX_TOTAL_NAC = 11
IDX_COL_V = 21
IDX_COL_W = 22
MAX_COSTO_UNIT = 25000.0

CUSTODIO_BOD = {
    
    "jlogistica.eit@gmail.com": BODEGAS_OFICIALES,
    "san14mej@gmail.com": ["01"],
    "bodegagye2026@gmail.com": ["03", "3V"],
    "bodegauio.eit@gmail.com": ["05", "5V"],
    "ingenieria1@ecuatorianaindustrial.com": ["05", "5V"],
    "asesorcomercial6@ecuatorianaindustrial.com": ["05", "5V"],
    "asesorcomercial4@ecuatorianaindustrial.com": ["05", "5V"],
    "asesorcomercial3@ecuatorianaindustrial.com": ["05", "5V"],
    "mensajeriauio1@ecuatorianaindustrial.com": ["05", "5V"],
}

COLS_REP = [
    "Periodo", "ID_Tx", "Timestamp", "Correo_Usuario", "Ciudad", "Bodega",
    "Ubicacion", "COD_SKU", "ABCXYZ", "Q", "BOD/SKU", "Motivo", "Estado_Reverso",
    "LINEA DE INVENTARIO", "PROVEEDOR", "ALTERNO", "DESCRIPCIÓN", "UNIDAD",
    "DIFERENCIA", "ESTADO", "Estado_Auditoria", "COSTO UNITARIO", "COSTO TOTAL", "COSTO DIF", "QSA_Teorico",
]

COLS_LOG_UI = ["Timestamp", "Usuario", "Error_UI", "Enviado_GS"]


# === CANON_ESTADOS_V9_14_D ===
MAPA_ESTADOS = {
    "CONTADO": "CONTADO",
    "CUADRADO (OK)": "CONCILIADO",
    "CUADRADO OK": "CONCILIADO",
    "OK": "CONCILIADO",
    "CONCILIADO": "CONCILIADO",
    "AUDITADO": "AUDITADO",
    "APROBADO": "APROBADO",
    "AUTORIZADO": "AUTORIZADO",
    "SOBRANTE": "SOBRANTE/FALTANTE",
    "FALTANTE": "SOBRANTE/FALTANTE",
    "DIFERENCIA": "SOBRANTE/FALTANTE",
    "SOBRANTE/FALTANTE": "SOBRANTE/FALTANTE",
    "POR AUDITAR": "AUDITADO",
    "SOBRANTES": "SOBRANTE/FALTANTE",
    "FALTANTES": "SOBRANTE/FALTANTE",
    "CONTABILIZADO": "CONTABILIZADO",
}
def _limpiar_token(val):
    s = re.sub(r"\s+", " ", str(val or "").strip().upper())
    return s.replace("CONTABILIKZADO", "CONTABILIZADO")
def resolver_precedencia_estado(estado_r="", tm_micro="", tx_contab="", lote_id="", estado_actual=""):
    tx = _limpiar_token(tx_contab); r_raw = _limpiar_token(estado_r); w_raw = _limpiar_token(tm_micro); prev_raw = _limpiar_token(estado_actual)
    r_canon = MAPA_ESTADOS.get(r_raw); w_canon = MAPA_ESTADOS.get(w_raw); prev_canon = MAPA_ESTADOS.get(prev_raw)
    if tx or r_canon == "CONTABILIZADO" or w_canon == "CONTABILIZADO" or prev_canon == "CONTABILIZADO":
        return "CONTABILIZADO", ("CONTABILIZADO" if tx else (w_canon or "CONTABILIZADO")), True
    if r_canon == "AUTORIZADO" or w_canon == "AUTORIZADO":
        bloqueo = w_raw.startswith("REVISAR_")
        return ("AUDITADO" if bloqueo else "AUTORIZADO"), (w_raw if bloqueo else ("AUTORIZADO" if lote_id else (w_raw or "AUTORIZADO"))), (not bloqueo)
    if r_canon in ("CONCILIADO", "APROBADO", "AUDITADO"):
        bloqueo = w_raw.startswith("REVISAR_")
        if bloqueo and r_canon == "CONCILIADO": return "AUDITADO", w_raw, False
        return r_canon, (w_raw or ("OK" if r_canon == "CONCILIADO" else r_canon)), (r_canon in ("CONCILIADO", "APROBADO") and not bloqueo)
    if r_canon == "SOBRANTE/FALTANTE" or w_raw.startswith("REVISAR_"):
        return "SOBRANTE/FALTANTE", (w_raw if w_raw.startswith("REVISAR_") else (w_raw or "EN_REVISION")), False
    return "CONTADO", (w_raw or "CONTADO"), False


def norm_bod(v):
    if v is None:
        return ""
    s = str(v).strip().lstrip("'").replace(".0", "")
    return s.zfill(2) if s.isdigit() else s.upper()


def num_es(v, max_abs=None):
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        val = float(v)
        if not math.isfinite(val):
            return 0.0
        if max_abs is not None and abs(val) > max_abs:
            return 0.0
        return val
    s = str(v).strip().replace("USD", "").replace("$", "").replace(" ", "")
    if not s or s.startswith("#") or s.upper() in ["NAN", "NONE", "NULL", "ERROR", "ERR"]:
        return 0.0
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        partes = s.split(",")
        if len(partes) == 2 and len(partes[1]) == 3 and partes[0].lstrip("-").isdigit():
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")
    elif "." in s:
        partes = s.split(".")
        if len(partes) == 2 and len(partes[1]) == 3 and partes[0].lstrip("-").isdigit():
            s = s.replace(".", "")
    try:
        val = float(s)
        if not math.isfinite(val):
            return 0.0
        if max_abs is not None and abs(val) > max_abs:
            return 0.0
        return val
    except Exception:
        return 0.0


def limpiar_costo_unit(v):
    c = num_es(v, max_abs=MAX_COSTO_UNIT)
    return round(c, 4) if c > 0 else 0.0


def norm_est(v):
    s = str(v or "").strip().upper()
    if s in ["SOB", "SOBRANTE"]:
        return "SOBRANTE"
    if s in ["FAL", "FALTANTE"]:
        return "FALTANTE"
    if s in ["PENDIENTE_REVERSO", "PENDIENTE_APROBACION"]:
        return "PENDIENTE_REVERSO"
    if s in ["REVERSO_RECHAZADO", "RECHAZADO"]:
        return "REVERSO_RECHAZADO"
    if s in ["OK", "CUADRADO", "CUADRADO (OK)", "DE ACUERDO"]:
        return "CUADRADO (OK)"
    return s or "CUADRADO (OK)"


def norm_estado_rev(v, q_val=0.0):
    s = str(v or "").strip().upper()
    if s in ["PENDIENTE_APROBACION", "PENDIENTE", "APROBADO", "RECHAZADO", "NO_APLICA"]:
        return s
    if float(q_val or 0.0) < 0:
        return "PENDIENTE_APROBACION"
    return "NO_APLICA"


def es_computable_en_consolidado(reg):
    q_v = num_es(reg.get("Q", 0), max_abs=1e12)
    est_rev = norm_estado_rev(reg.get("Estado_Reverso", ""), q_v)
    if q_v < 0 and est_rev != "APROBADO":
        return False
    return True


def calcular_dif_estado_costo(q_acum, st_teo, q_actual, c_unit, est_rev="NO_APLICA"):
    c_u = limpiar_costo_unit(c_unit)
    est_r = norm_estado_rev(est_rev, q_actual)
    if float(q_actual) < 0 and est_r == "PENDIENTE_APROBACION":
        return 0.0, "PENDIENTE_REVERSO", 0.0, 0.0, c_u
    if float(q_actual) < 0 and est_r == "RECHAZADO":
        return 0.0, "REVERSO_RECHAZADO", 0.0, 0.0, c_u
    dif_fisica = round(float(q_acum) - float(st_teo), 4)
    if dif_fisica > 0:
        estado = "SOBRANTE"
        signo_costo = 1.0
    elif dif_fisica < 0:
        estado = "FALTANTE"
        signo_costo = -1.0
    else:
        estado = "CUADRADO (OK)"
        signo_costo = 0.0
    costo_total = round(c_u * float(q_actual), 2)
    costo_dif = round(c_u * abs(dif_fisica) * signo_costo, 2)
    return dif_fisica, estado, costo_total, costo_dif, c_u


def fmt_txt(v):
    s = norm_mayus_limpio(v)
    return f"'{s}" if s and not s.startswith("'") else s


# ==============================================================================
# LÓGICA DE CLASIFICACIÓN ABCXYZ (INVENTARIO + FACTURACIÓN) & LOTES DIARIOS
# ==============================================================================
def _extraer_metrica_facturacion(info_art, saldo_bod, c_unit):
    for k, v in info_art.items():
        ku = norm_mayus_limpio(k)
        if any(t in ku for t in ["FACT", "VENTA", "VTA", "DEMANDA", "ROTACION", "ROTACIÓN", "INGRESO", "MONTO_VTA", "VALOR_VTA"]):
            val = num_es(v, max_abs=1e13)
            if val > 0:
                return val
    return round(max(float(saldo_bod or 0.0), 0.0) * max(float(c_unit or 0.0), 0.01), 4)


def _extraer_variabilidad_xyz(info_art, saldo_bod, fact_val):
    for k, v in info_art.items():
        ku = norm_mayus_limpio(k)
        if ku in ["XYZ", "CLASE_XYZ", "SEG_XYZ", "VARIABILIDAD", "CV", "COEF_VAR"]:
            s_v = norm_mayus_limpio(v)
            if s_v.startswith("X"):
                return "X", 0.15
            if s_v.startswith("Y"):
                return "Y", 0.35
            if s_v.startswith("Z"):
                return "Z", 0.70
            cv_num = num_es(v, max_abs=10.0)
            if cv_num > 0:
                if cv_num <= 0.25:
                    return "X", cv_num
                if cv_num <= 0.50:
                    return "Y", cv_num
                return "Z", cv_num
    # Estimación determinística por SKU si no hay columna explícita de variabilidad
    if fact_val > 0 and saldo_bod > 0:
        ratio = min(1.0, (saldo_bod / max(fact_val, 1.0)) * 10.0)
    else:
        ratio = 0.5
    if ratio <= 0.25:
        return "X", round(ratio, 3)
    if ratio <= 0.55:
        return "Y", round(ratio, 3)
    return "Z", round(ratio, 3)


def _resolver_prov_sku(row_n, info):
    for cand in ((row_n[12] if (row_n and len(row_n)>12) else ""), (row_n[5] if (row_n and len(row_n)>5) else ""), (row_n[6] if (row_n and len(row_n)>6) else ""), info.get("PROVEEDOR",""), info.get("PROVEE",""), info.get("PROV",""), info.get("FABRICANTE",""), info.get("MARCA","")):
        v=norm_mayus_limpio(cand)
        if v and v not in ("NONE","NAN","0","NULL"):
            return v
    return ""

def _leer_per_cfg():
    def_ini, def_fin = "2026-12-01", "2026-12-31"
    try:
        pf=os.path.join(BASE_DIR,"periodo_estado.json")
        if os.path.exists(pf):
            d=json.load(open(pf,encoding="utf-8"))
            return bool(d.get("per_abierto",False)), str(d.get("f_ini",def_ini) or def_ini), str(d.get("f_fin",def_fin) or def_fin)
    except Exception:
        pass
    return False, def_ini, def_fin

def _leer_per_abierto():
    return _leer_per_cfg()[0]

def _guardar_per_abierto(val, f_ini_str=None, f_fin_str=None):
    try:
        pf=os.path.join(BASE_DIR,"periodo_estado.json")
        _, cur_ini, cur_fin = _leer_per_cfg()
        json.dump({"per_abierto":bool(val), "f_ini": f_ini_str or cur_ini, "f_fin": f_fin_str or cur_fin},open(pf,"w",encoding="utf-8"))
    except Exception:
        pass

MODOS_CONTEO = ["Control Mensual de Inventario (Muestreo)", "Toma Física Completa", "Auditoria Inventario Final"]

def _leer_modo_cfg():
    def_m = MODOS_CONTEO[0]
    try:
        pf=os.path.join(BASE_DIR,"periodo_estado.json")
        if os.path.exists(pf):
            d=json.load(open(pf,encoding="utf-8"))
            m=str(d.get("modo_proc","") or "").strip()
            if m in MODOS_CONTEO:
                return m
    except Exception:
        pass
    return def_m

def _guardar_modo_proc(modo_str):
    if modo_str not in MODOS_CONTEO:
        return
    try:
        pf=os.path.join(BASE_DIR,"periodo_estado.json")
        per_ab, cur_ini, cur_fin = _leer_per_cfg()
        cur_m = _leer_modo_cfg()
        data = {}
        if os.path.exists(pf):
            data = json.load(open(pf,encoding="utf-8"))
        data.update({"per_abierto": bool(per_ab), "f_ini": cur_ini, "f_fin": cur_fin, "modo_proc": modo_str or cur_m})
        json.dump(data, open(pf,"w",encoding="utf-8"))
    except Exception:
        pass

def calcular_clasificacion_abcxyz(skus_lista, nac_rows, dict_maestro, bod, muestreo=True):
    """Calcula clasificación ABCXYZ combinando valor de inventario/facturación y variabilidad."""
    if not skus_lista:
        return {}
    bod_n = norm_bod(bod)
    idx_b = resolver_col_bodega(nac_rows, bod_n)
    nac_map = {}
    if nac_rows and len(nac_rows) > 1:
        for row in nac_rows[1:]:
            if row and row[0]:
                sv = norm_mayus_limpio(row[0])
                if sv and sv not in nac_map:
                    nac_map[sv] = row

    items = []
    for sv in skus_lista:
        info = dict_maestro.get(sv, {})
        row_n = nac_map.get(sv)
        saldo_b = num_es(row_n[idx_b], max_abs=1e12) if (row_n and idx_b < len(row_n)) else 0.0
        c_u = resolver_costo_cascada(row_n, info, tope_costo=MAX_COSTO_UNIT)
        if c_u <= 0:
            c_u = next(
                (limpiar_costo_unit(v) for k, v in info.items() if any(t in k.upper() for t in ["COSTO", "PRECIO", "VAL_UNIT"]) and limpiar_costo_unit(v) > 0),
                0.0,
            )
        val_inv = max(saldo_b, 0.0) * max(c_u, 0.0)
        val_fact = _extraer_metrica_facturacion(info, saldo_b, c_u)
        score = (val_fact * 0.65) + (val_inv * 0.35)
        xyz_let, cv_val = _extraer_variabilidad_xyz(info, saldo_b, val_fact)
        prov_s = _resolver_prov_sku(row_n, info)
        items.append({
            "sku": sv,
            "score": score,
            "val_fact": val_fact,
            "val_inv": val_inv,
            "saldo_bod": saldo_b,
            "costo_u": c_u,
            "xyz": xyz_let,
            "cv": cv_val,
        })

    items.sort(key=lambda x: (-x["score"], x["sku"]))
    total_score = sum(x["score"] for x in items)
    acum = 0.0
    resultado = {}
    n_tot = max(len(items), 1)
    for idx, it in enumerate(items):
        if total_score > 0:
            acum += it["score"]
            pct_acum = (acum / total_score) * 100.0
        else:
            pct_acum = ((idx + 1) / n_tot) * 100.0

        if pct_acum <= 80.0:
            abc_let = "A"
        elif pct_acum <= 95.0:
            abc_let = "B"
        else:
            abc_let = "C"

        seg = f"{abc_let}{it['xyz']}"
        resultado[it["sku"]] = {
            "ABC": abc_let,
            "XYZ": it["xyz"],
            "ABCXYZ": seg,
            "Score": round(it["score"], 2),
            "Facturacion_Ref": round(it["val_fact"], 2),
            "Valor_Inv_Bod": round(it["val_inv"], 2),
            "Saldo_Bod": it["saldo_bod"],
            "Costo_Unit": it["costo_u"],
            "CV": it["cv"],
            "Proveedor": prov_s,
            "PROVEEDOR": prov_s,
            "Pct_Acum": round(pct_acum, 1),
        }
    return resultado


def _sku_es_auditado(sku_val, aud_set):
    s_n = norm_mayus_limpio(sku_val)
    if not s_n: return False
    s_sp = s_n.split('-', 1)[1].strip() if '-' in s_n else s_n
    for x in aud_set:
        x_n = norm_mayus_limpio(x)
        if not x_n: continue
        x_sp = x_n.split('-', 1)[1].strip() if '-' in x_n else x_n
        if s_n == x_n or s_sp == x_n or s_n == x_sp or (s_sp and s_sp == x_sp): return True
    return False

def construir_dataframe_abcxyz(skus_lista, desc_map, mapa_abcxyz, ya_aud):
    ya_aud_raw = set(ya_aud) if ya_aud else set()
    ya_aud_norm = {norm_mayus_limpio(x) for x in ya_aud_raw if x}
    filas = []
    for i, sv in enumerate(skus_lista, start=1):
        dt_s = mapa_abcxyz.get(sv, {})
        bod_s = norm_mayus_limpio(dt_s.get("Bodega", dt_s.get("BODEGA", "")))
        sv_norm = norm_mayus_limpio(sv)
        clave_bod_sku = f"{bod_s}|{sv_norm}" if bod_s else sv_norm
        es_auditado = (sv in ya_aud_raw) or (sv_norm in ya_aud_norm) or (clave_bod_sku in ya_aud_norm)
        filas.append({
            "Orden": i,
            "COD_SKU": sv,
            "ABCXYZ": dt_s.get("ABCXYZ", "CZ"),
            "ABC": dt_s.get("ABC", "C"),
            "XYZ": dt_s.get("XYZ", "Z"),
            "Estado_Conteo": "AUDITADO" if es_auditado else "PENDIENTE",
            "Saldo_Bod": dt_s.get("Saldo_Bod", 0.0),
            "Costo_Unit": dt_s.get("Costo_Unit", 0.0),
            "Facturacion_Ref": dt_s.get("Facturacion_Ref", 0.0),
            "Valor_Inv_Bod": dt_s.get("Valor_Inv_Bod", 0.0),
            "Proveedor": dt_s.get("Proveedor", dt_s.get("PROVEEDOR", "")),
            "Score": dt_s.get("Score", 0.0),
            "DESCRIPCIÓN": desc_map.get(sv, ""),
        })
    return pd.DataFrame(filas)


# ==============================================================================
# CÓDIGO DE BARRAS CODE 128B (SVG VECTORIAL CENTRADO) PARA ETIQUETAS A4
# ==============================================================================
_CODE128_PATTERNS = [
    "212222", "222122", "222221", "121223", "121322", "131222", "122213", "122312", "132212", "221213",
    "221312", "231212", "112232", "122132", "122231", "113222", "123122", "123221", "223211", "221132",
    "221231", "213212", "223112", "312131", "311222", "321122", "321221", "312212", "322112", "322211",
    "212123", "212321", "232121", "111323", "131123", "131321", "112313", "132113", "132311", "211313",
    "231113", "231311", "112133", "112331", "132131", "113123", "113321", "133121", "313121", "211331",
    "231131", "213113", "213311", "213131", "311123", "311321", "331121", "312113", "312311", "332111",
    "314111", "221411", "431111", "111224", "111422", "121124", "121421", "141122", "141221", "112214",
    "112412", "122114", "122411", "142112", "142211", "241211", "221114", "413111", "241112", "134111",
    "111242", "121142", "121241", "114212", "124112", "124211", "411212", "421112", "421211", "212141",
    "214121", "412121", "111143", "111341", "131141", "114113", "114311", "411113", "411311", "113141",
    "114131", "311141", "411131", "211412", "211214", "211232", "2331112",
]


def generar_svg_code128(texto, alto_px=44):
    txt = "".join(ch for ch in norm_mayus_limpio(texto) if 32 <= ord(ch) <= 126)
    if not txt:
        txt = "000000"
    codes = [104]
    checksum = 104
    for pos, ch in enumerate(txt, start=1):
        val = ord(ch) - 32
        codes.append(val)
        checksum += val * pos
    codes.append(checksum % 103)
    codes.append(106)

    modulos = []
    for c in codes:
        pat = _CODE128_PATTERNS[c]
        for idx, dig in enumerate(pat):
            modulos.append((idx % 2 == 0, int(dig)))

    quiet_px = 18
    total_w = sum(w for _, w in modulos) + (quiet_px * 2)
    rects = [f'<rect x="0" y="0" width="{total_w}" height="{alto_px}" fill="#FFFFFF"/>']
    x = quiet_px
    for es_barra, ancho in modulos:
        if es_barra:
            rects.append(f'<rect x="{x}" y="0" width="{ancho}" height="{alto_px}" fill="#000000"/>')
        x += ancho

    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {total_w} {alto_px}" '
        f'preserveAspectRatio="xMidYMid meet" style="width:auto;max-width:96%;height:12.5mm;display:block;margin:0 auto;background:#FFFFFF;">'
        + "".join(rects)
        + "</svg>"
    )


def agregar_etiqueta_cola(sku, desc="", bod="", ubic="", usuario_lbl="", copias=1, prov=""):
    sku_n = norm_mayus_limpio(sku)
    if not sku_n:
        return
    n_cop = max(1, min(int(copias or 1), 60))
    st.session_state.setdefault("cola_etiquetas", [])
    fecha_hoy = date.today().strftime("%Y-%m-%d")
    login_corto = str(usuario_lbl or st.session_state.get("usr_act", "")).split("@")[0].upper()[:14]
    prov_n = norm_mayus_limpio(prov)[:10]
    for _ in range(n_cop):
        st.session_state["cola_etiquetas"].append({
            "COD_SKU": sku_n,
            "DESCRIPCION": norm_mayus_limpio(desc)[:42],
            "FECHA_LOGIN": f"{fecha_hoy} | {login_corto}".strip(" |"),
            "BODEGA": norm_bod(bod),
            "PROVEEDOR": prov_n,
            "UBICACION": norm_mayus_limpio(ubic),
        })


def render_hoja_a4_etiquetas(cola, cod_label="LBL-EIT-A4", ancho_mm=58, alto_mm=25):
    if not cola:
        st.markdown('<div style="background:#0c4a6e;color:#ffffff;-webkit-text-fill-color:#ffffff;border:1.5px solid #38bdf8;border-radius:8px;padding:10px 14px;font-weight:800;">Aún no hay etiquetas marcadas en la cola.</div>', unsafe_allow_html=True)
        return
    por_hoja = 33
    total_hojas = max(1, math.ceil(len(cola) / por_hoja))
    bloques_html = []
    for h_idx in range(total_hojas):
        sub = cola[h_idx * por_hoja : (h_idx + 1) * por_hoja]
        celdas = []
        for it in sub:
            s_sku = norm_mayus_limpio(it.get("COD_SKU", ""))
            s_desc = html.escape(norm_mayus_limpio(it.get("DESCRIPCION", ""))[:40])
            s_bod = norm_bod(it.get("BODEGA", ""))
            s_prv = norm_mayus_limpio(it.get("PROVEEDOR", ""))
            s_pie_izq = html.escape(f"{s_prv}//{s_bod}" if s_prv else s_bod)
            svg_bar = generar_svg_code128(s_sku, alto_px=44)
            celdas.append(
                f'<div class="notranslate" translate="no" style="position:relative;width:{ancho_mm}mm;height:{alto_mm}mm;'
                f'border:1px dashed #64748B;box-sizing:border-box;padding:0.8mm 1.5mm;display:flex;flex-direction:column;'
                f'justify-content:space-between;align-items:center;text-align:center;background:#FFFFFF;overflow:hidden;">'
                f'<div style="width:100%;font-size:5.8pt;font-weight:700;color:#0F172A;line-height:1.0;'
                f'white-space:nowrap;overflow:hidden;text-overflow:ellipsis;text-align:center;">{s_desc}</div>'
                f'<div style="width:100%;display:flex;justify-content:center;align-items:center;background:#FFFFFF;">{svg_bar}</div>'
                f'<div style="position:relative;width:100%;display:flex;justify-content:center;align-items:center;">'
                f'<span style="position:absolute;left:0;bottom:0;font-size:7.2pt;font-weight:900;color:#000000;line-height:1.0;">{s_pie_izq}</span>'
                f'<span style="font-size:8.8pt;font-weight:900;letter-spacing:0.6px;color:#000000;'
                f'line-height:1.0;text-align:center;font-family:Arial,Helvetica,sans-serif;">{html.escape(s_sku)}</span>'
                f'</div>'
                f'</div>'
            )
        bloques_html.append(
            f'<div class="hoja-a4 notranslate" translate="no" style="width:210mm;min-height:297mm;padding:4.5mm 5.5mm;box-sizing:border-box;'
            f'background:#FFFFFF;border:1px dashed #94A3B8;margin:0 auto 10px auto;display:grid;'
            f'grid-template-columns:repeat(3, {ancho_mm}mm);grid-auto-rows:{alto_mm}mm;gap:1.2mm 2mm;align-content:start;">'
            + "".join(celdas)
            + '</div>'
        )

    html_doc = f"""
    <div class="notranslate" translate="no">
      <div style="margin-bottom:8px;display:flex;gap:10px;align-items:center;flex-wrap:wrap;">
        <button onclick="window.print()" type="button" style="padding:8px 14px;background:#0F172A;color:#FFFFFF;border:none;border-radius:6px;font-weight:700;cursor:pointer;">
          Imprimir Hoja A4 ({len(cola)} etiquetas / {total_hojas} hoja(s))
        </button>
        <span style="font-size:12px;color:#334155;font-weight:700;">A4 márgenes reducidos • {ancho_mm}×{alto_mm} mm con línea punteada • CODE128 con zona quieta</span>
      </div>
      
      {''.join(bloques_html)}
    </div>
    """
    components.html(html_doc, height=540, scrolling=True)


def cargar_logs():
    if os.path.exists(logs_path):
        try:
            with open(logs_path, "r", encoding="utf-8") as f:
                d = json.load(f)
                return d if isinstance(d, list) else []
        except Exception:
            return []
    return []


def guardar_logs_lista(lista_logs):
    try:
        carpeta_logs = os.path.dirname(logs_path)
        if carpeta_logs:
            os.makedirs(carpeta_logs, exist_ok=True)
        with open(logs_path, "w", encoding="utf-8") as f:
            json.dump(lista_logs[-500:], f, indent=2, ensure_ascii=False)
        return True
    except Exception:
        return False


def resetear_memoria_y_json_cero():
    st.session_state["mem_regs"] = []
    st.session_state["ultimo_tx_resumen"] = ""
    st.session_state["ultimo_disparo_firma"] = ""
    st.session_state["ultimo_disparo_ts"] = 0.0
    st.session_state["errores_ui"] = []
    for ruta_j in [json_path, enviados_path, logs_path]:
        try:
            carp_j = os.path.dirname(ruta_j)
            if carp_j:
                os.makedirs(carp_j, exist_ok=True)
            with open(ruta_j, "w", encoding="utf-8") as f:
                json.dump([], f, indent=2, ensure_ascii=False)
        except Exception:
            pass
    try:
        leer_gs.clear()
    except Exception:
        pass


def registrar_log(detalle, origen="APP", usuario=""):
    det_s = str(detalle or "").strip()
    if not det_s:
        return
    if "InsecureRequestWarning" in det_s or "Chart fallback" in det_s:
        return
    now_s = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    usr_s = str(usuario or st.session_state.get("usr_act", "sistema")).strip().lower()
    err_texto = f"[{str(origen or 'APP').upper()}] {det_s[:280]}"
    item = {"Timestamp": now_s, "Usuario": usr_s, "Error_UI": err_texto, "Enviado_GS": "NO"}
    logs = cargar_logs()
    logs.append(item)
    guardar_logs_lista(logs)
    st.session_state["errores_ui"].append(f"{now_s[11:]} | {err_texto}")
    st.session_state["errores_ui"] = st.session_state["errores_ui"][-5:]


def log_err(msg, origen="APP"):
    registrar_log(msg, origen=origen)


def _log_preventivo_tx(evento, tx_id="", bodega="", custodio="", lat_ms=None, detalle="", max_muestra=10):
    try:
        usr_k = str(custodio or st.session_state.get("usr_act", "anon")).strip().lower()
        cnt_map = st.session_state.setdefault("_prev_log_cnt", {})
        actual = int(cnt_map.get(usr_k, 0))
        es_alerta = str(evento).upper().startswith("ALERTA") or (lat_ms is not None and float(lat_ms) >= 3500)
        if (not es_alerta) and actual >= int(max_muestra):
            return False
        cnt_map[usr_k] = actual + 1
        entry = {
            "ts": ahora_ec().strftime("%Y-%m-%d %H:%M:%S"),
            "evento": str(evento),
            "usuario": usr_k,
            "bodega": str(bodega or st.session_state.get("bod_act", "")),
            "tx_id": str(tx_id or ""),
            "lat_ms": int(lat_ms) if lat_ms is not None else -1,
            "detalle": str(detalle or "")[:240],
        }
        logs = st.session_state.setdefault("logs_preventivos", [])
        logs.append(entry)
        if es_alerta:
            st.toast(f"GS preventiva: {evento} ({lat_ms or 0} ms) - {detalle[:90]}", icon="⚠️")
        return True
    except Exception:
        return False
def _check_inactividad_custodio(usuario, bodega="", umb_min=15):
    try:
        usr_k = str(usuario or st.session_state.get("usr_act", "")).strip().lower()
        if not usr_k:
            return False
        now_dt = ahora_ec()
        last_tx_map = st.session_state.setdefault("_last_tx_ts", {})
        alert_sent = st.session_state.setdefault("_inact_alert_sent", {})
        prev_ts = last_tx_map.get(usr_k)
        if not prev_ts:
            last_tx_map[usr_k] = now_dt.isoformat()
            return False
        prev_dt = datetime.fromisoformat(str(prev_ts))
        mins = (now_dt - prev_dt).total_seconds() / 60.0
        if mins >= float(umb_min) and not alert_sent.get(usr_k, False):
            alert_sent[usr_k] = True
            return _log_preventivo_tx(
                "ALERTA_INACTIVIDAD",
                bodega=bodega,
                custodio=usr_k,
                detalle=f"En línea sin registrar por {int(mins)} min",
                max_muestra=10,
            )
        return False
    except Exception:
        return False
def _enviar_gs_con_telemetria(fn_envio, *args, tx_id="", bodega="", custodio="", **kwargs):
    import time as _t_hook
    usr_k = str(custodio or st.session_state.get("usr_act", "anon")).strip().lower()
    bod_k = str(bodega or st.session_state.get("bod_act", ""))
    _log_preventivo_tx("TX_START", tx_id=tx_id, bodega=bod_k, custodio=usr_k)
    t0 = _t_hook.perf_counter()
    try:
        resp = fn_envio(*args, **kwargs)
        lat_ms = int((_t_hook.perf_counter() - t0) * 1000)
        txt = str(resp or "").lower()
        ocupada = ("ocupad" in txt) or ("429" in txt) or ("busy" in txt) or ("timeout" in txt)
        if ocupada:
            _log_preventivo_tx("ALERTA_GS_OCUPADA", tx_id=tx_id, bodega=bod_k, custodio=usr_k, lat_ms=lat_ms, detalle=str(resp)[:180])
        elif lat_ms >= 3500:
            _log_preventivo_tx("ALERTA_GS_LENTA", tx_id=tx_id, bodega=bod_k, custodio=usr_k, lat_ms=lat_ms, detalle="Latencia >= 3500 ms")
        else:
            _log_preventivo_tx("TX_OK", tx_id=tx_id, bodega=bod_k, custodio=usr_k, lat_ms=lat_ms)
        st.session_state.setdefault("_last_tx_ts", {})[usr_k] = ahora_ec().isoformat()
        st.session_state.setdefault("_inact_alert_sent", {})[usr_k] = False
        return resp
    except Exception as exc:
        lat_ms = int((_t_hook.perf_counter() - t0) * 1000)
        _log_preventivo_tx("ALERTA_GS_ERROR", tx_id=tx_id, bodega=bod_k, custodio=usr_k, lat_ms=lat_ms, detalle=str(exc)[:180])
        raise
def enviar_logs_a_gs(logs_pendientes):
    if not logs_pendientes:
        return 0, 0
    enviados_ok = 0
    intentos = 0
    for lg in logs_pendientes:
        intentos += 1
        ts_v = str(lg.get("Timestamp", datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
        usr_v = str(lg.get("Usuario", "sistema")).strip().lower()
        err_v = str(lg.get("Error_UI", "")).strip()
        payload_log = {
            "sheet": PESTANA_LOGS_GS,
            "pestana": PESTANA_LOGS_GS,
            "action": "log_ui",
            "Timestamp": ts_v,
            "Usuario": usr_v,
            "Error_UI": err_v,
            "row": [ts_v, usr_v, err_v],
        }
        try:
            r = requests.post(
                WEB_APP_URL,
                json=payload_log,
                headers={"Content-Type": "application/json", "User-Agent": "Mozilla/5.0"},
                verify=False,
                timeout=8,
                allow_redirects=True,
            )
            txt = (r.text or "").strip()
            _okl = (r.status_code == 200) and bool(txt) and not txt.lstrip().startswith("<") and ("error" not in txt.lower())
            if _okl:
                lg["Enviado_GS"] = "SI"
                enviados_ok += 1
            else:
                lg["Enviado_GS"] = "ERROR"
                log_err(f"Log GS HTTP {r.status_code}: {txt[:100]}", origen="GS_LOG")
        except Exception as _e:
            lg["Enviado_GS"] = "ERROR"
            log_err(f"Log GS ex: {_e}", origen="GS_LOG")
    return enviados_ok, intentos


@st.cache_data(show_spinner=False)
def _cargar_json_disco_cached(ruta, mtime, size):
    if not os.path.exists(ruta):
        return []
    with open(ruta, "r", encoding="utf-8") as f:
        d = json.load(f)
        return d if isinstance(d, list) else []

def cargar_json():
    regs = []
    if os.path.exists(json_path):
        try:
            st_info = os.stat(json_path)
            regs = list(_cargar_json_disco_cached(json_path, st_info.st_mtime, st_info.st_size))
        except Exception as e:
            log_err(f"JSON leer: {e}", origen="JSON")
    if isinstance(st.session_state.get("mem_regs"), list):
        vistos = {norm_mayus_limpio(x.get("ID_Tx", "")) for x in regs if isinstance(x, dict) and x.get("ID_Tx")}
        for r in st.session_state["mem_regs"]:
            if isinstance(r, dict):
                tx = norm_mayus_limpio(r.get("ID_Tx", ""))
                if not tx or tx not in vistos:
                    regs.append(r)
                    if tx:
                        vistos.add(tx)
    return regs


def guardar_json(reg):
    st.session_state.setdefault("mem_regs", [])
    st.session_state["mem_regs"].append(reg)
    try:
        carpeta_json = os.path.dirname(json_path)
        if carpeta_json:
            os.makedirs(carpeta_json, exist_ok=True)
        regs_disco = []
        if os.path.exists(json_path):
            with open(json_path, "r", encoding="utf-8") as f:
                d = json.load(f)
                if isinstance(d, list):
                    regs_disco = d
        regs_disco.append(reg)
        with open(json_path, "w", encoding="utf-8") as f:
            json.dump(regs_disco, f, ensure_ascii=False)
    except Exception:
        pass
    return True


def _recalcular_lista_sku(lst, per_s, bod_s, sku_s, st_teo_k):
    q_comp = 0.0
    for r in lst:
        if (
            str(r.get("Periodo", "")).strip() == per_s
            and norm_bod(r.get("Bodega", "")) == bod_s
            and norm_mayus_limpio(r.get("COD_SKU", "")) == sku_s
            and es_computable_en_consolidado(r)
        ):
            q_comp = round(q_comp + num_es(r.get("Q", 0), max_abs=1e12), 4)

    dif_consol = round(q_comp - float(st_teo_k), 4)
    if dif_consol > 0:
        est_consol = "SOBRANTE"
        signo = 1.0
    elif dif_consol < 0:
        est_consol = "FALTANTE"
        signo = -1.0
    else:
        est_consol = "CUADRADO (OK)"
        signo = 0.0

    camb = False
    for r in lst:
        if (
            str(r.get("Periodo", "")).strip() == per_s
            and norm_bod(r.get("Bodega", "")) == bod_s
            and norm_mayus_limpio(r.get("COD_SKU", "")) == sku_s
        ):
            q_r = num_es(r.get("Q", 0), max_abs=1e12)
            er_r = norm_estado_rev(r.get("Estado_Reverso", ""), q_r)
            cu = limpiar_costo_unit(r.get("COSTO UNITARIO", 0))
            r["COD_SKU"] = sku_s
            r["Ubicacion"] = norm_mayus_limpio(r.get("Ubicacion", ""))
            r["Estado_Reverso"] = er_r
            r["QSA_Teorico"] = float(st_teo_k)
            r["COSTO UNITARIO"] = cu
            if q_r < 0 and er_r == "PENDIENTE_APROBACION":
                r["ESTADO"] = "PENDIENTE_REVERSO"
                r["DIFERENCIA"] = 0.0
                r["COSTO TOTAL"] = 0.0
                r["COSTO DIF"] = 0.0
            elif q_r < 0 and er_r == "RECHAZADO":
                r["ESTADO"] = "REVERSO_RECHAZADO"
                r["DIFERENCIA"] = 0.0
                r["COSTO TOTAL"] = 0.0
                r["COSTO DIF"] = 0.0
            else:
                _aut_prev = str(r.get("Estado_Auditoria", "")).strip().upper() == "AUTORIZADO" or "_AUTORIZADO]" in str(r.get("Motivo", "")).upper() or "[REV APROBADO" in str(r.get("Motivo", "")).upper()
                if dif_consol == 0:
                    r["ESTADO"] = "CUADRADO (OK)"
                    r["Estado_Auditoria"] = "CUADRADO (OK)"
                elif _aut_prev:
                    r["ESTADO"] = "AUTORIZADO"
                    r["Estado_Auditoria"] = "AUTORIZADO"
                else:
                    r["ESTADO"] = est_consol
                    r["Estado_Auditoria"] = "EN_REVISION"
                r["DIFERENCIA"] = round(float(dif_consol), 4)
                r["COSTO TOTAL"] = round(float(cu) * float(q_r), 2)
                r["COSTO DIF"] = round(float(cu) * abs(float(dif_consol)) * float(signo), 2)
            camb = True
    return camb, q_comp, dif_consol, est_consol


def autorizar_diferencia_sku(periodo_k, bod_k, sku_k, st_teo_k, admin_usr="", pin_ingresado=""):
    per_s = str(periodo_k or "").strip()
    bod_s = norm_bod(bod_k)
    sku_s = norm_mayus_limpio(sku_k)
    if not per_s or not bod_s or not sku_s:
        return False, "Clave incompleta"
    pin_act = normalizar_pin_4d(st.session_state.get("pin_reverso_act", "7031"))
    pin_l = str(pin_ingresado or "").strip()
    if not (pin_l.isdigit() and len(pin_l) == 4 and normalizar_pin_4d(pin_l, defecto="") == pin_act):
        return False, "PIN inválido (4 dígitos)"
    usr_f = str(admin_usr or st.session_state.get("usr_act", "") or "admin").strip()
    nota = f"[DIF_AUTORIZADA por {usr_f} PIN_{pin_act} {datetime.now().strftime('%Y-%m-%d %H:%M')}]"

    def _m(lst):
        t = False
        for r in lst:
            if (
                str(r.get("Periodo", "")).strip() == per_s
                and norm_bod(r.get("Bodega", "")) == bod_s
                and norm_mayus_limpio(r.get("COD_SKU", "")) == sku_s
            ):
                r["Estado_Auditoria"] = "AUTORIZADO"
                r["TM-MICRO"] = "AUTORIZADO"
                mp = str(r.get("Motivo", "") or "").strip()
                if nota not in mp:
                    r["Motivo"] = f"{mp} {nota}".strip()
                t = True
        return t

    if isinstance(st.session_state.get("mem_regs"), list):
        _m(st.session_state["mem_regs"])
    try:
        if os.path.exists(json_path):
            d = json.load(open(json_path, encoding="utf-8"))
            if isinstance(d, list) and _m(d):
                json.dump(d, open(json_path, "w", encoding="utf-8"), indent=2, ensure_ascii=False)
    except Exception:
        pass

    consolidar_estado_sku_en_json(per_s, bod_s, sku_s, num_es(st_teo_k, max_abs=1e12))
    _src_list = st.session_state.get("mem_regs") if isinstance(st.session_state.get("mem_regs"), list) and len(st.session_state.get("mem_regs"))  else (d if "d" in locals() and isinstance(d, list) else [])
    act = [
        dict(r)
        for r in _src_list
        if str(r.get("Periodo", "")).strip() == per_s
        and norm_bod(r.get("Bodega", "")) == bod_s
        and norm_mayus_limpio(r.get("COD_SKU", "")) == sku_s
    ]
    if not act:
        for _aux in ("snap_rw_audit.json", "lote_custodios_v914.json", "lote_unico_v914.json"):
            if os.path.exists(_aux):
                try:
                    _raw_aux = json.load(open(_aux, encoding="utf-8"))
                    _rows_aux = _raw_aux.get("registros", _raw_aux) if isinstance(_raw_aux, dict) else _raw_aux
                    if isinstance(_rows_aux, list):
                        for _ra in _rows_aux:
                            if not isinstance(_ra, dict):
                                continue
                            if norm_bod(_ra.get("Bodega", "")) == bod_s and norm_mayus_limpio(_ra.get("COD_SKU", "")) == sku_s:
                                _rc = dict(_ra)
                                _rc["Periodo"] = str(_rc.get("Periodo") or per_s).strip()
                                _rc["ID_Tx"] = str(_rc.get("ID_Tx") or _rc.get("ID_TxATI") or "").strip()
                                _rc["Estado_Auditoria"] = "AUTORIZADO"
                                _rc["TM-MICRO"] = "AUTORIZADO"
                                _mp = str(_rc.get("Motivo", "") or "").strip()
                                if nota not in _mp:
                                    _rc["Motivo"] = f"{_mp} {nota}".strip()
                                act.append(_rc)
                        if act:
                            break
                except Exception:
                    pass
    _res_gs = [enviar_gs(rg, modo_dup="omitir") for rg in act]
    ok_n = sum(1 for r in _res_gs if isinstance(r, (list, tuple)) and r and r[0])
    _errs = [f"{r[1]} (tx={r[2]})" if len(r) > 2 else str(r[1]) for r in _res_gs if not (isinstance(r, (list, tuple)) and r and r[0]) and len(r) > 1]
    _det = (" | " + " ; ".join(dict.fromkeys(_errs))) if _errs else ""
    return (ok_n > 0), f"Autorizado y enviado a GS ({ok_n}/{len(act)}) por {usr_f}{_det}"


def consolidar_estado_sku_en_json(periodo_k, bod_k, sku_k, st_teo_k):
    per_s = str(periodo_k or "").strip()
    bod_s = norm_bod(bod_k)
    sku_s = norm_mayus_limpio(sku_k)
    if not per_s or not bod_s or not sku_s:
        return 0.0, 0.0, "CUADRADO (OK)"

    q_comp, dif_c, est_c = 0.0, 0.0, "CUADRADO (OK)"
    if isinstance(st.session_state.get("mem_regs"), list):
        _, q_comp, dif_c, est_c = _recalcular_lista_sku(st.session_state["mem_regs"], per_s, bod_s, sku_s, st_teo_k)
    # Optimizado: c?lculo ya hecho en memoria (mem_regs); evita 2da lectura/escritura pesada en disco
    return q_comp, dif_c, est_c


def resolver_reverso_pendiente(tx_id, aprobar=True, admin_usr=""):
    tx_s = norm_mayus_limpio(tx_id)
    if not tx_s:
        return False, None
    nuevo_est_rev = "APROBADO" if aprobar else "RECHAZADO"
    reg_afectado = None

    def _act_rev(lst):
        nonlocal reg_afectado
        toc = False
        for r in lst:
            if norm_mayus_limpio(r.get("ID_Tx", "")) == tx_s:
                r["Estado_Reverso"] = nuevo_est_rev
                r["ESTADO"] = "CUADRADO (OK)" if aprobar else "REVERSO_RECHAZADO"
                mot_prev = str(r.get("Motivo", "")).strip()
                nota = f"[REV {nuevo_est_rev} por {admin_usr} {datetime.now().strftime('%Y-%m-%d %H:%M')}]"
                if nota not in mot_prev:
                    r["Motivo"] = f"{mot_prev} {nota}".strip()
                reg_afectado = dict(r)
                toc = True
        return toc

    if isinstance(st.session_state.get("mem_regs"), list):
        _act_rev(st.session_state["mem_regs"])
    try:
        if os.path.exists(json_path):
            with open(json_path, "r", encoding="utf-8") as f:
                d = json.load(f)
            if isinstance(d, list) and _act_rev(d):
                with open(json_path, "w", encoding="utf-8") as f:
                    json.dump(d, f, ensure_ascii=False)
    except Exception:
        pass

    if reg_afectado is not None:
        _teo_rev = num_es(reg_afectado.get("QSA_Teorico", 0), max_abs=1e12)
        _q_c, _, _ = consolidar_estado_sku_en_json(
            reg_afectado.get("Periodo", ""),
            reg_afectado.get("Bodega", ""),
            reg_afectado.get("COD_SKU", ""),
            _teo_rev,
        )
        if aprobar and float(_q_c) >= 0 and float(_q_c) != float(_teo_rev):
            consolidar_estado_sku_en_json(
                reg_afectado.get("Periodo", ""),
                reg_afectado.get("Bodega", ""),
                reg_afectado.get("COD_SKU", ""),
                float(_q_c),
            )
        for r in cargar_json():
            if norm_mayus_limpio(r.get("ID_Tx", "")) == tx_s:
                reg_afectado = dict(r)
                break
        return True, reg_afectado
    return False, None


def ids_enviados():
    if os.path.exists(enviados_path):
        try:
            with open(enviados_path, "r", encoding="utf-8") as f:
                d = json.load(f)
                if isinstance(d, list):
                    return {norm_mayus_limpio(x) for x in d if norm_mayus_limpio(x)}
        except Exception:
            pass
    return set()


def marcar_enviado(tx_id):
    t = norm_mayus_limpio(tx_id)
    if not t:
        return
    s = ids_enviados()
    if t not in s:
        s.add(t)
        try:
            carpeta_env = os.path.dirname(enviados_path)
            if carpeta_env:
                os.makedirs(carpeta_env, exist_ok=True)
            with open(enviados_path, "w", encoding="utf-8") as f:
                json.dump(sorted(list(s)), f, indent=2, ensure_ascii=False)
        except Exception:
            pass


def huellas_reportadas():
    if os.path.exists(enviados_path):
        try:
            with open(enviados_path, "r", encoding="utf-8") as f:
                d = json.load(f)
            if isinstance(d, dict):
                return d
            if isinstance(d, list):
                return {norm_mayus_limpio(x): {"DIFERENCIA": None, "ESTADO": None} for x in d if norm_mayus_limpio(x)}
        except Exception:
            pass
    return {}

def marcar_huella_reportada(tx_id, diferencia, estado):
    t = norm_mayus_limpio(tx_id)
    if not t:
        return
    h = huellas_reportadas()
    h[t] = {"DIFERENCIA": diferencia, "ESTADO": str(estado or "").strip()}
    try:
        carpeta_env = os.path.dirname(enviados_path)
        if carpeta_env:
            os.makedirs(carpeta_env, exist_ok=True)
        with open(enviados_path, "w", encoding="utf-8") as f:
            json.dump(h, f, indent=2, ensure_ascii=False)
    except Exception:
        pass

def preparar_df_contable(df_in, bloquear_pendientes=True):
    if df_in is None or df_in.empty:
        return df_in, 0, 0
    h = huellas_reportadas()
    out_rows = []
    omitidos_dup = 0
    omitidos_pend = 0
    for _, row in df_in.iterrows():
        est = str(row.get("ESTADO") or "").strip()
        if bloquear_pendientes and est in ("PENDIENTE_REVERSO", "REVERSO_RECHAZADO", "EN_REVISION"):
            omitidos_pend += 1
            continue
        tx = norm_mayus_limpio(row.get("ID_Tx") or "")
        dif_act = row.get("DIFERENCIA")
        prev = h.get(tx)
        r_dict = row.to_dict()
        if isinstance(prev, dict) and (prev.get("DIFERENCIA") is not None or prev.get("ESTADO") is not None):
            mismo_dif = str(prev.get("DIFERENCIA")) == str(dif_act)
            mismo_est = str(prev.get("ESTADO") or "").strip() == est
            if mismo_dif and mismo_est:
                omitidos_dup += 1
                continue
            r_dict["ESTADO"] = f"{est} [MODIFICADO_POST_REPORTE]" if est else "MODIFICADO_POST_REPORTE"
        out_rows.append(r_dict)
    return pd.DataFrame(out_rows, columns=df_in.columns), omitidos_dup, omitidos_pend


@st.cache_data(ttl=7200, show_spinner=False)
def leer_gs():
    out = []
    try:
        _u_gs = str(st.session_state.get("fuente_gs_url", "") or "")
        _sid = _u_gs.split("/d/", 1)[1].split("/", 1)[0] if "/d/" in _u_gs else "18wP5AIAaJU1zSMu5GSza7wOmMyZwpYWd1CxlFwBeW5M"
        for _sh in ["Data Fons Consolidado - Toma Fisica", "Registros"]:
            _rg = requests.get(f"https://docs.google.com/spreadsheets/d/{_sid}/gviz/tq?tqx=out:csv&sheet={_sh}", headers={"User-Agent": "Mozilla/5.0"}, verify=False, timeout=4, allow_redirects=True)
            _tg = (_rg.text or "").strip()
            if _rg.status_code == 200 and _tg and not _tg.startswith("<"):
                _rows_g = [rw for rw in csv.reader(io.StringIO(_tg)) if any(str(c or "").strip() for c in rw)]
                if len(_rows_g) >= 2:
                    _hdr = [norm_mayus_limpio(c) for c in _rows_g[0]]
                    for _rw in _rows_g[1:]:
                        _d = {c: "" for c in COLS_REP}
                        for _ci, _c in enumerate(COLS_REP):
                            if _c.upper() in _hdr:
                                _idx_h = _hdr.index(_c.upper())
                                _d[_c] = _rw[_idx_h] if _idx_h < len(_rw) else ""
                            elif _ci < len(_rw):
                                _d[_c] = _rw[_ci]
                        if not norm_mayus_limpio(_d.get("Diferencia", "")) and "DIFERENCIA" in _hdr:
                            _d["Diferencia"] = _rw[_hdr.index("DIFERENCIA")] if _hdr.index("DIFERENCIA") < len(_rw) else ""
                        if not norm_mayus_limpio(_d.get("ID_Tx", "")):
                            _d["ID_Tx"] = _rw[_hdr.index("ID_TXATI")] if "ID_TXATI" in _hdr and _hdr.index("ID_TXATI") < len(_rw) else ""
                        if norm_mayus_limpio(_d.get("ID_Tx", "")) or norm_mayus_limpio(_d.get("COD_SKU", "")):
                            out.append(_d)
                if out:
                    break
    except Exception as _eg:
        log_err(f"GS sheet leer: {_eg}", origen="GS_SHEET")
    if not out:
        try:
            r = requests.get(
                f"{WEB_APP_URL}?action=list",
                headers={"User-Agent": "Mozilla/5.0"},
                verify=False,
                timeout=4,
                allow_redirects=True,
            )
            if r.status_code == 200:
                txt = (r.text or "").strip()
                if txt.startswith("[") or txt.startswith("{"):
                    data = json.loads(txt)
                    filas = data if isinstance(data, list) else next((data[k] for k in ["registros", "data", "rows", "items"] if isinstance(data.get(k), list)), [])
                    for it in filas:
                        if isinstance(it, dict):
                            d = {c: it.get(c, it.get("Q(SA) TEÓRICO", it.get("Q(SA) TEORICO", ""))) for c in COLS_REP}
                            if d.get("ID_Tx") or d.get("COD_SKU"):
                                out.append(d)
                        elif isinstance(it, list) and len(it) >= 8 and str(it[0]).strip().lower() not in ["periodo", "fecha"]:
                            d = {c: (it[i] if i < len(it) else "") for i, c in enumerate(COLS_REP)}
                            if d.get("ID_Tx") or d.get("COD_SKU"):
                                out.append(d)
        except Exception as e:
            log_err(f"GS leer: {e}", origen="GS_GET")
    if True:
        try:
            import re, zipfile, xml.etree.ElementTree as ET
            xlsx_p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Toma_Fisica.xlsx")
            if not os.path.exists(xlsx_p) and os.path.exists("Toma_Fisica.xlsx"):
                xlsx_p = os.path.abspath("Toma_Fisica.xlsx")
            if os.path.exists(xlsx_p):
                with zipfile.ZipFile(xlsx_p) as z:
                    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main", "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
                    wb = ET.fromstring(z.read("xl/workbook.xml"))
                    rels = {r.attrib["Id"]: r.attrib["Target"].lstrip("/") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
                    ss = [t.text or "" for t in ET.fromstring(z.read("xl/sharedStrings.xml")).findall(".//m:t", ns)] if "xl/sharedStrings.xml" in z.namelist() else []
                    def _ci(ref):
                        m = re.match(r"([A-Z]+)", ref or "")
                        idx = 0
                        for ch in (m.group(1) if m else ""):
                            idx = idx * 26 + (ord(ch) - 64)
                        return idx - 1
                    def _cv(c):
                        v = c.findtext("m:v", namespaces=ns)
                        if c.attrib.get("t") == "s" and v is not None and v.isdigit():
                            i = int(v)
                            return ss[i] if i < len(ss) else ""
                        return v or "".join(c.itertext()) or ""
                    def _sheet(sname):
                        se = next((x for x in wb.findall(".//m:sheet", ns) if x.attrib.get("name") == sname), None)
                        if se is None: return []
                        rid = se.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
                        root = ET.fromstring(z.read("xl/" + rels[rid].replace("xl/", "")))
                        rows = []
                        for r in root.findall(".//m:sheetData/m:row", ns):
                            rm = {_ci(c.attrib.get("r", "")): _cv(c) for c in r.findall("m:c", ns)}
                            if rm:
                                rows.append([rm.get(i, "") for i in range(max(rm.keys()) + 1)])
                        return rows
                    rn = _sheet("NAC_Maestro")
                    if rn and len(rn) > 1:
                        h = [str(x).strip().upper() for x in rn[0]]
                        ic = h.index("CODIGO") if "CODIGO" in h else -1
                        inom = next((h.index(k) for k in ["NOMBRE", "DESCRIPCION", "DESCRIPCIÓN"] if k in h), -1)
                        bogs = [(b, h.index(b)) for b in ["01", "02", "03", "04", "05", "3V", "5V"] if b in h]
                        for row in rn[1:]:
                            cod = norm_mayus_limpio(row[ic] if 0 <= ic < len(row) else "")
                            if not cod: continue
                            nom = str(row[inom] if 0 <= inom < len(row) else "").strip()
                            for b, bi in bogs:
                                stk = num_es(row[bi] if bi < len(row) else 0, max_abs=1e12)
                                d = {c: "" for c in COLS_REP}
                                d.update({"COD_SKU": cod, "Bodega": norm_bod(b), "Q(SA) TEÓRICO": stk, "QSA_Teorico": stk, "DESCRIPCIÓN": nom, "Estado_Reverso": "ACTIVO"})
                                out.append(d)
        except Exception as e2:
            log_err(f"XLSX fallback: {e2}", origen="XLSX_FALLBACK"); print("ERR_XLSX:", repr(e2))
    try:
        _mg = {norm_mayus_limpio(x.get("ID_Tx", "")): x for x in out if norm_mayus_limpio(x.get("ID_Tx", ""))} 
        if _mg and os.path.exists(json_path):
            with open(json_path, "r", encoding="utf-8") as _fj:
                _dj = json.load(_fj)
            if isinstance(_dj, list):
                _chg = False
                for _r in _dj:
                    _tid = norm_mayus_limpio(_r.get("ID_Tx", ""))
                    if _tid in _mg:
                        _xg = _mg[_tid]
                        for _k in ["Estado_Reverso", "ESTADO", "Motivo", "Q", "DIFERENCIA", "COSTO TOTAL", "COSTO DIF"]:
                            _nv = _xg.get(_k, "")
                            if _nv != "" and str(_r.get(_k, "")).strip() != str(_nv).strip():
                                _r[_k] = _nv
                                _chg = True
                if _chg:
                    with open(json_path, "w", encoding="utf-8") as _fw:
                        json.dump(_dj, _fw, indent=2, ensure_ascii=False)
                    if isinstance(st.session_state.get("mem_regs"), list):
                        st.session_state["mem_regs"] = _dj
    except Exception as _es:
        log_err(f"Sync GS- {_es}", origen="SYNC_GS_JSON")
    return out


def armar_payload_gs(reg, tx_id):
    cu = limpiar_costo_unit(reg.get("COSTO UNITARIO", 0))
    q_v = num_es(reg.get("Q", 0))
    er_v = norm_estado_rev(reg.get("Estado_Reverso", ""), q_v)
    dif_v = num_es(reg.get("DIFERENCIA", 0))
    est_v = norm_est(reg.get("ESTADO", ""))
    if "CUARENTENA" in est_v.upper() or "AUTORIZAR" in est_v.upper():
        est_v = "EN_REVISION" if dif_v != 0 else "CONCILIADO"
    if dif_v != 0 and est_v.upper() == "CONCILIADO":
        est_v = "EN_REVISION"
    ct_v = num_es(reg.get("COSTO TOTAL", 0), max_abs=1e11)
    cd_v = num_es(reg.get("COSTO DIF", 0), max_abs=1e11)
    er_txt = "" if er_v in ["", "NO_APLICA"] else str(er_v).strip()
    mot_base = str(reg.get("Motivo", "") or "").strip()
    mot_txt = f"[{er_txt}] {mot_base}".strip() if er_txt else mot_base
    bod_n = norm_bod(reg.get("Bodega", ""))
    sku_n = norm_mayus_limpio(reg.get("COD_SKU", ""))
    ubic_n = norm_mayus_limpio(reg.get("Ubicacion", ""))
    linea_v = norm_mayus_limpio(reg.get("LINEA DE INVENTARIO", ""))
    if not linea_v or linea_v in {"SIN MOV", "SIN_MOV", "NONE", "NAN", "0"}:
        try:
            _mapa_lin = globals().get("_CACHE_MAPA_LIN")
            if _mapa_lin is None:
                _mapa_lin = _cached_maestro_lineas() or {}
                globals()["_CACHE_MAPA_LIN"] = _mapa_lin
            linea_v = _mapa_lin.get(sku_n, linea_v)
        except Exception:
            pass
    tm_raw = reg.get("TM-MICRO", "") or reg.get("Estado_Auditoria", ""); tm_v = norm_mayus_limpio(tm_raw) or ("OK" if dif_v == 0 else "EN_REVISION")
    return [
        reg.get("Periodo", ""), tx_id, reg.get("Timestamp", ""), reg.get("Correo_Usuario", ""),
        reg.get("Ciudad", ""), fmt_txt(bod_n), ubic_n,
        fmt_txt(sku_n), q_v, f"{bod_n}-{sku_n}", mot_txt,
        linea_v, norm_mayus_limpio(reg.get("PROVEEDOR", "")), fmt_txt(reg.get("ALTERNO", "")),
        reg.get("DESCRIPCIÓN", ""), reg.get("UNIDAD", ""), dif_v, est_v,
        cu, ct_v, cd_v, num_es(reg.get("QSA_Teorico", 0)), tm_v, norm_mayus_limpio(reg.get("ABCXYZ", "") or reg.get("VALOR_CALC_GS", "") or reg.get("CLAS_ABCXYZ", "")),
    ]


_MAESTRO_LIN_CACHE = None
def _cached_maestro_lineas():
    global _MAESTRO_LIN_CACHE
    if _MAESTRO_LIN_CACHE is None:
        _MAESTRO_LIN_CACHE = {}
    return _MAESTRO_LIN_CACHE

def enviar_gs(reg, conocidos=None, modo_dup="omitir"):
    if not norm_bod(reg.get("Bodega", "")) or not norm_mayus_limpio(reg.get("COD_SKU", "")) or not norm_mayus_limpio(reg.get("Ubicacion", "")) or num_es(reg.get("Q", 0)) == 0:
        log_err("GS bloqueado por registro incompleto o Q=0", origen="GS_GUARD")
        return False, "incompleto", norm_mayus_limpio(reg.get("ID_Tx", ""))
    tx = norm_mayus_limpio(reg.get("ID_Tx", ""))
    if conocidos is None:
        conocidos = set(ids_enviados())
    tx_env = tx
    if tx and tx in conocidos:
        if modo_dup == "omitir":
            return True, "omitido", tx
        if modo_dup == "duplicar":
            tx_env = f"{tx}-DUP-{datetime.now().strftime('%H%M%S')}"
    try:
        _ph_tx = st.session_state.get("_ph_tx_estado")
        if _ph_tx is None:
            _ph_tx = st.empty()
            st.session_state["_ph_tx_estado"] = _ph_tx
        _ph_tx.markdown(f"<div class='tx-wait-modal'><div class='tx-wait-box'>REGISTRANDO TX...<br><span style='font-size:1.05rem;font-weight:600;color:#7dd3fc;'>{html.escape(str(tx_env or tx))}</span></div></div>", unsafe_allow_html=True)
    except Exception:
        pass
    _fila_gs = armar_payload_gs(reg, tx_env)
    payload = _fila_gs
    try:
        r = _GS_SESSION.post(
            WEB_APP_URL,
            json=payload,
            headers={"Content-Type": "application/json", "User-Agent": "Mozilla/5.0"},
            verify=False,
            timeout=12,
            allow_redirects=True,
        )
        txt = (r.text or "").strip()
        _ok = False
        if r.status_code == 200 and txt and not txt.lstrip().startswith("<"):
            try:
                _j = r.json()
                _ok = isinstance(_j, dict) and bool(_j.get("ok") is True or str(_j.get("status","")).lower() in ("ok","success","saved")) and not _j.get("error") and (int(_j.get("insertados",0) or 0) > 0 or int(_j.get("actualizados",0) or 0) > 0 or str(_j.get("accion","")).lower() in ("sobreescribir","autorizar"))
            except Exception:
                _ok = ("error" not in txt.lower()) and any(k in txt.lower() for k in ("ok","success","guardado"))
        if _ok and tx_env:
            conocidos.add(tx_env)
            marcar_enviado(tx_env)
        else:
            log_err(f"GS sin confirmacion HTTP {r.status_code}: {txt[:120]}", origen="GS_POST")
        _sc = getattr(r, "status_code", "?"); _tx = (getattr(r, "text", "") or "")[:140]; _est = ("sobreescrito" if modo_dup == "sobreescribir" else ("duplicado" if modo_dup == "duplicar" else "enviado")) if _ok else f"error_gs:HTTP{_sc}:{_tx}"; return _ok, _est, tx_env
    except Exception as e:
        log_err(f"GS post exc: {e}", origen="GS_POST")
        try:
            _p_cola = _pl.Path(__file__).resolve().parent / "pendientes_gs.json"
            _cola = json.loads(_p_cola.read_text(encoding="utf-8")) if _p_cola.exists() else []
            if not isinstance(_cola, list): _cola = []
            _item = dict(reg); _item["ID_Tx_Env"] = tx_env; _item["GS_Pendiente"] = True
            _cola.append(_item)
            _p_cola.write_text(json.dumps(_cola, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            pass
        return False, "encolado_gs", tx_env
    finally:
        try:
            _ph = st.session_state.get("_ph_tx_estado")
            if _ph is not None:
                _ph.empty()
        except Exception:
            pass


def _clave_dedup(r):
    tx = norm_mayus_limpio(r.get("ID_Tx", ""))
    if tx:
        return f"TX:{tx}"
    return (
        f"ROW:{str(r.get('Periodo','')).strip()}|{str(r.get('Timestamp','')).strip()}|"
        f"{norm_bod(r.get('Bodega',''))}|{norm_mayus_limpio(r.get('COD_SKU',''))}|{num_es(r.get('Q',0))}"
    )


GERENCIA_APROB_JSON = os.path.join(os.path.dirname(json_path) if os.path.dirname(json_path) else ".", "aprobaciones_gerencia.json")

import hashlib, secrets

def hash_pin_otp(tx_id, pin_4d):
    raw = norm_mayus_limpio(tx_id) + ":" + str(pin_4d or "").strip()
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()

def emitir_otp_tx(tx_id, ttl_seg=600):
    tx = norm_mayus_limpio(tx_id)
    pin = f"{secrets.randbelow(10000):04d}"
    exp = datetime.datetime.now().timestamp() + float(ttl_seg)
    store = st.session_state.setdefault("otp_tx_store", {})
    store[tx] = {"hash": hash_pin_otp(tx, pin), "exp": exp, "usado": False}
    return pin

def validar_consumir_otp_tx(tx_id, pin_ingresado):
    tx = norm_mayus_limpio(tx_id)
    store = st.session_state.get("otp_tx_store", {})
    rec = store.get(tx)
    if not rec or rec.get("usado"): return False
    if datetime.datetime.now().timestamp() > float(rec.get("exp", 0)): return False
    if hash_pin_otp(tx, pin_ingresado) != rec.get("hash"): return False
    rec["usado"] = True
    return True

USAR_OTP_TX = False
SYNC_GS_ESPEJO_ESTADOS = True
TAB_GERENCIA_APROBADO = True

def cargar_aprobaciones_gerencia():
    if not os.path.exists(GERENCIA_APROB_JSON):
        return {}
    try:
        with open(GERENCIA_APROB_JSON, "r", encoding="utf-8") as f:
            d = json.load(f)
            return d if isinstance(d, dict) else {}
    except Exception:
        return {}


ESTADOS_AUDITORIA_CANONICOS = (
    "CONTABILIZADO",
    "PENDIENTE_APROBACION",
    "APROBADO",
    "PENDIENTE_REVERSO",
    "REVERSADO",
    "EN_REVISION",
)
def _es_estado_pendiente_auditoria(est, rev):
    e = norm_mayus_limpio(est or "")
    v = norm_mayus_limpio(rev or "")
    if e in ("APROBADO", "CONTABILIZADO") or v == "CONTABILIZADO":
        return False
    return ("PENDIENTE" in e) or ("PENDIENTE" in v) or ("AUTORIZAR" in e) or ("AUTORIZAR" in v)


def marcar_lote_conciliado(registros, clave_fn=None):
    """Marca CONCILIADO solo al generar el reporte de subida contable."""
    vistos = set()
    out = []
    for r in (registros or []):
        if not isinstance(r, dict):
            continue
        est = norm_mayus_limpio(r.get('ESTADO', '')) if 'norm_mayus_limpio' in globals() else str(r.get('ESTADO', '')).strip().upper()
        aud = norm_mayus_limpio(r.get('Estado_Auditoria', '')) if 'norm_mayus_limpio' in globals() else str(r.get('Estado_Auditoria', '')).strip().upper()
        if 'CONTABILIZADO' in (est, aud):
            out.append(r)
            continue
        clave = clave_fn(r) if callable(clave_fn) else '|'.join([
            str(r.get('Timestamp', r.get('Fecha', '')))[:10],
            str(r.get('Bodega', '')).strip(),
            str(r.get('COD_SKU', '')).strip(),
            str(r.get('ID_Tx', '')).strip(),
        ])
        if clave in vistos:
            continue
        vistos.add(clave)
        r2 = dict(r)
        r2['Estado_Auditoria'] = 'CONCILIADO'
        if est != 'CONTABILIZADO':
            r2['ESTADO'] = 'CONCILIADO'
        out.append(r2)
    return out


def _telemetria_version_auto(path_script=None):
    import os as _os_t, subprocess as _sp_t
    from datetime import datetime as _dt_t, timezone as _tz_t, timedelta as _td_t
    p = path_script or __file__
    try:
        mt = _os_t.path.getmtime(p)
        tz_ec = _tz_t(_td_t(hours=-5))
        dt_ec = _dt_t.fromtimestamp(mt, tz=tz_ec).strftime("%Y-%m-%d %H:%M:%S EC")
    except Exception:
        dt_ec = "N/D"
    sha = "sin-git"
    try:
        sha = _sp_t.check_output(["git", "rev-parse", "--short", "HEAD"], cwd=_os_t.path.dirname(_os_t.path.abspath(p)) or ".", stderr=_sp_t.DEVNULL).decode("utf-8").strip()
    except Exception:
        pass
    return f"Archivo: {_os_t.path.basename(p)} | Modificado: {dt_ec} | Commit: {sha}"
def _resolver_ruta_lotes_json(ruta_log='lotes_conciliados.json'):
    import os as _os_lj, tempfile as _tmp_lj
    p_orig = str(ruta_log or 'lotes_conciliados.json')
    try:
        d = _os_lj.path.dirname(_os_lj.path.abspath(p_orig)) or '.'
        _os_lj.makedirs(d, exist_ok=True)
        probe = _os_lj.path.join(d, '.write_probe_lotes.tmp')
        with open(probe, 'a', encoding='utf-8'):
            pass
        _os_lj.remove(probe)
        return p_orig
    except Exception:
        base = _os_lj.path.basename(p_orig) or 'lotes_conciliados.json'
        return _os_lj.path.join(_tmp_lj.gettempdir(), f'tomafisica_{base}')
def registrar_lote_conciliado_persistente(registros, ruta_log='lotes_conciliados.json'):
    """Marca CONCILIADO de forma idempotente y persiste claves emitidas."""
    p_log = _pl.Path(ruta_log)
    try:
        hist = json.loads(p_log.read_text(encoding='utf-8')) if p_log.exists() else []
        if not isinstance(hist, list):
            hist = []
    except Exception:
        hist = []
    claves_prev = {x.get('clave') for x in hist if isinstance(x, dict) and x.get('clave')}
    marcados = marcar_lote_conciliado(registros) if 'marcar_lote_conciliado' in globals() else list(registros or [])
    nuevos = []
    for r in marcados:
        clave = '|'.join([
            str(r.get('Timestamp', r.get('Fecha', '')))[:10],
            str(r.get('Bodega', '')).strip(),
            str(r.get('COD_SKU', '')).strip(),
            str(r.get('ID_Tx', '')).strip(),
        ])
        if clave not in claves_prev:
            claves_prev.add(clave)
            hist.append({'clave': clave, 'ID_Tx': r.get('ID_Tx', ''), 'estado': r.get('Estado_Auditoria', 'CONCILIADO')})
            nuevos.append(r)
    p_log.write_text(json.dumps(hist, ensure_ascii=False, indent=2), encoding='utf-8')
    return marcados, nuevos


def emitir_lote_contable_versionado(registros, modo_contingencia=False, lote_previo_id='', ruta_log='lotes_conciliados.json'):
    from datetime import datetime as _dt, timezone as _tz
    p_log = _pl.Path(ruta_log)
    try:
        hist = json.loads(p_log.read_text(encoding='utf-8')) if p_log.exists() else []
        if not isinstance(hist, list): hist = []
    except Exception:
        hist = []
    if modo_contingencia and lote_previo_id:
        prev = next((x for x in hist if isinstance(x, dict) and x.get('lote_id') == lote_previo_id), None)
        if prev:
            return list(prev.get('registros', registros or [])), prev['lote_id'], prev['sha256'], True
    marcados = marcar_lote_conciliado(registros) if 'marcar_lote_conciliado' in globals() else list(registros or [])
    sha = hashlib.sha256(json.dumps(marcados, ensure_ascii=False, sort_keys=True).encode('utf-8')).hexdigest()
    lote_id = f'LOTE-{_dt.now(_tz.utc).strftime("%Y%m%d-%H%M%S")}-{sha[:6].upper()}'
    claves_prev = {c for x in hist if isinstance(x, dict) for c in (x.get('claves') or [])}
    claves_lote, out_regs = [], []
    for r in marcados:
        clave = '|'.join([str(r.get('Timestamp', r.get('Fecha', '')))[:10], str(r.get('Bodega', '')).strip(), str(r.get('COD_SKU', '')).strip(), str(r.get('ID_Tx', '')).strip()])
        r2 = dict(r); r2['Lote_ID'] = lote_id; r2['SHA256_Lote'] = sha[:12]; out_regs.append(r2)
        if clave not in claves_prev: claves_lote.append(clave)
    hist.append({'lote_id': lote_id, 'sha256': sha, 'fecha_utc': _dt.now(_tz.utc).isoformat(), 'estado_lote': 'EMITIDO', 'tx_contab': '', 'claves': claves_lote, 'registros': out_regs})
    p_log.write_text(json.dumps(hist, ensure_ascii=False, indent=2), encoding='utf-8')
    return out_regs, lote_id, sha, False


def confirmar_lote_contabilizado(lote_id, tx_contab, usuario='', ruta_log='lotes_conciliados.json'):
    import json, pathlib
    from datetime import datetime as _dt, timezone as _tz
    tx_limpio = str(tx_contab or '').strip()
    if not lote_id or not tx_limpio:
        return False, 'Lote_ID y TX_Contab son obligatorios.'
    p_log = _pl.Path(ruta_log)
    try:
        hist = json.loads(p_log.read_text(encoding='utf-8')) if p_log.exists() else []
        if not isinstance(hist, list): hist = []
    except Exception:
        return False, 'No se pudo leer lotes_conciliados.json.'
    encontrado = False
    for lote in hist:
        if not isinstance(lote, dict) or lote.get('lote_id') != lote_id:
            continue
        encontrado = True
        lote['estado_lote'] = 'CONFIRMADO_CONTAB'
        lote['tx_contab'] = tx_limpio
        lote['fecha_contab_utc'] = _dt.now(_tz.utc).isoformat()
        lote['usuario_contab'] = str(usuario or '').strip()
        for r in (lote.get('registros') or []):
            if isinstance(r, dict):
                r['ESTADO'] = 'CONTABILIZADO'
                r['Estado_Auditoria'] = 'CONTABILIZADO'
                r['TX_Contab'] = tx_limpio
    if not encontrado:
        return False, f'No existe el lote {lote_id}.'
    p_log.write_text(json.dumps(hist, ensure_ascii=False, indent=2), encoding='utf-8')
    return True, f'Lote {lote_id} cerrado con TX_Contab={tx_limpio}.'


def _render_cierre_tx_contab_ui():
    import json as _json_c, pathlib as _path_c
    _p_c = _path_c.Path(_resolver_ruta_lotes_json('lotes_conciliados.json'))
    if not _p_c.exists(): return
    try:
        _hist_c = _json_c.loads(_p_c.read_text(encoding='utf-8'))
        if not isinstance(_hist_c, list): return
    except Exception:
        return
    _pend_c = [x.get('lote_id') for x in reversed(_hist_c) if isinstance(x, dict) and x.get('estado_lote') != 'CONFIRMADO_CONTAB' and x.get('lote_id')]
    if not _pend_c: return
    with st.expander('Cierre Contable por Lote (TX_Contab)', expanded=False):
        _lote_sel = st.selectbox('Lote CONCILIADO pendiente:', _pend_c, key='sel_lote_cierre_tx')
        _tx_in = st.text_input('TX_Contab / Asiento ERP:', key='txt_tx_contab_lote')
        if st.button('Confirmar contabilización', key='btn_confirmar_tx_contab'):
            _ok, _msg = confirmar_lote_contabilizado(_lote_sel, _tx_in, usuario=st.session_state.get('usuario_actual', ''))
            (st.success if _ok else st.warning)(_msg)

def render_tab_gerencia_aprobado(regs):
    if not regs:
        _p_gs = _pl.Path('pendientes_gs.json')
        if _p_gs.exists():
            try:
                _d_gs = json.loads(_p_gs.read_text(encoding='utf-8'))
                if isinstance(_d_gs, list):
                    regs = _d_gs
            except Exception:
                pass
    if not TAB_GERENCIA_APROBADO:
        return
    st.subheader("Gerencia - Aprobación TX por TX")
    _init_credenciales_gerencia()
    _sec = {}
    try:
        _sec = dict(st.secrets)
    except Exception:
        _sec = {}
    umbral_def = float(_sec.get("GERENCIA_UMBRAL_USD", 250.0) or 250.0)
    umbral_usd = st.number_input("Umbral Gerencia (USD):", min_value=0.0, value=umbral_def, step=25.0, key="ger_umbral_usd")
    _aprob_d = cargar_aprobaciones_gerencia() if "cargar_aprobaciones_gerencia" in globals() else {}
    def _num_s(v):
        try:
            return float(num_es(v, max_abs=1e12))
        except Exception:
            try:
                return float(str(v or "0").replace(",", ".").strip())
            except Exception:
                return 0.0
    pend_rows = []
    for r in (regs or []):
        if not isinstance(r, dict):
            continue
        tx_r = norm_mayus_limpio(r.get("ID_Tx", ""))
        if not tx_r:
            continue
        est_r = norm_mayus_limpio(r.get("ESTADO", ""))
        aud_r = norm_mayus_limpio(r.get("Estado_Auditoria", ""))
        rev_r = norm_mayus_limpio(r.get("Estado_Reverso", ""))
        if _aprob_d.get(tx_r, {}).get("estado") == "APROBADO" or "APROBADO" in (est_r, aud_r) or any(x in (est_r, aud_r, rev_r) for x in ("CONCILIADO", "CONTABILIZADO")):
            continue
        _tokens = f"{est_r} {aud_r} {rev_r}"
        if not any(k in _tokens for k in ("PENDIENTE", "AUTORIZAR", "AUTORIZADO", "CUARENTENA", "EN_REVISION")):
            continue
        c_dif = _num_s(r.get("COSTO DIF", r.get("COSTO_DIF", 0.0)))
        c_tot = _num_s(r.get("COSTO TOTAL", r.get("COSTO_TOTAL", 0.0)))
        dif_q = _num_s(r.get("DIFERENCIA", 0.0))
        c_uni = _num_s(r.get("COSTO UNITARIO", r.get("COSTO_UNITARIO", 0.0)))
        c_dif_calc = abs(dif_q * c_uni)
        costo_eval = abs(c_dif) if abs(c_dif) > 0 else (c_dif_calc if c_dif_calc > 0 else abs(c_tot))
        nivel_req = "GERENCIA" if costo_eval > umbral_usd else "JEFATURA"
        pend_rows.append({"ID_Tx": tx_r, "Bodega": str(r.get("Bodega", "")), "COD_SKU": str(r.get("COD_SKU", "")), "ESTADO": est_r, "Estado_Reverso": rev_r, "costo_eval": round(costo_eval, 2), "nivel_req": nivel_req})
    filtro_niv = st.selectbox("Nivel requerido:", ["TODOS", "GERENCIA", "JEFATURA"], key="ger_filtro_niv")
    pend_f = [x for x in pend_rows if filtro_niv == "TODOS" or x["nivel_req"] == filtro_niv]
    if pend_f:
        st.dataframe(pend_f, use_container_width=True, hide_index=True)
        opts_tx = [f"{x['ID_Tx']} | {x['nivel_req']} | USD {x['costo_eval']:.2f} | Bod {x['Bodega']} | {x['COD_SKU']}" for x in pend_f]
        sel_tx = st.selectbox("TX pendiente a aprobar:", opts_tx, key="ger_sel_tx_pend")
        tx_def = sel_tx.split(" | ", 1)[0].strip()
    else:
        st.info("No hay TX pendientes con el filtro actual.")
        tx_def = ""
    c_mail = st.text_input("Correo Gerencia", key="ger_mail_tx")
    c_pin = st.text_input("PIN Gerencia", type="password", key="ger_pin_tx")
    tx_id = st.text_input("ID_Tx a aprobar", value=tx_def, key="ger_tx_id")
    mot = st.text_input("Motivo", key="ger_mot_tx")
    if st.button("Aprobar TX", key="btn_ger_aprob_tx"):
        if not validar_credencial_gerencia(c_mail, c_pin):
            st.error("Credencial de Gerencia inválida."); return
        tx = norm_mayus_limpio(tx_id)
        if not tx:
            st.warning("Indica o selecciona un ID_Tx válido."); return
        _meta = next((x for x in pend_rows if x["ID_Tx"] == tx), None)
        _mot_aud = f"[{_meta['nivel_req']} USD {_meta['costo_eval']:.2f} / umb {umbral_usd:.2f}] {mot}".strip() if _meta else mot
        if registrar_aprobacion_gerencia(tx, c_mail, hash_pin_otp(tx, c_pin), _mot_aud):
            for r in (regs or []):
                if isinstance(r, dict) and norm_mayus_limpio(r.get("ID_Tx", "")) == tx:
                    r["ESTADO"] = "APROBADO"; r["TM-MICRO"] = "APROBADO"
            st.success(f"TX {tx} marcada APROBADO.")

def verificar_pin_operativo_tx(tx_id, pin_ingresado, pin_esperado):
    pin_l = str(pin_ingresado or "").strip()
    if not (pin_l.isdigit() and len(pin_l) == 4):
        return False
    if USAR_OTP_TX:
        return validar_consumir_otp_tx(tx_id, pin_l)
    return normalizar_pin_4d(pin_l, defecto="") == normalizar_pin_4d(pin_esperado, defecto="")

def _init_credenciales_gerencia():
    _sec = {}
    try:
        _sec = dict(st.secrets)
    except Exception:
        _sec = {}
    if "correos_gerencia_act" not in st.session_state:
        st.session_state["correos_gerencia_act"] = str(_sec.get("GERENCIA_EMAILS", "jlogistica.eit@gmail.com"))
    if "pin_gerencia_act" not in st.session_state:
        st.session_state["pin_gerencia_act"] = str(_sec.get("GERENCIA_PIN", "9482"))

def validar_credencial_gerencia(correo_in, pin_in):
    c = str(correo_in or "").strip().lower()
    pin_cfg = str(st.session_state.get("pin_gerencia_act", "9482")).strip()
    correos_cfg = {x.strip().lower() for x in str(st.session_state.get("correos_gerencia_act", "gerencia@empresa.com")).split(",") if x.strip()}
    return (c in correos_cfg) and (str(pin_in or "").strip() == pin_cfg) and (len(pin_cfg) >= 4)

def registrar_aprobacion_gerencia(tx_id, correo_gerencia, pin_hash, motivo=""):
    tx = norm_mayus_limpio(tx_id)
    if not tx:
        return False
    data = cargar_aprobaciones_gerencia()
    data[tx] = {"correo": str(correo_gerencia or "").strip().lower(), "pin_hash": str(pin_hash or ""), "motivo": str(motivo or "").strip(), "estado": "APROBADO", "ts": datetime.datetime.now().isoformat(timespec="seconds")}
    carp = os.path.dirname(GERENCIA_APROB_JSON)
    if carp:
        os.makedirs(carp, exist_ok=True)
    with open(GERENCIA_APROB_JSON, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    return True

def sincronizar_gs_a_json(forzar_refresco=False):
    if forzar_refresco:
        try:
            leer_gs.clear()
        except Exception:
            pass
    regs_gs = leer_gs()
    if not isinstance(regs_gs, list) or not regs_gs:
        return 0, 0
    regs_validos = [r for r in regs_gs if isinstance(r, dict) and norm_mayus_limpio(r.get("ID_Tx", ""))]
    if not regs_validos:
        return 0, 0
    regs_actuales = []
    if os.path.exists(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                d = json.load(f)
                if isinstance(d, list):
                    regs_actuales = d
        except Exception as e:
            log_err(f"Sync GS leer JSON: {e}", origen="SYNC_GS")
    vistos = {norm_mayus_limpio(x.get("ID_Tx", "")) for x in regs_actuales if isinstance(x, dict) and norm_mayus_limpio(x.get("ID_Tx", ""))}
    _idx_loc={norm_mayus_limpio(x.get("ID_Tx","")): x for x in regs_actuales if isinstance(x,dict) and norm_mayus_limpio(x.get("ID_Tx",""))}
    actualizados=0
    agregados = 0
    pares_tocados = set()
    for r in regs_validos:
        tx = norm_mayus_limpio(r.get("ID_Tx", ""))
        if not tx: continue
        if tx not in vistos:
            regs_actuales.append(r)
            vistos.add(tx)
            agregados += 1
            pares_tocados.add((str(r.get("Periodo", "")).strip(), norm_bod(r.get("Bodega", "")), norm_mayus_limpio(r.get("COD_SKU", ""))))
        else:
            loc_r=_idx_loc.get(tx)
            if isinstance(loc_r,dict):
                est_l=str(loc_r.get("ESTADO","")).strip().upper(); tm_l=str(loc_r.get("TM-MICRO","")).strip().upper()
                _aprob_ger = cargar_aprobaciones_gerencia()
                if est_l=="APROBADO" or tm_l=="APROBADO" or tx in _aprob_ger:
                    loc_r["ESTADO"]="APROBADO"; loc_r["TM-MICRO"]="APROBADO"; continue
                gs_aut=(str(r.get("ESTADO","")).strip().upper()=="AUTORIZADO" or str(r.get("Estado_Auditoria","")).strip().upper()=="AUTORIZADO" or str(r.get("TM-MICRO","")).strip().upper()=="AUTORIZADO")
                if gs_aut and (est_l!="AUTORIZADO" or tm_l!="AUTORIZADO"):
                    loc_r["Estado_Auditoria"]="AUTORIZADO"; loc_r["TM-MICRO"]="AUTORIZADO"
                    if est_l not in {"CUADRADO (OK)","AUTORIZADO"}: loc_r["ESTADO"]="AUTORIZADO"
                    actualizados += 1
    if agregados > 0 or actualizados > 0:
        carpeta_json = os.path.dirname(json_path)
        if carpeta_json:
            os.makedirs(carpeta_json, exist_ok=True)
        with open(json_path, "w", encoding="utf-8") as f:
            json.dump(regs_actuales, f, indent=2, ensure_ascii=False)
        for _per, _bod, _sku in pares_tocados:
            if _per and _bod and _sku:
                _teo_ref = next((num_es(x.get("QSA_Teorico", 0), max_abs=1e12) for x in regs_actuales if str(x.get("Periodo", "")).strip() == _per and norm_bod(x.get("Bodega", "")) == _bod and norm_mayus_limpio(x.get("COD_SKU", "")) == _sku), 0.0)
                consolidar_estado_sku_en_json(_per, _bod, _sku, _teo_ref)
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                _d2 = json.load(f)
                if isinstance(_d2, list):
                    regs_actuales = _d2
        except Exception:
            pass
    st.session_state["mem_regs"] = regs_actuales
    return agregados, len(regs_validos)


def datos_combinados(incluir_gs=False):
    loc = cargar_json()
    res, vistos = [], set()
    for r in loc:
        if isinstance(r, dict):
            k = _clave_dedup(r)
            if k not in vistos:
                vistos.add(k)
                res.append(r)
    if incluir_gs:
        for r in leer_gs():
            if isinstance(r, dict):
                k = _clave_dedup(r)
                if k not in vistos:
                    vistos.add(k)
                    res.append(r)
    return res


def construir_respaldo_desde_historial(regs_fuente):
    ficha_sku = {}
    teo_bod_sku = {}
    if not isinstance(regs_fuente, list):
        return ficha_sku, teo_bod_sku
    for r in regs_fuente:
        if not isinstance(r, dict):
            continue
        sku_n = norm_mayus_limpio(r.get("COD_SKU", ""))
        if not sku_n:
            continue
        bod_n = norm_bod(r.get("Bodega", ""))
        ficha_sku.setdefault(sku_n, {})
        for campo in ["LINEA DE INVENTARIO", "PROVEEDOR", "ALTERNO", "DESCRIPCIÓN", "UNIDAD"]:
            val_s = norm_mayus_limpio(r.get(campo, "")) if campo in {"PROVEEDOR", "ALTERNO", "UNIDAD"} else str(r.get(campo, "") or "").strip()
            if val_s:
                ficha_sku[sku_n][campo] = val_s
        cu_v = limpiar_costo_unit(r.get("COSTO UNITARIO", 0))
        if cu_v > 0:
            ficha_sku[sku_n]["COSTO UNITARIO"] = cu_v
        teo_v = num_es(r.get("QSA_Teorico", 0), max_abs=1e12)
        if bod_n and teo_v > 0:
            teo_bod_sku[(bod_n, sku_n)] = teo_v
    return ficha_sku, teo_bod_sku


def prep_df(regs):
    if not regs:
        return pd.DataFrame(columns=COLS_REP)
    df = pd.DataFrame(regs)
    for c in COLS_REP:
        if c not in df.columns:
            df[c] = ""
    df["Bodega"] = df["Bodega"].apply(norm_bod)
    df["Ubicacion"] = df["Ubicacion"].apply(norm_mayus_limpio)
    df["Ciudad"] = df["Ciudad"].apply(norm_mayus_limpio)
    df["Periodo"] = df["Periodo"].astype(str).str.strip()
    df["Correo_Usuario"] = df["Correo_Usuario"].astype(str).str.strip().str.lower()
    df["COD_SKU"] = df["COD_SKU"].apply(norm_mayus_limpio)
    df["ABCXYZ"] = df["ABCXYZ"].apply(norm_mayus_limpio)
    df["PROVEEDOR"] = df["PROVEEDOR"].apply(norm_mayus_limpio)
    df["ESTADO"] = df["ESTADO"].apply(norm_est)
    df["Estado_Auditoria"] = df["Estado_Auditoria"].astype(str).str.strip().str.upper().replace({"NAN": "", "NONE": ""})
    for nc in ["Q", "QSA_Teorico", "DIFERENCIA"]:
        df[nc] = df[nc].apply(lambda x: num_es(x, max_abs=1e12))
    _mask_dif_sin_est = (df["Estado_Auditoria"] == "") & (df["DIFERENCIA"] != 0)
    df.loc[_mask_dif_sin_est, "Estado_Auditoria"] = "EN_REVISION"
    df["Estado_Reverso"] = [norm_estado_rev(er, qv) for er, qv in zip(df["Estado_Reverso"], df["Q"])]
    df["COSTO UNITARIO"] = df["COSTO UNITARIO"].apply(limpiar_costo_unit)
    df["COSTO TOTAL"] = df["COSTO TOTAL"].apply(lambda x: num_es(x, max_abs=1e11))
    df["COSTO DIF"] = df["COSTO DIF"].apply(lambda x: num_es(x, max_abs=1e11))
    return df[COLS_REP].copy()


def consolidar_df_por_sku(df_in):
    cols_out = [
        "Periodo", "Ciudad", "Bodega", "COD_SKU", "ABCXYZ", "DESCRIPCIÓN", "PROVEEDOR",
        "Tx_Count", "Q_Neta", "QSA_Teorico", "Diferencia_Neta", "Estado_Neto",
        "Costo_Unitario", "Costo_Total_Neto", "Costo_Dif_Neto",
    ]
    if df_in is None or df_in.empty:
        return pd.DataFrame(columns=cols_out)
    if "ESTADO" not in df_in.columns: df_in = df_in.assign(ESTADO="")
    for c, v in [("Periodo", ""), ("Bodega", ""), ("COD_SKU", ""), ("Q", 0.0), ("QSA_Teorico", 0.0)]:
        if c not in df_in.columns: df_in = df_in.assign(**{c: v})
    df_of = df_in[~df_in["ESTADO"].isin(["PENDIENTE_REVERSO", "REVERSO_RECHAZADO"])].copy()
    if df_of.empty:
        return pd.DataFrame(columns=cols_out)

    filas = []
    for (per_k, bod_k, sku_k), grp in df_of.groupby(["Periodo", "Bodega", "COD_SKU"], as_index=False):
        q_neta = round(float(grp["Q"].sum()), 4)
        q_teo = float(grp["QSA_Teorico"].max())
        _col_cu = next((c for c in ["COSTO UNITARIO", "CU", "COSTO_UNITARIO"] if c in grp.columns), None)
        _s_cu = pd.to_numeric(grp[_col_cu], errors="coerce").dropna() if _col_cu else None
        cu = float(_s_cu.max()) if (_s_cu is not None and not _s_cu.empty) else 0.0
        dif_neta, est_neto, c_tot_neto, c_dif_neto, cu_limp = calcular_dif_estado_costo(
            q_neta, q_teo, q_neta, cu, est_rev="NO_APLICA"
        )
        filas.append({
            "Periodo": per_k,
            "Ciudad": str(grp["Ciudad"].iloc[-1] or "") if "Ciudad" in grp.columns else ("QUITO" if str(bod_k).strip() in ("01", "05") else ("GUAYAQUIL" if str(bod_k).strip() == "03" else "")),
            "Bodega": bod_k,
            "COD_SKU": sku_k,
            "ABCXYZ": norm_mayus_limpio(grp["ABCXYZ"].iloc[-1] or "") if "ABCXYZ" in grp.columns else "",
            "DESCRIPCIÓN": str((grp["DESCRIPCIÓN"].iloc[-1] if "DESCRIPCIÓN" in grp.columns else (grp["DESCRIPCION"].iloc[-1] if "DESCRIPCION" in grp.columns else "")) or ""),
            "PROVEEDOR": norm_mayus_limpio(grp["PROVEEDOR"].iloc[-1] or "") if "PROVEEDOR" in grp.columns else "",
            "Tx_Count": int(len(grp)),
            "Q_Neta": q_neta,
            "QSA_Teorico": q_teo,
            "Diferencia_Neta": dif_neta,
            "Estado_Neto": est_neto,
            "Costo_Unitario": cu_limp,
            "Costo_Total_Neto": c_tot_neto,
            "Costo_Dif_Neto": c_dif_neto,
        })
    return pd.DataFrame(filas)


def _formatear_celda_texto(val, col_name=""):
    if isinstance(val, (int, float)):
        cn = col_name.upper()
        if "UNITARIO" in cn:
            return fmt_moneda_ec(val, dec=4)
        if "COSTO" in cn or "USD" in cn or "FACT" in cn or "VALOR_INV" in cn or "SCORE" in cn:
            return fmt_moneda_ec(val, dec=2)
        if "PCT" in cn:
            return f"{fmt_miles_comas(val, dec=1)}%"
        if float(val).is_integer():
            return fmt_miles_comas(val, dec=0)
        return fmt_miles_comas(val, dec=2)
    return str(val or "")


def resolver_col_bodega(nac_rows, bod):
    bod_n = norm_bod(bod)
    if nac_rows and len(nac_rows) > 0 and nac_rows[0]:
        for idx, h in enumerate(nac_rows[0]):
            hn = norm_mayus_limpio(h)
            if hn == bod_n or hn.endswith(" " + bod_n) or hn.startswith(bod_n + " ") or f"BOD {bod_n}" in hn or f"BODEGA {bod_n}" in hn:
                return idx
    return MAPEO_BOD_COL.get(bod_n, 5)


def sku_habilitado_movimiento(row, muestreo=True):
    if not muestreo:
        return True
    if IDX_COL_V >= len(row):
        return True
    val_v = norm_mayus_limpio(row[IDX_COL_V])
    if not val_v or val_v in ["SIN MOV", "SIN_MOV", "NONE", "NAN", "0"]:
        return False
    return True


def resolver_costo_cascada(row_nac, info_sku=None, tope_costo=MAX_COSTO_UNIT):
    info = info_sku if isinstance(info_sku, dict) else {}
    if row_nac and IDX_COL_W < len(row_nac):
        c_nac = num_es(row_nac[IDX_COL_W], max_abs=1e15)
        if 0 < c_nac <= tope_costo:
            return round(c_nac, 4)
    for k, v in info.items():
        ku = str(k or "").upper()
        if "PRECIO" in ku:
            continue
        if any(t in ku for t in ["COSTO", "C(UNT)", "VAL_UNIT", "SUBSKU"]):
            c_m = num_es(v, max_abs=1e15)
            if 0 < c_m <= tope_costo:
                return round(c_m, 4)
    for k, v in info.items():
        ku = str(k or "").upper()
        if "PRECIO" in ku:
            p_v = num_es(v, max_abs=1e15)
            if 0 < p_v <= (tope_costo * 3.0):
                return round(p_v / 3.0, 4)
    return 0.0


def obtener_costo_nac_col_w(row):
    if IDX_COL_W < len(row):
        return resolver_costo_cascada(row, None, tope_costo=MAX_COSTO_UNIT)
    return 0.0


def _escanear_nac_bod(nac_rows, dict_maestro, idx_b, usar_muestreo):
    res_set, res_desc = set(), {}
    if nac_rows and len(nac_rows) > 1:
        for row in nac_rows[1:]:
            if not row or len(row) == 0 or row[0] is None:
                continue
            sv = norm_mayus_limpio(row[0])
            if not sv or sv in ["NONE", "NAN"]:
                continue
            if not sku_habilitado_movimiento(row, muestreo=usar_muestreo):
                continue
            saldo_bod = num_es(row[idx_b], max_abs=1e12) if idx_b < len(row) else 0.0
            if saldo_bod > 0:
                res_set.add(sv)
                if sv not in res_desc:
                    res_desc[sv] = next((v for k, v in dict_maestro.get(sv, {}).items() if "DESC" in k), "")
    return res_set, res_desc


def obtener_skus_teoricos_bodega(nac_rows, dict_maestro, bod, muestreo=True, regs_respaldo=None):
    bod_n = norm_bod(bod)
    idx_b = resolver_col_bodega(nac_rows, bod_n)
    skus_set, desc_map = _escanear_nac_bod(nac_rows, dict_maestro, idx_b, muestreo)
    if not skus_set and muestreo:
        skus_set, desc_map = _escanear_nac_bod(nac_rows, dict_maestro, idx_b, False)
    if regs_respaldo:
        for r in regs_respaldo:
            if isinstance(r, dict) and norm_bod(r.get("Bodega", "")) == bod_n:
                sv = norm_mayus_limpio(r.get("COD_SKU", ""))
                teo_v = num_es(r.get("QSA_Teorico", r.get("Q(SA) TEÓRICO", r.get("Q(SA) TEORICO", 0))), max_abs=1e12)
                if sv and (teo_v > 0 or not skus_set):
                    skus_set.add(sv)
                    if sv not in desc_map:
                        desc_map[sv] = str(r.get("DESCRIPCIÓN", "") or dict_maestro.get(sv, {}).get("DESCRIPCIÓN", "") or "").strip()
    return sorted(skus_set), desc_map


def contar_teoricos_bodega(nac_rows, bod, muestreo=True):
    skus, _ = obtener_skus_teoricos_bodega(nac_rows, {}, bod, muestreo=muestreo)
    return len(skus)


def construir_metricas_avance(df, nac_rows, muestreo=True):
    if df.empty:
        return []
    filas = []
    if "Correo_Usuario" not in df.columns: df = df.assign(Correo_Usuario="")
    if "ESTADO" not in df.columns: df = df.assign(ESTADO="")
    for c, v in [("Periodo", ""), ("Bodega", "")]:
        if c not in df.columns: df = df.assign(**{c: v})
    for (per_k, bod_k, cus_k), grp in df.groupby(["Periodo", "Bodega", "Correo_Usuario"]):
        grp_ok = grp[~grp["ESTADO"].isin(["PENDIENTE_REVERSO", "REVERSO_RECHAZADO"])]
        df_sku_u = consolidar_df_por_sku(grp_ok)
        teo_skus = contar_teoricos_bodega(nac_rows, bod_k, muestreo=muestreo)
        cont_skus = int(df_sku_u["COD_SKU"].nunique()) if not df_sku_u.empty else 0
        pend_skus = max(teo_skus - cont_skus, 0) if teo_skus > 0 else 0
        pct_avance = round((cont_skus / teo_skus) * 100.0, 2) if teo_skus > 0 else 0.0
        filas.append([
            str(per_k), str(bod_k), str(cus_k), int(len(grp_ok)), int(teo_skus), int(cont_skus),
            int(pend_skus), float(pct_avance), round(float(df_sku_u["Q_Neta"].sum()), 2) if not df_sku_u.empty else 0.0,
            int((df_sku_u["Estado_Neto"] == "SOBRANTE").sum()) if not df_sku_u.empty else 0,
            int((df_sku_u["Estado_Neto"] == "FALTANTE").sum()) if not df_sku_u.empty else 0,
            int((df_sku_u["Estado_Neto"] == "CUADRADO (OK)").sum()) if not df_sku_u.empty else 0,
            round(float(df_sku_u["Costo_Total_Neto"].sum()), 2) if not df_sku_u.empty else 0.0,
            round(float(df_sku_u["Costo_Dif_Neto"].sum()), 2) if not df_sku_u.empty else 0.0,
        ])
    return filas


def construir_resumen_bodega(df, nac_rows, muestreo=True, bodega_filtro="TODAS"):
    bodegas_iter = [norm_bod(bodega_filtro)] if bodega_filtro != "TODAS" else BODEGAS_OFICIALES
    filas = []
    for bod_k in bodegas_iter:
        grp_all = df[df["Bodega"] == bod_k] if not df.empty else pd.DataFrame(columns=COLS_REP)
        grp = grp_all[~grp_all["ESTADO"].isin(["PENDIENTE_REVERSO", "REVERSO_RECHAZADO"])] if not grp_all.empty else grp_all
        df_sku_u = consolidar_df_por_sku(grp)
        teo_skus = contar_teoricos_bodega(nac_rows, bod_k, muestreo=muestreo)
        cont_skus = int(df_sku_u["COD_SKU"].nunique()) if not df_sku_u.empty else 0
        pend_skus = max(teo_skus - cont_skus, 0) if teo_skus > 0 else 0
        pct_avance = round((cont_skus / teo_skus) * 100.0, 1) if teo_skus > 0 else 0.0
        if not grp_all.empty or bodega_filtro != "TODAS":
            filas.append({
                "Bodega": bod_k,
                "SKU_Teoricos": teo_skus,
                "SKU_Contados": cont_skus,
                "SKU_Pendientes": pend_skus,
                "Avance_Pct": pct_avance,
                "Tx": int(len(grp)),
                "Cantidad_Q": round(float(df_sku_u["Q_Neta"].sum()), 2) if not df_sku_u.empty else 0.0,
                "QSA_Teorico_Tot": round(float(df_sku_u["QSA_Teorico"].sum()), 2) if not df_sku_u.empty else 0.0,
                "Diferencia_Q_Tot": round(float(df_sku_u["Diferencia_Neta"].sum()), 2) if not df_sku_u.empty else 0.0,
                "Sobrantes": int((df_sku_u["Estado_Neto"] == "SOBRANTE").sum()) if not df_sku_u.empty else 0,
                "Faltantes": int((df_sku_u["Estado_Neto"] == "FALTANTE").sum()) if not df_sku_u.empty else 0,
                "Cuadrados": int((df_sku_u["Estado_Neto"] == "CUADRADO (OK)").sum()) if not df_sku_u.empty else 0,
                "Costo_Total_USD": round(float(df_sku_u["Costo_Total_Neto"].sum()), 2) if not df_sku_u.empty else 0.0,
                "Costo_Dif_USD": round(float(df_sku_u["Costo_Dif_Neto"].sum()), 2) if not df_sku_u.empty else 0.0,
            })
    return pd.DataFrame(filas)


def render_svg_barras_comparativas(df_plot, label_col, serie_a, serie_b, titulo, leyenda_a, leyenda_b, color_a="#2563EB", color_b="#94A3B8", es_moneda=False):
    if df_plot is None or df_plot.empty:
        return
    filas = df_plot.head(10).to_dict(orient="records")
    max_v = max(
        [abs(float(r.get(serie_a, 0) or 0)) for r in filas]
        + [abs(float(r.get(serie_b, 0) or 0)) for r in filas]
        + [1.0]
    )
    row_h = 56
    top_pad = 36
    left_w = 180
    bar_max_w = 540
    svg_w = left_w + bar_max_w + 220
    svg_h = top_pad + len(filas) * row_h + 14

    elems = [
        f'<rect x="12" y="8" width="16" height="16" rx="3" fill="{color_a}"/>',
        f'<text x="34" y="21" font-size="15" font-weight="800" fill="#F1F5F9">{html.escape(leyenda_a)}</text>',
        f'<rect x="270" y="8" width="16" height="16" rx="3" fill="{color_b}"/>',
        f'<text x="292" y="21" font-size="15" font-weight="800" fill="#F1F5F9">{html.escape(leyenda_b)}</text>',
    ]
    for i, r in enumerate(filas):
        y = top_pad + i * row_h
        lbl = html.escape(str(r.get(label_col, ""))[:22])
        va = float(r.get(serie_a, 0) or 0)
        vb = float(r.get(serie_b, 0) or 0)
        wa = max(3, int((abs(va) / max_v) * bar_max_w)) if va != 0 else 0
        wb = max(3, int((abs(vb) / max_v) * bar_max_w)) if vb != 0 else 0
        fa = fmt_moneda_ec(va, dec=2) if es_moneda else fmt_miles_comas(va, dec=0 if float(va).is_integer() else 2)
        fb = fmt_moneda_ec(vb, dec=2) if es_moneda else fmt_miles_comas(vb, dec=0 if float(vb).is_integer() else 2)
        elems.append(f'<text x="10" y="{y + 24}" font-size="16" font-weight="800" fill="#F1F5F9">{lbl}</text>')
        elems.append(f'<rect x="{left_w}" y="{y + 4}" width="{wa}" height="17" rx="4" fill="{color_a}"/>')
        elems.append(f'<text x="{left_w + wa + 10}" y="{y + 18}" font-size="15" font-weight="800" fill="#065F46">{html.escape(fa)}</text>')
        elems.append(f'<rect x="{left_w}" y="{y + 25}" width="{wb}" height="17" rx="4" fill="{color_b}"/>')
        elems.append(f'<text x="{left_w + wb + 10}" y="{y + 39}" font-size="15" font-weight="800" fill="#1E3A8A">{html.escape(fb)}</text>')
        elems.append(f'<line x1="10" y1="{y + 50}" x2="{svg_w - 10}" y2="{y + 50}" stroke="#E2E8F0" stroke-width="1"/>')

    svg_html = (
        f'<div class="chart-card notranslate" translate="no"><div class="chart-title">{html.escape(titulo)}</div>'
        f'<svg width="100%" viewBox="0 0 {svg_w} {svg_h}" style="max-width:100%;height:auto;display:block;">'
        + "".join(elems)
        + "</svg></div>"
    )
    st.markdown(svg_html, unsafe_allow_html=True)


def render_svg_barras_simples(df_plot, label_col, val_col, titulo, color_pos="#16A34A", color_neg="#DC2626", es_moneda=False):
    if df_plot is None or df_plot.empty:
        return
    filas = df_plot.head(10).to_dict(orient="records")
    max_v = max([abs(float(r.get(val_col, 0) or 0)) for r in filas] + [1.0])
    row_h = 42
    left_w = 210
    bar_max_w = 510
    svg_w = left_w + bar_max_w + 220
    svg_h = len(filas) * row_h + 14
    elems = []
    for i, r in enumerate(filas):
        y = 8 + i * row_h
        lbl = html.escape(str(r.get(label_col, ""))[:24])
        v = float(r.get(val_col, 0) or 0)
        w = max(3, int((abs(v) / max_v) * bar_max_w)) if v != 0 else 0
        col_b = color_neg if v < 0 else color_pos
        fv = fmt_moneda_ec(v, dec=2) if es_moneda else fmt_miles_comas(v, dec=0 if float(v).is_integer() else 2)
        col_txt = "#991B1B" if v < 0 else "#065F46"
        elems.append(f'<text x="10" y="{y + 22}" font-size="15.5" font-weight="800" fill="#111827">{lbl}</text>')
        elems.append(f'<rect x="{left_w}" y="{y + 6}" width="{w}" height="22" rx="4" fill="{col_b}"/>')
        elems.append(f'<text x="{left_w + w + 10}" y="{y + 22}" font-size="15" font-weight="800" fill="{col_txt}">{html.escape(fv)}</text>')
    st.markdown(
        f'<div class="chart-card notranslate" translate="no"><div class="chart-title">{html.escape(titulo)}</div>'
        f'<svg width="100%" viewBox="0 0 {svg_w} {svg_h}" style="max-width:100%;height:auto;display:block;">'
        + "".join(elems)
        + "</svg></div>",
        unsafe_allow_html=True,
    )


def render_graficos_avance_operativo(df_bod_av):
    st.markdown("#### Gráficos Ejecutivos Totales (Escalables para 5.000+ SKUs)")
    if df_bod_av is None or df_bod_av.empty:
        return

    render_svg_barras_comparativas(
        df_bod_av, "Bodega", "SKU_Contados", "SKU_Teoricos",
        "Totales de SKUs: Auditados vs. Teóricos por Bodega",
        "SKUs Contados", "SKUs Teóricos",
        color_a="#16A34A", color_b="#1E3A8A", es_moneda=False,
    )
    render_svg_barras_comparativas(
        df_bod_av, "Bodega", "Cantidad_Q", "QSA_Teorico_Tot",
        "Totales en Cantidades (Unidades): Q Contada vs. QSA Teórico",
        "Q Física Contada", "QSA Teórico Total",
        color_a="#2563EB", color_b="#64748B", es_moneda=False,
    )
    render_svg_barras_comparativas(
        df_bod_av, "Bodega", "Costo_Total_USD", "Costo_Dif_USD",
        "Totales en Valores (USD): Valor Contado vs. Impacto Diferencia",
        "Valor Total Contado", "Impacto Dif. Neto",
        color_a="#0284C7", color_b="#F59E0B", es_moneda=True,
    )


def render_tabla_segura(df_in, cols, max_filas=50):
    _adm_tbl = bool(globals().get("es_admin", False))
    if not _adm_tbl and cols:
        _pat_cost = re.compile(r"(COSTO|USD)", re.IGNORECASE)
        cols = [c for c in cols if not _pat_cost.search(str(c))]
        if df_in is not None and hasattr(df_in, "columns"):
            _drop_cols = [c for c in df_in.columns if _pat_cost.search(str(c))]
            if _drop_cols:
                df_in = df_in.drop(columns=_drop_cols, errors="ignore")
    if df_in is None or df_in.empty:
        st.info("No hay registros disponibles con los filtros actuales.")
        return
    sub = df_in[cols].head(max_filas)
    ths = "".join(f"<th>{html.escape(str(c))}</th>" for c in cols)
    trs = []
    for row in sub.to_dict(orient="records"):
        tds = [f"<td>{html.escape(_formatear_celda_texto(row.get(c, ''), c))}</td>" for c in cols]
        trs.append(f"<tr>{''.join(tds)}</tr>")
    st.markdown(
        f'<div class="notranslate" translate="no" style="overflow-x:auto;border-radius:8px;border:1px solid #CBD5E1;margin-top:6px;margin-bottom:10px;"><table class="tf-table"><thead><tr>{ths}</tr></thead><tbody>{"".join(trs)}</tbody></table></div>',
        unsafe_allow_html=True,
    )
    if len(df_in) > max_filas:
        st.caption(f"Mostrando las {max_filas} filas más recientes de {len(df_in)} registros filtrados.")


def _inyectar_sku_y_enfocar_cantidad(codigo):
    limpio = norm_mayus_limpio(codigo)
    if not limpio:
        return ""
    js_code = f"""
    <script>
    (function() {{
      const cod = {json.dumps(limpio)};
      try {{
        if (navigator.clipboard && navigator.clipboard.writeText) {{
          navigator.clipboard.writeText(cod).catch(() => {{}});
        }}
        const inputs = window.parent.document.querySelectorAll('input[type="text"], input[type="number"]');
        let cantInput = null;
        for (const inp of inputs) {{
          const lbl = (inp.getAttribute("aria-label") || "").toUpperCase();
          if (lbl.includes("COD_SKU") && inp.type === "text") {{
            const nativeSetter = Object.getOwnPropertyDescriptor(window.parent.HTMLInputElement.prototype, "value").set;
            nativeSetter.call(inp, cod);
            inp.dispatchEvent(new Event("input", {{ bubbles: true }}));
            inp.dispatchEvent(new Event("change", {{ bubbles: true }}));
          }} else if (lbl.includes("CANTIDAD (Q)") || lbl.includes("CANTIDAD")) {{
            cantInput = inp;
          }}
        }}
        if (cantInput) {{
          cantInput.scrollIntoView({{ behavior: "smooth", block: "center" }});
          cantInput.focus();
          cantInput.select();
        }}
      }} catch (e) {{}}
    }})();
    </script>
    """
    components.html(js_code, height=0)
    return limpio


def decodificar_sku_desde_imagen_bytes(img_bytes):
    if not img_bytes:
        return ""
    try:
        from PIL import Image
        im = Image.open(io.BytesIO(img_bytes)).convert("L")
        try:
            from pyzbar.pyzbar import decode as pyzbar_decode
            res = pyzbar_decode(im)
            for item in res:
                raw = norm_mayus_limpio(item.data.decode("utf-8", errors="ignore"))
                if raw:
                    return raw
        except Exception:
            pass
    except Exception:
        pass
    return ""


def render_lector_codigos_barras(comp_key):
    html_code = f"""
    <div class="notranslate" translate="no" style="font-family:sans-serif;padding:10px;background:#FFFFFF;border:1px solid #94A3B8;border-radius:8px;color:#0F172A;">
      <div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:8px;">
        <button id="btnStartScan_{comp_key}" type="button" style="padding:9px 13px;background:#0F172A;color:#FFF;border:none;border-radius:6px;font-weight:700;cursor:pointer;">Activar cámara</button>
        <button id="btnSnapScan_{comp_key}" type="button" style="padding:9px 13px;background:#D97706;color:#FFF;border:none;border-radius:6px;font-weight:700;cursor:pointer;">Capturar cuadro ahora</button>
        <button id="btnStopScan_{comp_key}" type="button" style="padding:9px 13px;background:#475569;color:#FFF;border:none;border-radius:6px;font-weight:700;cursor:pointer;">Detener</button>
      </div>
      <div style="position:relative;width:100%;min-height:230px;background:#0F172A;border-radius:8px;overflow:hidden;display:flex;align-items:center;justify-content:center;">
        <video id="vidScan_{comp_key}" playsinline muted style="width:100%;min-height:230px;max-height:310px;object-fit:cover;display:none;"></video>
        <span id="phScan_{comp_key}" style="color:#E2E8F0;font-size:13px;font-weight:700;padding:12px;text-align:center;">Pulsa "Activar cámara" para ver el código de barras en pantalla amplia.</span>
      </div>
      <canvas id="cvsScan_{comp_key}" style="display:none;"></canvas>
      <div style="display:flex;gap:6px;margin-top:8px;align-items:center;">
        <input id="inpManualScan_{comp_key}" type="text" placeholder="Si prefieres, digita/pega SKU y pulsa Usar SKU" style="flex:1;padding:8px 10px;border:1.5px solid #2563EB;background:#FFFFFF;color:#FFFFFF;border-radius:6px;font-weight:700;font-size:13px;" />
        <button id="btnUseManual_{comp_key}" type="button" style="padding:8px 12px;background:#16A34A;color:#FFF;border:none;border-radius:6px;font-weight:700;cursor:pointer;">Usar SKU</button>
      </div>
      <div id="resScan_{comp_key}" style="margin-top:8px;font-size:13px;font-weight:800;color:#FFFFFF;">Listo para escanear. Centra el código y usa "Capturar cuadro ahora" si tarda en leer.</div>
    </div>
    <script src="https://cdn.jsdelivr.net/npm/@zxing/library@0.21.3/umd/index.min.js"></script>
    <script>
    (function() {{
      const btnStart = document.getElementById("btnStartScan_{comp_key}");
      const btnSnap = document.getElementById("btnSnapScan_{comp_key}");
      const btnStop = document.getElementById("btnStopScan_{comp_key}");
      const btnUseManual = document.getElementById("btnUseManual_{comp_key}");
      const inpManual = document.getElementById("inpManualScan_{comp_key}");
      const video = document.getElementById("vidScan_{comp_key}");
      const canvas = document.getElementById("cvsScan_{comp_key}");
      const phScan = document.getElementById("phScan_{comp_key}");
      const statusEl = document.getElementById("resScan_{comp_key}");
      let reader = null;
      let stream = null;
      let activo = false;

      function aplicarCodigo(codigo, detenerCamara) {{
        const limpio = String(codigo || "").trim().toUpperCase();
        if (!limpio) return;
        statusEl.textContent = "LEÍDO: " + limpio + " -> Ingresa Cantidad (Q) y pulsa REGISTRAR.";
        try {{
          if (navigator.clipboard && navigator.clipboard.writeText) {{
            navigator.clipboard.writeText(limpio).catch(() => {{}});
          }}
          const inputs = window.parent.document.querySelectorAll('input[type="text"], input[type="number"]');
          let cantInput = null;
          for (const inp of inputs) {{
            const lbl = (inp.getAttribute("aria-label") || "").toUpperCase();
            if (lbl.includes("COD_SKU") && inp.type === "text") {{
              const nativeSetter = Object.getOwnPropertyDescriptor(window.parent.HTMLInputElement.prototype, "value").set;
              nativeSetter.call(inp, limpio);
              inp.dispatchEvent(new Event("input", {{ bubbles: true }}));
              inp.dispatchEvent(new Event("change", {{ bubbles: true }}));
            }} else if (lbl.includes("CANTIDAD (Q)") || lbl.includes("CANTIDAD")) {{
              cantInput = inp;
            }}
          }}
          if (cantInput) {{
            cantInput.scrollIntoView({{ behavior: "smooth", block: "center" }});
            cantInput.focus();
            cantInput.select();
          }}
        }} catch(e) {{}}
        if (detenerCamara !== false) {{
          detener();
        }}
      }}

      function detener() {{
        activo = false;
        try {{ if (reader) {{ reader.reset(); }} }} catch(e) {{}}
        if (stream) {{
          stream.getTracks().forEach(t => t.stop());
          stream = null;
        }}
        video.style.display = "none";
        phScan.style.display = "block";
      }}

      async function capturarCuadro() {{
        if (!stream || video.readyState < 2) {{
          statusEl.textContent = "Primero activa la cámara para capturar un cuadro.";
          return;
        }}
        const w = video.videoWidth || 1280;
        const h = video.videoHeight || 720;
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext("2d");
        ctx.drawImage(video, 0, 0, w, h);
        const dataUrl = canvas.toDataURL("image/png");
        let detectado = "";
        try {{
          if ("BarcodeDetector" in window) {{
            const det = new window.BarcodeDetector({{ formats: ["code_128", "code_39", "ean_13", "ean_8", "upc_a", "upc_e", "qr_code", "itf", "codabar"] }});
            const codes = await det.detect(canvas);
            if (codes && codes.length > 0 && codes[0].rawValue) {{
              detectado = codes[0].rawValue;
            }}
          }}
        }} catch(e) {{}}
        if (!detectado && window.ZXing && window.ZXing.BrowserMultiFormatReader) {{
          try {{
            const tmpReader = new window.ZXing.BrowserMultiFormatReader();
            const res = await tmpReader.decodeFromImageUrl(dataUrl);
            if (res && res.text) {{
              detectado = res.text;
            }}
          }} catch(e) {{}}
        }}
        if (detectado) {{
          aplicarCodigo(detectado, true);
        }} else {{
          const sug = (inpManual.value || "").trim().toUpperCase();
          if (sug) {{
            aplicarCodigo(sug, true);
          }} else {{
            statusEl.textContent = "Cuadro capturado sin lectura automática: acerca más el código o escríbelo arriba y pulsa Usar SKU.";
            inpManual.focus();
          }}
        }}
      }}

      async function iniciar() {{
        detener();
        activo = true;
        if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {{
          statusEl.textContent = "Sin acceso directo a cámara. Digita el SKU arriba o usa Foto Evidencia.";
          return;
        }}
        try {{
          stream = await navigator.mediaDevices.getUserMedia({{
            video: {{
              facingMode: {{ ideal: "environment" }},
              width: {{ ideal: 1280 }},
              height: {{ ideal: 720 }}
            }},
            audio: false
          }});
          video.srcObject = stream;
          phScan.style.display = "none";
          video.style.display = "block";
          await video.play();
          statusEl.textContent = "Cámara activa: enfoca el código o pulsa Capturar cuadro ahora.";

          if (window.ZXing && window.ZXing.BrowserMultiFormatReader) {{
            reader = new window.ZXing.BrowserMultiFormatReader();
            reader.decodeFromVideoElementContinuously(video, (result, err) => {{
              if (!activo) return;
              if (result && result.text) {{
                aplicarCodigo(result.text, true);
              }}
            }});
          }} else if ("BarcodeDetector" in window) {{
            const det = new window.BarcodeDetector({{ formats: ["code_128", "code_39", "ean_13", "ean_8", "upc_a", "upc_e", "qr_code", "itf"] }});
            const iv = setInterval(async () => {{
              if (!activo || video.readyState < 2) return;
              try {{
                const codes = await det.detect(video);
                if (codes && codes.length > 0 && codes[0].rawValue) {{
                  clearInterval(iv);
                  aplicarCodigo(codes[0].rawValue, true);
                }}
              }} catch(e) {{}}
            }}, 300);
          }}
        }} catch(err) {{
          statusEl.textContent = "No se pudo abrir cámara. Digita el SKU arriba o usa Foto Evidencia.";
        }}
      }}

      btnStart.addEventListener("click", iniciar);
      btnSnap.addEventListener("click", capturarCuadro);
      btnStop.addEventListener("click", detener);
      btnUseManual.addEventListener("click", () => aplicarCodigo(inpManual.value, false));
    }})();
    </script>
    """
    components.html(html_code, height=430)


def excel_bytes(df, nac_rows=None, muestreo=True):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DetalleTomaFisica"
    fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    font = Font(color="FFFFFF", bold=True, size=11)
    ws.append(list(df.columns))
    for i in range(1, len(df.columns) + 1):
        cell = ws.cell(row=1, column=i)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for r_vals in df.itertuples(index=False, name=None):
        ws.append(list(r_vals))
        for c_idx, cname in enumerate(df.columns, start=1):
            c = ws.cell(row=ws.max_row, column=c_idx)
            if cname in {"Bodega", "COD_SKU", "ALTERNO", "ID_Tx", "Ubicacion", "PROVEEDOR", "ABCXYZ"}:
                c.number_format = "@"
                if c.value is not None:
                    c.value = norm_mayus_limpio(c.value)
            elif cname == "COSTO UNITARIO":
                c.number_format = "#,##0.0000"
            elif cname in {"COSTO TOTAL", "COSTO DIF", "Q", "QSA_Teorico", "DIFERENCIA"}:
                c.number_format = "#,##0.00"
    for col in ws.columns:
        ml = max((len(str(cell.value or "")) for cell in col), default=10)
        ws.column_dimensions[col[0].column_letter].width = min(max(ml + 3, 12), 45)
    ws.freeze_panes = "A2"

    ws_sku = wb.create_sheet(title="ConsolidadoSKU")
    df_sku_c = consolidar_df_por_sku(df)
    ws_sku.append(list(df_sku_c.columns))
    for i in range(1, len(df_sku_c.columns) + 1):
        cell = ws_sku.cell(row=1, column=i)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for r_vals in df_sku_c.itertuples(index=False, name=None):
        ws_sku.append(list(r_vals))
    ws_sku.freeze_panes = "A2"

    ws_av = wb.create_sheet(title="MetricasAvance")
    av_cols = [
        "Periodo", "Bodega", "Custodio", "Registros_Tx", "SKU_Teoricos",
        "SKU_Contados", "SKU_Pendientes", "Avance_Pct", "Cantidad_Q",
        "Sobrantes", "Faltantes", "Cuadrados", "Costo_Total", "Costo_Dif_Total"
    ]
    ws_av.append(av_cols)
    for i in range(1, len(av_cols) + 1):
        cell = ws_av.cell(row=1, column=i)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for r_vals in construir_metricas_avance(df, nac_rows or [], muestreo=muestreo):
        ws_av.append(r_vals)
    for r_i in range(2, ws_av.max_row + 1):
        ws_av.cell(row=r_i, column=2).number_format = "@"
        for col_num in [8, 9, 13, 14]:
            ws_av.cell(row=r_i, column=col_num).number_format = "#,##0.00"
    for col in ws_av.columns:
        ml = max((len(str(cell.value or "")) for cell in col), default=12)
        ws_av.column_dimensions[col[0].column_letter].width = min(max(ml + 3, 14), 30)
    ws_av.freeze_panes = "A2"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def _parsear_filas_a_maestro_y_nac(filas):
    dm, nac = {}, []
    if not filas or len(filas) < 2:
        return dm, nac
    cab = [norm_mayus_limpio(c) if c is not None else "" for c in filas[0]]
    ck = next((i for i, h in enumerate(cab) if any(k in h for k in ["COD_SKU", "CODSKU", "SKU", "CODIGO", "CÓDIGO", "ART"])), 0)
    for row in filas[1:]:
        if not row or len(row) <= ck:
            continue
        sv = norm_mayus_limpio(row[ck])
        if not sv or sv in ["NONE", "NAN", "CODIGO", "COD_SKU"]:
            continue
        dm.setdefault(sv, {})
        bods_vistas = set()
        for i, val in enumerate(row):
            if i < len(cab) and cab[i] and val is not None:
                vs = str(val).strip()
                if vs and not vs.startswith("#") and vs.upper() not in ["NONE", "NAN"]:
                    if cab[i] not in dm[sv] or not dm[sv][cab[i]]:
                        dm[sv][cab[i]] = vs
        if "NOMBRE" in dm[sv] and not dm[sv].get("DESCRIPCIÓN"):
            dm[sv]["DESCRIPCIÓN"] = dm[sv]["NOMBRE"]
        if "UND" in dm[sv] and not dm[sv].get("UNIDAD"):
            dm[sv]["UNIDAD"] = dm[sv]["UND"]
        if "ARCHIVO RENFACT INVENTARIO" in dm[sv] and not dm[sv].get("LÍNEA DE INVENTARIO"):
            dm[sv]["LÍNEA DE INVENTARIO"] = dm[sv]["ARCHIVO RENFACT INVENTARIO"]
        fila_nac = [""] * max(len(row), 25)
        fila_nac[0] = sv
        for i, val in enumerate(row):
            if i < len(fila_nac) and val is not None:
                fila_nac[i] = val
        for i, h in enumerate(cab):
            if i < len(row) and row[i] is not None:
                vs_cell = str(row[i]).strip()
                nb = norm_bod(h)
                if nb in MAPEO_BOD_COL and nb not in bods_vistas and vs_cell != "":
                    fila_nac[MAPEO_BOD_COL[nb]] = row[i]
                    bods_vistas.add(nb)
                if "TOTAL" in h and "DISPONIBLE" in h and IDX_TOTAL_NAC < len(fila_nac) and vs_cell != "":
                    fila_nac[IDX_TOTAL_NAC] = row[i]
                if ("UNIT" in h or h in ["COSTO", "W", "P_UNIT", "P.U."]) and "TOTAL" not in h and vs_cell != "":
                    fila_nac[IDX_COL_W] = row[i]
                if (h in ["V", "MOV", "HAB", "MUESTREO"] or "RENFACT" in h) and vs_cell != "":
                    fila_nac[IDX_COL_V] = row[i]
        nac.append(fila_nac)
    if nac:
        enc_nac = [""] * 25
        enc_nac[0] = "COD_SKU"
        for b_k, col_i in MAPEO_BOD_COL.items():
            if col_i < len(enc_nac):
                enc_nac[col_i] = b_k
        if IDX_TOTAL_NAC < len(enc_nac):
            enc_nac[IDX_TOTAL_NAC] = "TOTAL_NAC"
        if IDX_COL_V < len(enc_nac):
            enc_nac[IDX_COL_V] = "V"
        if IDX_COL_W < len(enc_nac):
            enc_nac[IDX_COL_W] = "COSTO"
        nac = [enc_nac] + nac
    return dm, nac


@st.cache_data(ttl=120, show_spinner=False)
def _normalizar_sku_clave(v):
    txt = str(v or "").strip().upper()
    if txt.endswith(".0"):
        txt = txt[:-2]
    return txt.lstrip("0") or txt


@st.cache_data(ttl=600, show_spinner=False)
def _cargar_sku_maestro_lineas_cached_impl(url_maestro):
    mapa_lineas = {}
    r = requests.get(url_maestro, headers={"User-Agent": "Mozilla/5.0"}, verify=False, timeout=6, allow_redirects=True)
    if r.status_code == 200:
        reader = csv.reader(io.StringIO(r.text or ""))
        filas = [row for row in reader if any(str(c or "").strip() for c in row)]
        if len(filas) >= 2:
            enc = [norm_mayus_limpio(c) for c in filas[0]]
            idx_linea = next(
                (i for i, h in enumerate(enc) if any(k in h for k in ["LINEA DE INVENTARIO", "LINEA", "CATEGORIA", "FAMILIA", "GRUPO"])),
                1,
            )
            for row in filas[1:]:
                if not row:
                    continue
                sku_raw = str(row[0] or "").strip()
                if not sku_raw:
                    continue
                linea_val = norm_mayus_limpio(row[idx_linea]) if idx_linea < len(row) else ""
                if not linea_val or linea_val in {"SIN MOV", "SIN_MOV", "NONE", "NAN", "0"}:
                    continue
                for k in {sku_raw.upper(), _normalizar_sku_clave(sku_raw)}:
                    if k:
                        mapa_lineas.setdefault(k, linea_val)
    return mapa_lineas

@st.cache_data(ttl=600, show_spinner=False)
def _cargar_sku_maestro_lineas_cached(url_maestro):
    return _cargar_sku_maestro_lineas_cached_impl(url_maestro)

def cargar_sku_maestro_lineas(url_gs=""):
    u = str(url_gs or "").strip()
    base_id = "18wP5AIAaJU1zSMu5GSza7wOmMyZwpYWd1CxlFwBeW5M"
    if "docs.google.com/spreadsheets/d/" in u:
        base_id = u.split("/d/", 1)[1].split("/", 1)[0]
    url_maestro = f"https://docs.google.com/spreadsheets/d/{base_id}/gviz/tq?tqx=out:csv&sheet=SKU_Maestro"
    try:
        return dict(_cargar_sku_maestro_lineas_cached(url_maestro))
    except Exception as e:
        log_err(f"SKU_Maestro lineas: {e}", origen="SKU_MAESTRO")
        return {}


def resolver_linea_inventario(val_actual, cod_sku, mapa_lineas=None):
    limpio = norm_mayus_limpio(val_actual)
    if limpio and limpio not in {"SIN MOV", "SIN_MOV", "NONE", "NAN", "0"}:
        return limpio
    if mapa_lineas:
        for k in {str(cod_sku or "").strip().upper(), _normalizar_sku_clave(cod_sku)}:
            if k and mapa_lineas.get(k):
                return mapa_lineas[k]
    return limpio or "SIN MOV"


@st.cache_data(ttl=7200, show_spinner=False)
def cargar_fuente_gs_externa(url_gs):
    u = str(url_gs or "").strip()
    if not u or "/export?format=csv" in u:
        _bid = u.split("/d/", 1)[1].split("/", 1)[0] if "/d/" in u else "18wP5AIAaJU1zSMu5GSza7wOmMyZwpYWd1CxlFwBeW5M"
        u = f"https://docs.google.com/spreadsheets/d/{_bid}/gviz/tq?tqx=out:csv&sheet=NAC_Maestro"
    elif "docs.google.com/spreadsheets/d/" in u and "sheet=" not in u and "gid=" not in u:
        base_id = u.split("/d/", 1)[1].split("/", 1)[0]
        u = f"https://docs.google.com/spreadsheets/d/{base_id}/gviz/tq?tqx=out:csv&sheet=NAC_Maestro"
    elif "/edit" in u and "/export" not in u and "/gviz" not in u:
        u = u.split("/edit", 1)[0] + "/export?format=csv"
    if not u:
        return {}, []
    try:
        r = requests.get(u, headers={"User-Agent": "Mozilla/5.0"}, verify=False, timeout=8, allow_redirects=True)
        if r.status_code != 200:
            return {}, []
        txt = (r.text or "").strip()
        if txt.startswith("[") or txt.startswith("{"):
            data = json.loads(txt)
            filas_raw = data if isinstance(data, list) else next((data[k] for k in ["catalogo", "maestro", "nac", "data", "rows", "items"] if isinstance(data.get(k), list)), [])
            if filas_raw and isinstance(filas_raw[0], dict):
                cols = list(filas_raw[0].keys())
                filas = [cols] + [[d.get(c, "") for c in cols] for d in filas_raw]
                return _parsear_filas_a_maestro_y_nac(filas)
            if filas_raw and isinstance(filas_raw[0], list):
                return _parsear_filas_a_maestro_y_nac(filas_raw)
        reader = csv.reader(io.StringIO(txt))
        filas_csv = [row for row in reader if any(str(c or "").strip() for c in row)]
        return _parsear_filas_a_maestro_y_nac(filas_csv)
    except Exception as e:
        log_err(f"GS Catálogo: {e}", origen="GS_CAT")
        return {}, []


@st.cache_data(show_spinner=False)
def cargar_pivot(p, bytes_subidos=None):
    dm = {}
    wb = None
    try:
        if bytes_subidos:
            wb = openpyxl.load_workbook(io.BytesIO(bytes_subidos), data_only=True)
        elif os.path.exists(p):
            wb = openpyxl.load_workbook(p, data_only=True)
        if wb is None:
            return dm
        for sh in wb.sheetnames:
            rows = list(wb[sh].iter_rows(values_only=True))
            for idx_r, r_try in enumerate(rows[:6]):
                cand = [norm_mayus_limpio(c) if c is not None else "" for c in r_try]
                if any("SKU" in h or "COD" in h or "ART" in h for h in cand):
                    ck = next((i for i, h in enumerate(cand) if "SKU" in h or "COD" in h or "ART" in h), None)
                    if ck is not None:
                        for row in rows[idx_r + 1:]:
                            if len(row) > ck and row[ck] is not None:
                                sv = norm_mayus_limpio(row[ck])
                                if sv and sv not in ["NONE", "NAN"]:
                                    dm.setdefault(sv, {})
                                    for i, val in enumerate(row):
                                        if i < len(cand) and cand[i] and val is not None:
                                            vs = str(val).strip()
                                            if vs and not vs.startswith("#") and vs.upper() not in ["NONE", "NAN"]:
                                                dm[sv][cand[i]] = vs
                    break
    except Exception as e:
        log_err(f"PIVOT: {e}", origen="PIVOT")
    return dm


@st.cache_data(show_spinner=False)
def cargar_nac(p, bytes_subidos=None):
    if not p and not bytes_subidos:
        return []
    try:
        if bytes_subidos:
            wb = openpyxl.load_workbook(io.BytesIO(bytes_subidos), data_only=True)
            return list(wb.active.iter_rows(values_only=True))
        if os.path.exists(p):
            wb = openpyxl.load_workbook(p, data_only=True)
            return list(wb.active.iter_rows(values_only=True))
        return []
    except Exception as e:
        log_err(f"NAC: {e}", origen="NAC")
        return []


# ==============================================================================
# PANEL IZQUIERDO LIMPIO (PERMISOS POR ROL: ADMIN VS CUSTODIO)
# ==============================================================================
def limpiar_controles_bodega():
    st.session_state["cap_v"] = st.session_state.get("cap_v", 0) + 1
    st.session_state["sku_pend_scan"] = ""
    st.session_state["scan_confirmado_cant"] = False
    st.session_state["lote_dia_idx"] = 1
    st.session_state.pop("flt_bod", None)
    st.session_state.pop("flt_ciu", None)


with st.sidebar.expander("1. Operación, Usuario & Bodega", expanded=True):
    _qp = getattr(st, "query_params", {})
    _q_cust = str(_qp.get("cust", "") or "").strip().lower()
    _admins_blk = {"alexpajaritoruiz@icloud.com", "jlogistica.eit@gmail.com"}
    _hdrs = getattr(getattr(st, "context", None), "headers", {}) or {}
    _ip_raw = str(_hdrs.get("x-forwarded-for") or _hdrs.get("x-real-ip") or _hdrs.get("host") or "").split(",")[0].split(":")[0].strip().lower()
    _ips_ok = {"127.0.0.1", "localhost", "::1"} | {x.strip().lower() for x in str(__import__("os").environ.get("TOMAFISICA_IPS_CONFIABLES", "")).split(",") if x.strip()}
    _ip_conf = (_ip_raw in _ips_ok) or (_ip_raw == "")
    _usr_cache = _pl.Path(__file__).resolve().parent / "ultimo_correo_v916.json"
    _c_usr = ""
    if _usr_cache.exists():
        try:
            _c_usr = str(json.loads(_usr_cache.read_text(encoding="utf-8")).get("correo", "") or "").strip().lower()
        except Exception:
            _c_usr = ""
    if not _ip_conf and _q_cust in _admins_blk:
        _q_cust = ""
    if not st.session_state.get("usr_in"):
        if _q_cust and "@" in _q_cust:
            st.session_state["usr_in"] = _q_cust
        elif _ip_conf and "@" in _c_usr:
            st.session_state["usr_in"] = _c_usr
    _def_usr = str(st.session_state.get("usr_in") or "").strip().lower()
    usuario = st.text_input("Correo Usuario / Custodio:", placeholder="tucorreo@dominio.com", key="usr_in").strip().lower()
    if usuario and "@" in usuario and usuario != "tucorreo@dominio.com":
        try:
            if _ip_conf or (usuario not in _admins_blk):
                _usr_cache.write_text(json.dumps({"correo": usuario}, ensure_ascii=False), encoding="utf-8")
            if hasattr(st, "query_params") and (usuario not in _admins_blk):
                st.query_params["cust"] = usuario
        except Exception:
            pass
    st.session_state["usr_act"] = usuario
    _hl_p=_pl.Path(__file__).resolve().parent/"huella_login_custodios.json"
    _hl_d=json.loads(_hl_p.read_text(encoding="utf-8")) if _hl_p.exists() else {}
    if "@" in usuario and usuario!="tucorreo@dominio.com":
        _ts=datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        _hl_d[usuario]={"ultimo_login":_ts,"bodega":st.session_state.get("bod_act",""),"rol":"ADMIN" if str(usuario).strip().lower()=="jlogistica.eit@gmail.com" else "CUSTODIO"}
        _hl_p.write_text(json.dumps(_hl_d,ensure_ascii=False,indent=2),encoding="utf-8")
    es_admin = usuario in {"alexpajaritoruiz@icloud.com", "jlogistica.eit@gmail.com"} or "ALEX" in usuario.upper() or "PAJARI" in usuario.upper()
    _usr_k = (usuario or "").strip().lower()
    _cust_bods = CUSTODIO_BOD.get(_usr_k) or CUSTODIO_BOD.get(usuario)
    if es_admin:
        bods_perm = BODEGAS_OFICIALES
    elif _cust_bods:
        bods_perm = _cust_bods
    elif "@" in _usr_k:
        bods_perm = ["05", "5V"]
        st.warning("Correo no mapeado en CUSTODIO_BOD; se asigna 05/5V por seguridad.")
    else:
        bods_perm = ["05", "5V"]

    _modo_anclado = _leer_modo_cfg()
    if es_admin:
        _idx_m = MODOS_CONTEO.index(_modo_anclado) if _modo_anclado in MODOS_CONTEO else 0
        tipo_proc = st.radio("Modo (Anclado por Admin):", MODOS_CONTEO, index=_idx_m, key="modo_proc_in")
        if tipo_proc != _modo_anclado:
            _guardar_modo_proc(tipo_proc)
    else:
        tipo_proc = _modo_anclado
        st.caption(f"Modo de conteo anclado: `{tipo_proc}`")
    _prev_usr = st.session_state.get("_usr_prev_bod", "")
    _usr_changed = bool(_usr_k and _usr_k != _prev_usr)
    st.session_state["_usr_prev_bod"] = _usr_k
    _bod_def = "05" if "05" in bods_perm else bods_perm[0]
    if _usr_changed or "bod_act" not in st.session_state or st.session_state["bod_act"] not in bods_perm:
        st.session_state["bod_act"] = _bod_def

    bod_norm = norm_bod(st.radio("Bodega:", bods_perm, key="bod_act", on_change=limpiar_controles_bodega))
    ciudades = ["Quito"] if bod_norm in ["01", "05", "5V"] else (["Guayaquil"] if bod_norm in ["03", "3V"] else (["Cuenca"] if bod_norm == "04" else ["Quito", "Guayaquil", "Cuenca", "Otras"]))
    ciudad_def = ciudades[0].upper()

    _, _p_ini_s, _p_fin_s = _leer_per_cfg()
    _es_admin_per = (usuario.strip().lower() in {"jlogistica.eit@gmail.com", "alexpajaritoruiz@icloud.com"}) or bool(st.session_state.get("es_admin", False))
    if _es_admin_per:
        _d_ini = st.date_input("Desde (Admin):", value=date.fromisoformat(_p_ini_s), key="f_ini_adm")
        _d_fin = st.date_input("Hasta (Admin):", value=date.fromisoformat(_p_fin_s), key="f_fin_adm")
        if _d_ini.isoformat() != _p_ini_s or _d_fin.isoformat() != _p_fin_s:
            _guardar_per_abierto(st.session_state.get("per_abierto", False), _d_ini.isoformat(), _d_fin.isoformat())
        f_ini, f_fin = _d_ini, _d_fin
    else:
        f_ini = date.fromisoformat(_p_ini_s)
        f_fin = date.fromisoformat(_p_fin_s)
    periodo_act = f"{f_ini.strftime('%Y-%m-%d')} al {f_fin.strftime('%Y-%m-%d')}"
    st.caption(f"Periodo oficial: `{periodo_act}`")

    st.markdown("---")
    st.caption("Muestreo Diario ABCXYZ (Lotes)")
    tam_lote = st.number_input("SKUs por lote diario:", min_value=10, max_value=1000, value=int(st.session_state.get("tamano_lote_dia", 100)), step=10, key="tam_lote_in")
    st.session_state["tamano_lote_dia"] = int(tam_lote)
    if st.session_state.pop("_sync_lote_idx_in", False):
        st.session_state["lote_idx_in"] = max(1, min(200, int(st.session_state.get("lote_dia_idx", 1))))
    lote_idx = st.number_input("Lote diario #:", min_value=1, max_value=200, value=int(st.session_state.get("lote_dia_idx", 1)), step=1, key="lote_idx_in")
    st.session_state["lote_dia_idx"] = int(lote_idx)
    if _hl_d:
        st.caption("Login custodios: "+", ".join(f"{k}[{v.get('bodega','-')}]" for k,v in list(_hl_d.items())[-5:]))
    else:
        st.caption("Sin huella login")

st.sidebar.markdown("---")

if "per_abierto" not in st.session_state:
    st.session_state["per_abierto"] = _leer_per_abierto()

if es_admin:
    with st.sidebar.expander("2. Periodo, PIN & Enlace Custodios", expanded=True):
        _novo_per = st.toggle("Habilitar periodo de auditoría (Admin)", value=st.session_state["per_abierto"], key="per_abierto_tgl")
        if _novo_per != st.session_state["per_abierto"]:
            st.session_state["per_abierto"] = _novo_per
            _guardar_per_abierto(_novo_per)

        st.session_state["pin_reverso_act"] = normalizar_pin_4d(st.session_state.get("pin_reverso_act", "7031"))
        p_col1, p_col2 = st.columns([1.6, 1.4])
        pin_edit = p_col1.text_input("PIN Reversos (4 dígitos):", value=st.session_state["pin_reverso_act"], max_chars=4, key="pin_rev_admin_in")
        st.session_state["pin_reverso_act"] = normalizar_pin_4d(pin_edit, defecto=st.session_state["pin_reverso_act"])
        p_col2.write("")
        if p_col2.button("Nuevo PIN", use_container_width=True, key="btn_nuevo_pin_4d"):
            st.session_state["pin_reverso_act"] = generar_pin_aleatorio_4d()
            st.rerun()

    st.sidebar.markdown("---")

incluir_gs_rep = True
origen_label = "Local + GS"
_regs_comb_all_rerun = [] if st.session_state.get("tx_en_proceso") else datos_combinados(incluir_gs=False)
df_base_rep = prep_df(_regs_comb_all_rerun)
if not es_admin and not df_base_rep.empty:
    _bods_set = {norm_bod(b) for b in (bods_perm or []) if norm_bod(b)}
    if not _bods_set and norm_bod(bod_norm):
        _bods_set = {norm_bod(bod_norm)}
    if _bods_set and "Bodega" in df_base_rep.columns:
        df_base_rep = df_base_rep[df_base_rep["Bodega"].isin(_bods_set)]
    if "Estado_Auditoria" in df_base_rep.columns:
        df_base_rep = df_base_rep[df_base_rep["Estado_Auditoria"].astype(str).str.strip().str.upper() != "AUTORIZADO"]
es_modo_comb = tipo_proc == "Auditoria Inventario Final"
muestreo_rep = ("Muestreo" in tipo_proc) or ("Control de inventario" in tipo_proc)
f_per = periodo_act
f_bod = norm_bod(bod_norm) or (next(iter(_bods_set), "") if not es_admin and _bods_set else bod_norm)
f_ciu = ciudad_def
f_cus = "TODOS"
f_sku = "TODOS"
f_prv = "TODOS"


def resetear_filtros_estadistica():
    st.session_state["flt_per"] = "TODOS"
    st.session_state["flt_bod"] = "TODAS"
    st.session_state["flt_ciu"] = "TODAS"
    st.session_state["flt_cus"] = "TODOS"
    st.session_state["flt_sku"] = "TODOS"
    st.session_state["flt_prv"] = "TODOS"


if es_admin:
    with st.sidebar.expander("3. Filtros de Estadística & Reportes", expanded=False):
        incluir_gs_rep = st.checkbox("Incluir registros de Google Sheets", value=True, key="chk_inc_gs")
        origen_label = "Local + Google Sheets" if incluir_gs_rep else "Local"

        def sincronizar_filtros_operacion():
            st.session_state["flt_per"] = periodo_act
            st.session_state["flt_bod"] = bod_norm
            st.session_state["flt_ciu"] = ciudad_def
            st.session_state["flt_cus"] = "TODOS"
            st.session_state["flt_sku"] = "TODOS"
            st.session_state["flt_prv"] = "TODOS"

        f_col1, f_col2 = st.columns(2)
        f_col1.button("Periodo/Bod act.", on_click=sincronizar_filtros_operacion, use_container_width=True, key="btn_flt_act")
        f_col2.button("Ver todo", on_click=resetear_filtros_estadistica, use_container_width=True, key="btn_flt_all")

        df_base_rep = prep_df(_regs_comb_all_rerun) if incluir_gs_rep else prep_df(datos_combinados(incluir_gs=False))

        periodos_disp = ["TODOS"] + sorted(set([periodo_act] + [p for p in df_base_rep["Periodo"].unique() if p]), reverse=True)
        if "flt_per" not in st.session_state or st.session_state["flt_per"] not in periodos_disp:
            st.session_state["flt_per"] = periodo_act if periodo_act in periodos_disp else "TODOS"
        f_per = st.selectbox("Periodo:", periodos_disp, key="flt_per")

        bodegas_disp = ["TODAS"] + sorted(set(BODEGAS_OFICIALES + [b for b in df_base_rep["Bodega"].unique() if b]))
        if "flt_bod" not in st.session_state or st.session_state["flt_bod"] not in bodegas_disp:
            st.session_state["flt_bod"] = bod_norm if bod_norm in bodegas_disp else "TODAS"
        f_bod = st.selectbox("Bodega:", bodegas_disp, key="flt_bod")

        ciudades_disp = ["TODAS"] + sorted(set(["QUITO", "GUAYAQUIL", "CUENCA", ciudad_def] + [c for c in df_base_rep["Ciudad"].unique() if c]))
        if "flt_ciu" not in st.session_state or st.session_state["flt_ciu"] not in ciudades_disp:
            st.session_state["flt_ciu"] = ciudad_def if ciudad_def in ciudades_disp else "TODAS"
        f_ciu = st.selectbox("Ciudad:", ciudades_disp, key="flt_ciu")

        custodios_disp = ["TODOS"] + sorted([c for c in df_base_rep["Correo_Usuario"].unique() if c and str(c).strip().lower() != "alexpajaritoruiz@icloud.com"]) if not df_base_rep.empty else ["TODOS"]
        if "flt_cus" not in st.session_state or st.session_state["flt_cus"] not in custodios_disp:
            st.session_state["flt_cus"] = "TODOS"
        f_cus = st.selectbox("Custodio:", custodios_disp, key="flt_cus")

        skus_disp = ["TODOS"] + sorted([s for s in df_base_rep["COD_SKU"].unique() if s]) if not df_base_rep.empty else ["TODOS"]
        if "flt_sku" not in st.session_state or st.session_state["flt_sku"] not in skus_disp:
            st.session_state["flt_sku"] = "TODOS"
        f_sku = st.selectbox("COD_SKU:", skus_disp, key="flt_sku")

        provs_disp = ["TODOS"] + sorted([p for p in df_base_rep["PROVEEDOR"].unique() if p]) if not df_base_rep.empty else ["TODOS"]
        if "flt_prv" not in st.session_state or st.session_state["flt_prv"] not in provs_disp:
            st.session_state["flt_prv"] = "TODOS"
        f_prv = st.selectbox("Proveedor:", provs_disp, key="flt_prv")

    st.sidebar.markdown("---")

df_rep = df_base_rep.copy()
if not df_rep.empty:
    if f_per != "TODOS":
        df_rep = df_rep[df_rep["Periodo"] == str(f_per).strip()]
    else:
        ts_dt = pd.to_datetime(df_rep["Timestamp"], errors="coerce")
        mask_f = ts_dt.isna() | ((ts_dt.dt.date >= f_ini) & (ts_dt.dt.date <= f_fin))
        df_rep = df_rep[mask_f]
    if f_bod != "TODAS":
        df_rep = df_rep[df_rep["Bodega"] == norm_bod(f_bod)]
    if f_ciu != "TODAS":
        df_rep = df_rep[df_rep["Ciudad"] == norm_mayus_limpio(f_ciu)]
    if f_cus != "TODOS":
        df_rep = df_rep[df_rep["Correo_Usuario"] == str(f_cus).strip().lower()]
    if f_sku != "TODOS":
        df_rep = df_rep[df_rep["COD_SKU"] == norm_mayus_limpio(f_sku)]
    if f_prv != "TODOS":
        df_rep = df_rep[df_rep["PROVEEDOR"] == norm_mayus_limpio(f_prv)]

df_sku_rep = consolidar_df_por_sku(df_rep)

fecha_nac = fecha_arch(nac_path)
fecha_pivot = fecha_arch(pivot_path)

if es_admin:
    with st.sidebar.expander('4. Sincronizar, CSV/Excel '+'&'+' Memoria', expanded=True):
        if st.button('Sincronizar datos fuente', use_container_width=True, key='btn_sync_fuentes'):
            _ag_gs, _tot_gs = sincronizar_gs_a_json(forzar_refresco=True); cargar_pivot.clear(); cargar_nac.clear(); cargar_fuente_gs_externa.clear()
            st.session_state["ultimo_tx_resumen"] = f"<b>Sync GS -> JSON:</b> {_ag_gs} nuevos de {_tot_gs} registros remotos."; st.rerun()
        if st.button('Dejar memoria y JSON en 0', use_container_width=True, key='btn_reset_cero_admin'): resetear_memoria_y_json_cero(); st.rerun()
        if not df_rep.empty:
            try:
                _df_c = preparar_df_contable(df_rep, bloquear_pendientes=True)[0]
                _conting_lote = bool(st.session_state.get('chk_contingencia_lote', False))
                _lote_prev_id = str(st.session_state.get('sel_lote_prev_id', '') or '').strip()
                if 'emitir_lote_contable_versionado' in globals():
                    _recs_exp = _df_c.to_dict(orient='records') if hasattr(_df_c, 'to_dict') else []
                    _out_lote, _lote_id, _sha_lote, _es_reemision = emitir_lote_contable_versionado(_recs_exp, _conting_lote, _lote_prev_id)
                    if _out_lote:
                        import pandas as _pd_exp
                        _df_c = _pd_exp.DataFrame(_out_lote)
                    st.session_state['ultimo_lote_id'] = _lote_id
                    st.session_state['ultimo_lote_sha256'] = _sha_lote
                _xls = excel_bytes(_df_c, nac_rows=[], muestreo=muestreo_rep)
                for _, _r in _df_c.iterrows():
                    if "_df_c" in locals() and _df_c is not None and not _df_c.empty: marcar_huella_reportada(_r.get('ID_Tx'), _r.get('DIFERENCIA'), _r.get('ESTADO'))
                st.download_button(f'Exportar Excel ({len(df_rep)})', data=_xls, file_name=f'reporte_toma_fisica_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx', mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', use_container_width=True, key='btn_dl_side')
            except Exception as _exc_xls: st.warning(f'Exportacion Excel pausada por contingencia: {_exc_xls}')
else: up_nac = None; up_piv = None


def _cargar_archivo_flexible(up_file, es_nac=False):
    if up_file is None:
        return {}, []
    nombre = str(up_file.name or "").lower()
    raw_bytes = up_file.getvalue()
    if nombre.endswith(".csv"):
        for enc in ["utf-8-sig", "utf-8", "latin-1"]:
            try:
                txt = raw_bytes.decode(enc)
                filas_csv = [row for row in csv.reader(io.StringIO(txt)) if any(str(c or "").strip() for c in row)]
                return _parsear_filas_a_maestro_y_nac(filas_csv)
            except Exception:
                continue
        return {}, []
    if es_nac:
        return {}, cargar_nac("", bytes_subidos=raw_bytes)
    return cargar_pivot("", bytes_subidos=raw_bytes), []


dm_gs, nac_gs = cargar_fuente_gs_externa(st.session_state["fuente_gs_url"])
dm_up, nac_up, nac_up_alt = {}, None, []
if "up_nac" in locals() and up_nac is not None:
    _, nac_up = _cargar_archivo_flexible(up_nac, es_nac=True)
if "up_piv" in locals() and up_piv is not None:
    dm_up, nac_up_alt = _cargar_archivo_flexible(up_piv, es_nac=False)
dm_loc = {}
nac_loc = []

_lineas_maestro_gs = cargar_sku_maestro_lineas(st.session_state.get("fuente_gs_url", ""))
st.session_state["_mapa_linea_sku_maestro"] = _lineas_maestro_gs
dict_maestro = dict(dm_loc)
for k_s, v_d in dm_gs.items():
    dict_maestro.setdefault(k_s, {}).update(v_d)
for k_s, v_d in dm_up.items():
    dict_maestro.setdefault(k_s, {}).update(v_d)

nac_rows = nac_up if nac_up else (nac_up_alt if nac_up_alt else (nac_gs if nac_gs else nac_loc))
regs_json = cargar_json()
regs_respaldo_all = _regs_comb_all_rerun
ficha_sku_hist, teo_bod_sku_hist = construir_respaldo_desde_historial(regs_respaldo_all)

for k_s, info_h in ficha_sku_hist.items():
    dict_maestro.setdefault(k_s, {})
    for campo_h, val_h in info_h.items():
        if val_h and not dict_maestro[k_s].get(campo_h):
            dict_maestro[k_s][campo_h] = val_h

logs_json = cargar_logs()
f_script = fecha_arch(RUTA_SCRIPT)
cap_v = st.session_state["cap_v"]

# ==============================================================================
# CABECERA + PESTAÑAS SEGÚN ROL (ADMIN VS CUSTODIO)
# ==============================================================================
st.markdown('<div class="main-title notranslate" translate="no">Toma Física & Muestreo ABCXYZ V9 gPro</div>', unsafe_allow_html=True)
st.caption(
    f"{_telemetria_version_auto(RUTA_SCRIPT)} | GS Sync: `{st.session_state.get('ultima_sync_gs', 'pendiente')}` | "
    f"Respaldo GS/Hist: `{len(regs_respaldo_all)}` tx (`{len(ficha_sku_hist)}` SKUs) | "
    f"Lote Diario: `#{st.session_state['lote_dia_idx']}` (`{st.session_state['tamano_lote_dia']}` SKUs) | "
    f"Periodo: `{'HABILITADO' if st.session_state['per_abierto'] else 'INHABILITADO'}`"
)

if st.session_state["errores_ui"]:
    if es_admin:
        st.warning("Incidencias registradas en esta sesión: " + " || ".join(st.session_state["errores_ui"][-2:]))
    else:
        st.error("Aviso del sistema (no se confirmó escritura/log): " + st.session_state["errores_ui"][-1])

reversos_pend_all = [
    r for r in regs_json
    if num_es(r.get("Q", 0), max_abs=1e12) < 0 and norm_estado_rev(r.get("Estado_Reverso", ""), r.get("Q", 0)) == "PENDIENTE_REVERSO"
]
if es_admin and reversos_pend_all:
    st.warning(
        f"Notificación en bandeja Admin: tienes **{len(reversos_pend_all)}** reverso(s) pendiente(s) de autorización. "
        "Revísalos en la pestaña *Dashboard Estadístico & Avance Visual*."
    )

if es_admin:
    titulos_tabs = [
        "Operación y Captura de Campo",
        "Autorización de Diferencias y Reversos",
        "Dashboard Estadístico & Avance Visual",
        f"Etiquetas A4 (~5,8×2,5 cm) [{len(st.session_state['cola_etiquetas'])}]",
        f"Exportación, Detalle & {PESTANA_LOGS_GS}",
    ]
    if TAB_GERENCIA_APROBADO: titulos_tabs.append("Gerencia (APROBADO TX)")
    tabs_obj = st.tabs(titulos_tabs)
    tab_op, tab_rev_adm, tab_dash, tab_etq, tab_exp = tabs_obj[0], tabs_obj[1], tabs_obj[2], tabs_obj[3], tabs_obj[4]
    tab_ger = tabs_obj[5] if (TAB_GERENCIA_APROBADO and len(tabs_obj)>5) else None
else:
    titulos_tabs = [
        "Operación y Captura de Campo",
        "Revisión de Ingresos y Cuadre",
        f"Etiquetas A4 (~5,8×2,5 cm) [{len(st.session_state['cola_etiquetas'])}]",
    ]
    tabs_obj = st.tabs(titulos_tabs)
    tab_op, tab_rev_cus, tab_etq = tabs_obj[0], tabs_obj[1], tabs_obj[2]
    tab_dash = None
    tab_exp = None
    tab_ger = None

if es_admin and tab_ger is not None:
    with tab_ger:
        render_tab_gerencia_aprobado(regs_json)

if not es_admin and tab_rev_cus is not None:
    with tab_rev_cus:
        st.subheader("Revisión de Conteos Ingresados y Cuadre con Saldo Teórico")
        if "_df_c" in locals() and _df_c is not None and not _df_c.empty:
            _bod_c = f_bod if "f_bod" in locals() else ""
            if "_df_c" in locals() and _df_c is not None and not _df_c.empty:
                _mask_anu = pd.Series(False, index=_df_c.index)
                if "ESTADO" in _df_c.columns:
                    _mask_anu = _mask_anu | _df_c["ESTADO"].astype(str).str.strip().str.upper().str.contains("ANULADO", na=False)
                if "Estado_Auditoria" in _df_c.columns:
                    _mask_anu = _mask_anu | _df_c["Estado_Auditoria"].astype(str).str.strip().str.upper().str.contains("ANULADO", na=False)
                _df_c = _df_c[~_mask_anu].copy()
            _df_av_c = construir_resumen_bodega(_df_c, nac_rows, muestreo=muestreo_rep, bodega_filtro=_bod_c)
            if not _df_av_c.empty:
                _aut_c = _df_c[_df_c["Estado_Auditoria"].astype(str).str.strip().str.upper() == "AUTORIZADO"].groupby("Bodega")["COD_SKU"].nunique().to_dict() if "Estado_Auditoria" in _df_c.columns else {}
                _cols_c = [c for c in ["Bodega", "SKU_Teoricos", "SKU_Contados", "SKU_Pendientes", "Avance_Pct", "QSA_Teorico_Tot", "Cantidad_Q", "Diferencia_Q_Tot", "Sobrantes", "Faltantes", "Cuadrados"] if c in _df_av_c.columns]
                _dv_c = _df_av_c[_cols_c].copy()
                _dv_c["Autorizados"] = _dv_c["Bodega"].map(lambda b: int(_aut_c.get(b, 0)))
                _t_c = int(_dv_c["SKU_Teoricos"].sum()) if "SKU_Teoricos" in _dv_c.columns else 0
                _n_c = int(_dv_c["SKU_Contados"].sum()) if "SKU_Contados" in _dv_c.columns else 0
                _p_c = max(_t_c - _n_c, 0)
                _pct_c = (_n_c / _t_c * 100.0) if _t_c > 0 else 0.0
                _m1, _m2, _m3, _m4 = st.columns(4)
                _m1.metric("SKUs Teóricos (NAC)", fmt_miles_comas(_t_c, 0))
                _m2.metric("SKUs Contados", fmt_miles_comas(_n_c, 0))
                _m3.metric("SKUs Pendientes", fmt_miles_comas(_p_c, 0))
                _m4.metric("Avance Físico", f"{fmt_miles_comas(_pct_c, 1)}%")
                render_tabla_segura(_dv_c, list(_dv_c.columns), max_filas=20)
        _df_c = df_rep.copy() if not df_rep.empty else pd.DataFrame()
        if "_df_c" in locals() and _df_c is not None and not _df_c.empty:
            if "Bodega" in _df_c.columns:
                _df_c = _df_c[_df_c["Bodega"].apply(norm_bod) == bod_norm]
            _cols_show = [c for c in ["Periodo", "ID_Tx", "ID_TxATI", "Bodega", "Ubicacion", "COD_SKU", "DESCRIPCIÓN", "Q", "QSA_Teorico", "DIFERENCIA", "ESTADO", "Correo_Usuario"] if c in _df_c.columns]
            st.dataframe(_df_c[_cols_show] if _cols_show else _df_c, use_container_width=True, hide_index=True)
        else:
            st.info("No hay registros cargados para revisar en esta bodega.")

with tab_op:
    st.markdown('<div class="card-box notranslate" translate="no">', unsafe_allow_html=True)
    if not st.session_state["per_abierto"]:
        if es_admin:
            st.warning("Periodo INHABILITADO: habilítalo desde la carpeta 2 del panel izquierdo cuando corresponda.")
        else:
            st.warning("Periodo INHABILITADO por administración: espera a que habiliten la toma física para registrar.")
    if not nac_rows and not dict_maestro:
        st.info("Sin maestros cargados desde GS ni historial previo para este SKU; se completará con los datos disponibles.")

    c1, c2, c3 = st.columns(3)
    ciudad = c1.selectbox("Ciudad:", ciudades, key="ciu_in")
    c2.markdown(f"**Bodega:** `{bod_norm}`")


    idx_b = resolver_col_bodega(nac_rows, bod_norm)
    muestreo = "Muestreo" in tipo_proc
    _ym = periodo_act[:7] if len(periodo_act) >= 7 else periodo_act
    _b_cmp = bod_norm.lstrip("0")
    ya_aud = {
        norm_mayus_limpio(r.get("COD_SKU", ""))
        for r in regs_respaldo_all
        if (not str(r.get("Periodo", "")).strip() or str(r.get("Periodo", "")).strip() == periodo_act or (_ym and _ym in str(r.get("Periodo", "")).strip()) or True) and norm_bod(r.get("Bodega", "")).lstrip("0") == _b_cmp and (es_computable_en_consolidado(r) or str(r.get("ESTADO", "")).strip().upper() in {"CUADRADO (OK)", "CUADRADO OK", "CUADRADO", "OK", "CONCILIADO", "CONTADO", "AUTORIZADO", "EN_REVISION", "SOBRANTE", "FALTANTE"} or norm_est(r.get("ESTADO", "")) in {"CUADRADO (OK)", "CUADRADO OK", "CUADRADO", "OK", "CONCILIADO", "CONTADO", "AUTORIZADO", "EN_REVISION", "SOBRANTE", "FALTANTE"})
    }

    skus_base, desc_map = obtener_skus_teoricos_bodega(nac_rows, dict_maestro, bod_norm, muestreo=muestreo, regs_respaldo=regs_respaldo_all)
    mapa_abcxyz = calcular_clasificacion_abcxyz(skus_base, nac_rows, dict_maestro, bod_norm, muestreo=muestreo)

    # Ordenar SKUs por prioridad ABCXYZ y aplicar filtro de segmento + lote diario
    _ord_abc = {"AX":0,"AY":1,"AZ":2,"BX":3,"BY":4,"BZ":5,"CX":6,"CY":7,"CZ":8}
    skus_ordenados_abcxyz = sorted(
        skus_base,
        key=lambda s: (
            _ord_abc.get(mapa_abcxyz.get(s, {}).get("ABCXYZ", "CZ"), 9),
            -float(mapa_abcxyz.get(s, {}).get("Score", 0.0)),
            s,
        ),
    )

    f_abc_col, f_lote_col, f_btn_col = st.columns([1.6, 1.8, 1.4])
    segs_disp = ["TODOS", "AX", "AY", "AZ", "BX", "BY", "BZ", "CX", "CY", "CZ", "SOLO_A", "SOLO_B", "SOLO_C", "SOLO_X", "SOLO_Y", "SOLO_Z"]
    sel_seg_abc = f_abc_col.selectbox("Segmento ABCXYZ:", segs_disp, key=f"seg_abc_{bod_norm}_{cap_v}")

    if sel_seg_abc == "TODOS":
        skus_seg = skus_ordenados_abcxyz
    elif sel_seg_abc.startswith("SOLO_"):
        let_f = sel_seg_abc.replace("SOLO_", "")
        skus_seg = [s for s in skus_ordenados_abcxyz if let_f in mapa_abcxyz.get(s, {}).get("ABCXYZ", "")]
    else:
        skus_seg = [s for s in skus_ordenados_abcxyz if mapa_abcxyz.get(s, {}).get("ABCXYZ", "") == sel_seg_abc]

    _em = {}
    for _r in (regs_respaldo_all or []):
        if norm_bod(_r.get("Bodega", "")).lstrip("0") == _b_cmp and (es_computable_en_consolidado(_r) or str(_r.get("ESTADO", "")).strip().upper() in {"CUADRADO (OK)", "CUADRADO OK", "CUADRADO", "OK", "CONCILIADO", "CONTADO", "AUTORIZADO", "EN_REVISION", "SOBRANTE", "FALTANTE"} or str(_r.get("Estado_Auditoria", "")).strip().upper() in {"CONCILIADO", "OK", "CUADRADO", "CUADRADO (OK)"}):
            _k = norm_mayus_limpio(_r.get("COD_SKU", ""))
            if _k: _em[_k] = norm_est(_r.get("ESTADO", "")) or ("CUADRADO (OK)" if str(_r.get("Estado_Auditoria", "")).strip().upper() in {"CONCILIADO", "OK", "CUADRADO", "CUADRADO (OK)"} else "")
    _ya_aud_set = {norm_mayus_limpio(y) for y in ya_aud}; _conc_bod = {norm_mayus_limpio(k) for k, v in _em.items() if str(v).strip().upper() in {"CONCILIADO", "CUADRADO (OK)", "CUADRADO OK", "OK"}} if "_em" in locals() else set(); skus_pend_seg = [x for x in skus_seg if (not _sku_es_auditado(x, ya_aud)) and (norm_mayus_limpio(x) not in _conc_bod)]
    skus_lote_pool = skus_pend_seg if muestreo else skus_seg
    tam_lote_act = max(10, int(st.session_state.get("tamano_lote_dia", 100)))
    total_lotes_seg = max(1, math.ceil(len(skus_lote_pool) / tam_lote_act)) if skus_lote_pool else 1
    lote_act = max(1, min(int(st.session_state.get("lote_dia_idx", 1)), total_lotes_seg))

    l_col_a, l_col_b = f_lote_col.columns([1, 1])
    _k_lote = f"lote_op_{bod_norm}_{cap_v}"
    st.session_state[_k_lote] = max(1, min(int(st.session_state.get(_k_lote, lote_act)), total_lotes_seg))
    if "lote_dia_idx" in st.session_state:
        st.session_state[_k_lote] = lote_act
    lote_sel = l_col_a.number_input("Lote #:", min_value=1, max_value=total_lotes_seg, step=1, key=_k_lote)
    st.session_state["lote_dia_idx"] = int(lote_sel)
    ver_todo_lote = l_col_b.checkbox("Ver todos", value=False, key=f"ver_all_lote_{bod_norm}_{cap_v}")

    if ver_todo_lote:
        skus_unicos = skus_seg
        rango_txt = f"Todos ({len(skus_seg)})"
    else:
        ini_idx = (int(lote_sel) - 1) * tam_lote_act
        fin_idx = ini_idx + tam_lote_act
        skus_unicos = skus_lote_pool[ini_idx:fin_idx]
        rango_txt = f"Lote #{int(lote_sel)}/{total_lotes_seg} ({min(ini_idx + 1, len(skus_lote_pool)) if skus_lote_pool else 0}-{min(fin_idx, len(skus_lote_pool))} de {len(skus_lote_pool)})"

    _b1, _b2 = f_btn_col.columns(2)
    if _b1.button("Siguiente ->", use_container_width=True, key=f"btn_sig_lote_{bod_norm}_{cap_v}"):
        _nxt_l = (int(lote_sel) % total_lotes_seg) + 1
        st.session_state["lote_dia_idx"] = _nxt_l
        st.session_state["_sync_lote_idx_in"] = True
        st.session_state["sku_pend_scan"] = ""
        st.session_state["scan_confirmado_cant"] = False
        st.rerun()
    if _b2.button("Nuevo lote", use_container_width=True, key=f"btn_nuevo_lote_{bod_norm}_{cap_v}"):
        _nuevo_l = 1 if int(lote_sel) >= total_lotes_seg else int(lote_sel) + 1
        st.session_state["lote_dia_idx"] = _nuevo_l
        st.session_state["_sync_lote_idx_in"] = True
        st.session_state["cap_v"] = int(st.session_state.get("cap_v", 0)) + 1
        st.session_state["sku_pend_scan"] = ""
        st.session_state["scan_confirmado_cant"] = False
        st.rerun()

    tot_teo_bod = len(skus_unicos)
    ya_aud_n = {norm_mayus_limpio(x) for x in ya_aud if norm_mayus_limpio(x)}
    aud_bod_cnt = len([s for s in skus_unicos if _sku_es_auditado(s, ya_aud)])
    pend_bod_cnt = max(tot_teo_bod - aud_bod_cnt, 0)
    st.caption(
        f"Guía SKU Bodega `{bod_norm}` ({rango_txt}) -> SKUs Lote: **{tot_teo_bod}** | "
        f"Auditados: **{aud_bod_cnt}** | Pendientes: **{pend_bod_cnt}** | Universo Bodega: **{len(skus_base)}**"
    )

    _em={}
    for _r in (regs_respaldo_all or []):
     if norm_bod(_r.get("Bodega","")).lstrip("0")==_b_cmp and (es_computable_en_consolidado(_r) or str(_r.get("ESTADO","")).strip().upper() in {"CUADRADO (OK)","CUADRADO OK","CUADRADO","OK","CONCILIADO","CONTADO","AUTORIZADO","EN_REVISION","SOBRANTE","FALTANTE"} or str(_r.get("Estado_Auditoria","")).strip().upper() in {"CONCILIADO","OK","CUADRADO","CUADRADO (OK)"}):
      _k=norm_mayus_limpio(_r.get("COD_SKU",""));
      if _k: _em[_k]=norm_est(_r.get("ESTADO","")) or ("CUADRADO (OK)" if str(_r.get("Estado_Auditoria","")).strip().upper() in {"CONCILIADO","OK","CUADRADO","CUADRADO (OK)"} else "")
    def _ec(v):
     n=norm_mayus_limpio(v);sp=n.split("-",1)[1].strip() if "-" in n else n;return _em.get(n) or _em.get(sp) or ""
    skus_unicos=sorted(skus_unicos,key=lambda v:0 if not _sku_es_auditado(v,ya_aud) else (2 if _ec(v)=="CUADRADO (OK)" else 1))
    def _tc(v):
     if not _sku_es_auditado(v,ya_aud):return "[PENDIENTE]"
     e=_ec(v);return "[AUD-OK CUADRADO]" if e=="CUADRADO (OK)" else f"[AUD-DIF {e or 'DIF'}]"
    opts=['-- SELECCIONE O ESCANEE SKU --']+[f"{s} [{mapa_abcxyz.get(s,{}).get('ABCXYZ','CZ')} ] | {_tc(s)} {desc_map.get(s,'')}" for s in skus_unicos]

    st.caption("TEÓRICOS / LOTE DE TRABAJO")
    sel_combo = st.selectbox("Catálogo Teórico (Priorizado ABCXYZ):", opts, key=f"cb_{bod_norm}_{cap_v}")
    _rh=[]
    for _it in opts[1:]:
        _c,_fw=("#94A3B8","400")
        if "SOBRANTE" in _it: _c,_fw=("#22C55E","800")
        elif "FALTANTE" in _it: _c,_fw=("#EF4444","800")
        elif "CUADRADO" in _it: _c,_fw=("#F8FAFC","800")
        elif "[AUD-" in _it: _fw="800"
        _rh.append("<div style='color:"+_c+";font-weight:"+_fw+";font-size:12px;line-height:1.45;padding:1px 4px;'>"+_it+"</div>")
    st.markdown("<div style='max-height:170px;overflow-y:auto;background:#0F172A;border:1px solid #334155;border-radius:6px;padding:6px 8px;margin:4px 0;'>"+" ".join(_rh)+"</div>", unsafe_allow_html=True)
    st.markdown("<div style='font-size:12px;margin:4px 0 8px 0;'><span style='color:#6C757D;'>[PENDIENTE]</span> &nbsp;|&nbsp; <strong style='color:#1E7E34;'>[AUD-DIF SOBRANTE]</strong> &nbsp;|&nbsp; <strong style='color:#800020;'>[AUD-DIF FALTANTE]</strong> &nbsp;|&nbsp; <strong style='color:#F8FAFC;'>[AUD-OK CUADRADO]</strong></div>", unsafe_allow_html=True)
    pre_sku = norm_mayus_limpio(sel_combo.split(" [")[0].split(" | ")[0]) if sel_combo != "-- SELECCIONE O ESCANEE SKU --" else ""
    _cb_prev_k = f"_last_cb_{bod_norm}_{cap_v}"
    _sku_inp_k = f"sku_{bod_norm}_{cap_v}"
    if st.session_state.get(_cb_prev_k) != sel_combo:
        st.session_state[_cb_prev_k] = sel_combo
        if pre_sku:
            st.session_state[_sku_inp_k] = pre_sku

    with st.expander("Tabla de Lote Auditado", expanded=False):
        df_lote_tbl = construir_dataframe_abcxyz(skus_unicos, desc_map, mapa_abcxyz, ya_aud)
        if "Estado_Conteo" in df_lote_tbl.columns: df_lote_tbl = df_lote_tbl[df_lote_tbl["Estado_Conteo"].astype(str).str.upper() != "CUADRADO (OK)"]
        render_tabla_segura(
            df_lote_tbl,
            ["Orden", "COD_SKU", "ABCXYZ", "Estado_Conteo", "Saldo_Bod", "Proveedor", "DESCRIPCIÓN"],
            max_filas=100,
        )

    components.html(
        """
        <script>
        (function() {
          function aplicarNegrillaAuditado() {
            try {
              const doc = window.parent.document;
              const items = doc.querySelectorAll("[role="listbox"] [role="option"], [data-baseweb="menu"] li, [data-baseweb="popover"] li, li[role="option"], [role="option"]");
              items.forEach(el => {
                const txt = (el.innerText || el.textContent || "");
                let col = "", fw = "";
                if (txt.includes("[PENDIENTE]")) { col = "#6C757D"; fw = "400"; }
                else if (txt.includes("SOBRANTE")) { col = "#15803D"; fw = "800"; }
                else if (txt.includes("FALTANTE")) { col = "#B91C1C"; fw = "800"; }
                else if (txt.includes("CUADRADO")) { col = "#F8FAFC"; fw = "800"; }
                if (col) {
                  el.style.setProperty("color", col, "important");
                  el.style.setProperty("font-weight", fw, "important");
                  el.style.setProperty("opacity", "1", "important");
                  el.querySelectorAll("*").forEach(ch => {
                    ch.style.setProperty("color", col, "important");
                    ch.style.setProperty("font-weight", fw, "important");
                    ch.style.setProperty("opacity", "1", "important");
                  });
                }
              });
            } catch (e) {}
          }
          function programarRepintado() {
            try {
            const pDoc = window.parent.document;
            ["pointerdown","mousedown","click","keyup"].forEach(ev => pDoc.addEventListener(ev, programarRepintado, true));
          } catch (e) {}
          aplicarNegrillaAuditado();          const obs = new MutationObserver(aplicarNegrillaAuditado);
          try { obs.observe(window.parent.document.body, { childList: true, subtree: true }); } catch (e) {}
        })();
        </script>
        """,
        height=0,
    )

    sku_detectado_foto = ""
    with st.expander("Cámara: Lector de Código de Barras & Foto Evidencia", expanded=False):
        t_scan, t_foto = st.tabs(["1. Lector Código de Barras", "2. Foto Evidencia"])
        with t_scan:
            render_lector_codigos_barras(f"{bod_norm}_{cap_v}")
        with t_foto:
            foto_cap = st.camera_input("Tomar fotografía de la etiqueta / código de barras:", key=f"cam_{bod_norm}_{cap_v}")
            foto_up = st.file_uploader("O seleccionar imagen de etiqueta desde galería:", type=["png", "jpg", "jpeg", "webp"], key=f"fup_etq_{bod_norm}_{cap_v}")
            img_fuente = foto_cap.getvalue() if foto_cap is not None else (foto_up.getvalue() if foto_up is not None else None)
            if img_fuente:
                sku_detectado_foto = decodificar_sku_desde_imagen_bytes(img_fuente)
                if sku_detectado_foto:
                    if st.session_state.get("sku_pend_scan") != sku_detectado_foto:
                        st.session_state["sku_pend_scan"] = sku_detectado_foto
                        st.session_state["scan_confirmado_cant"] = False
                    st.success(f"Código leído en foto: `{sku_detectado_foto}` — ingresa la cantidad antes de REGISTRAR.")
                else:
                    st.caption("Foto guardada. Si el código no se leyó automáticamente, escríbelo o pégalo en `COD_SKU`.")

    if st.session_state.get("sku_pend_scan") and not pre_sku:
        pre_sku = st.session_state["sku_pend_scan"]

    st.caption("PANTALLA DE TRABAJO - CAPTURA")
    c4, c5, c6 = st.columns([2.5, 1.5, 1])
    if f"sku_{bod_norm}_{cap_v}" not in st.session_state:
        st.session_state[f"sku_{bod_norm}_{cap_v}"] = pre_sku
    sku_raw = c4.text_input("COD_SKU (MAYÚsCULAS):", key=f"sku_{bod_norm}_{cap_v}")
    cod_sku = norm_mayus_limpio(sku_raw)

    if cod_sku and st.session_state.get("sku_pend_scan") == cod_sku and not st.session_state.get("scan_confirmado_cant"):
        st.markdown(
            f'<div class="scan-alert notranslate" translate="no">Código capturado: {html.escape(cod_sku)} — Ahora digita o ajusta la <u>Cantidad (Q)</u> antes de pulsar REGISTRAR.</div>',
            unsafe_allow_html=True,
        )

    if sku_detectado_foto:
        _inyectar_sku_y_enfocar_cantidad(sku_detectado_foto)

    q_key = f"q_{bod_norm}_{cap_v}"
    es_pend_scan_act = bool(cod_sku and st.session_state.get("sku_pend_scan") == cod_sku and not st.session_state.get("scan_confirmado_cant"))
    valor_inicial_q = 0 if es_pend_scan_act else int(st.session_state.get("ultima_q_valida", 1) or 1)
    if valor_inicial_q == 0 and not es_pend_scan_act:
        valor_inicial_q = 1

    cant = c5.number_input("Cantidad (Q):", step=1, value=valor_inicial_q, key=q_key)
    ubic_raw = st.text_input("Ubicación/Percha:", placeholder="EJ: N2611", key=f"ubic_in_{cap_v}")
    ubic = norm_mayus_limpio(ubic_raw)
    if float(cant) != 0.0:
        st.session_state["ultima_q_valida"] = cant
        if cod_sku and st.session_state.get("sku_pend_scan") == cod_sku:
            st.session_state["scan_confirmado_cant"] = True

    q_efectiva = float(cant) if float(cant) != 0.0 else (0.0 if es_pend_scan_act else float(st.session_state.get("ultima_q_valida", 0) or 0))
    cant_modificada = (q_efectiva != float(valor_inicial_q))

    motivo = ""
    pin_ingresado = ""
    pin_valido_cust = False
    pin_autorizacion_act = normalizar_pin_4d(st.session_state.get("pin_reverso_act", "7031"))

    if q_efectiva < 0:
        r_m1, r_m2 = st.columns([2.2, 1.3])
        motivo = norm_mayus_limpio(r_m1.text_input("Motivo Reverso (Col K obligatorio si Q < 0):", key=f"mot_{bod_norm}_{cap_v}"))
        if not es_admin:
            pin_ingresado = r_m2.text_input("PIN Autorización (4 dígitos):", max_chars=4, key=f"pin_{bod_norm}_{cap_v}").strip()
            pin_valido_cust = bool(pin_ingresado) and pin_ingresado.isdigit() and len(pin_ingresado) == 4 and (normalizar_pin_4d(pin_ingresado, defecto="") == pin_autorizacion_act)
            if pin_ingresado and not pin_valido_cust:
                st.warning("PIN de autorización incorrecto: el reverso quedará **PENDIENTE_APROBACION** para revisión del admin.")
            elif pin_valido_cust:
                st.success("PIN de autorización válido: reverso aprobado y aplicado al consolidado.")
            else:
                st.info("Sin PIN ingresado: el reverso queda **PENDIENTE_APROBACION** en la bandeja del administrador.")
        else:
            st.caption(f"PIN de autorización activo para reversos: **`{pin_autorizacion_act}`**")

    c6.write("")
    c6.write("")
    ok_rev = (q_efectiva >= 0) or bool(motivo)
    ubic_valida = bool(ubic) and ubic not in ["UBICACIÓN", "UBICACION", "ESPECIFIQUE"]
    es_scan_sin_cant = bool(cod_sku and st.session_state.get("sku_pend_scan") == cod_sku and q_efectiva == 0)
    puede = st.session_state["per_abierto"] and ubic_valida and bool(cod_sku) and (q_efectiva != 0) and ok_rev and not es_scan_sin_cant
    btn_reg = c6.button("REGISTRAR", use_container_width=True, disabled=not puede, key="btn_reg_tx")

    e_col1, e_col2, e_col3 = st.columns([2.2, 1.0, 1.8])
    marcar_etq = e_col1.checkbox("Marcar este SKU para etiqueta (~5,8×2,5 cm)", value=False, key=f"chk_etq_{bod_norm}_{cap_v}")
    copias_etq = e_col2.number_input("Copias:", min_value=1, max_value=30, value=1, step=1, key=f"cop_etq_{bod_norm}_{cap_v}")
    if e_col3.button("Añadir SKU a cola etiqueta", use_container_width=True, disabled=not bool(cod_sku), key="btn_add_etq_rapido"):
        d_etq = dict_maestro.get(cod_sku, {}).get("DESCRIPCIÓN") or dict_maestro.get(cod_sku, {}).get("DESCRIPCION") or desc_map.get(cod_sku, "")
        agregar_etiqueta_cola(cod_sku, d_etq, bod_norm, ubic, usuario_lbl=usuario, copias=copias_etq)
        st.session_state["ultimo_tx_resumen"] = (
            f"<b>Cola de etiquetas actualizada:</b> {html.escape(cod_sku)} ({int(copias_etq)} copia(s)) agregado para impresión A4."
        )
        st.rerun()

    faltan = []
    if not st.session_state["per_abierto"]:
        faltan.append("Periodo habilitado")
    if not ubic_valida:
        faltan.append("Ubicación")
    if not cod_sku:
        faltan.append("COD_SKU")
    if q_efectiva == 0:
        faltan.append("Anotar Cantidad (Q) distinta de 0")
    if not ok_rev:
        faltan.append("Motivo Reverso")
    if faltan:
        st.caption("Falta para habilitar REGISTRAR: " + ", ".join(faltan) + ".")
    st.markdown("</div>", unsafe_allow_html=True)

    st_teo, st_nac, c_unit_vista = 0.0, 0.0, 0.0
    if cod_sku:
        art = dict_maestro.get(cod_sku, {})

        def flex_exacto(*ks):
            for k in ks:
                for ak, v in art.items():
                    if ak.strip().upper() == k.upper() and v:
                        return str(v).strip()
            for k in ks:
                for ak, v in art.items():
                    if k.upper() in ak.upper() and v:
                        return str(v).strip()
            return ""

        encontrado_nac = False
        if len(nac_rows) > 1:
            for row in nac_rows[1:]:
                if row and row[0] and norm_mayus_limpio(row[0]) == cod_sku:
                    encontrado_nac = True
                    raw_nac = num_es(row[IDX_TOTAL_NAC], max_abs=1e12) if IDX_TOTAL_NAC < len(row) else 0.0
                    raw_bod = num_es(row[idx_b], max_abs=1e12) if idx_b < len(row) else 0.0
                    st_teo = raw_bod
                    suma_bods_row = sum(
                        num_es(row[c_i], max_abs=1e12)
                        for c_i in MAPEO_BOD_COL.values()
                        if c_i < len(row)
                    )
                    cant_art_row = num_es(art.get("CANTIDAD", 0), max_abs=1e12)
                    st_nac = max(raw_nac, suma_bods_row, cant_art_row, st_teo)
                    c_unit_vista = obtener_costo_nac_col_w(row)
                    break
        if (not encontrado_nac or st_teo == 0.0) and (bod_norm, cod_sku) in teo_bod_sku_hist:
            st_teo = max(st_teo, float(teo_bod_sku_hist[(bod_norm, cod_sku)]))
        if st_nac == 0.0:
            st_nac = max(
                st_teo,
                num_es(art.get("CANTIDAD", 0), max_abs=1e12),
                num_es(art.get("TOTAL DISPONIBLE PARA LA VENTA", 0), max_abs=1e12),
            )
        if c_unit_vista <= 0:
            c_unit_vista = limpiar_costo_unit(art.get("COSTO UNITARIO", 0))
        if c_unit_vista <= 0:
            c_unit_vista = next(
                (limpiar_costo_unit(v) for k, v in art.items() if any(t in k.upper() for t in ["COSTO", "PRECIO", "VAL_UNIT", "V_UNIT", "P_UNIT"]) and limpiar_costo_unit(v) > 0),
                0.0,
            )

        dt_abc_sku = mapa_abcxyz.get(cod_sku, {})
        seg_sku_lbl = dt_abc_sku.get("ABCXYZ") or ("AX" if c_unit_vista * st_teo > 500 else "CZ")
        prov_cod = norm_mayus_limpio(flex_exacto("PROVEEDOR", "COD_PROV", "PROV"))
        prev_comp = sum(
            num_es(r.get("Q", 0), max_abs=1e12)
            for r in regs_respaldo_all
            if str(r.get("Periodo", "")).strip() == periodo_act
            and norm_bod(r.get("Bodega", "")) == bod_norm
            and norm_mayus_limpio(r.get("COD_SKU", "")) == cod_sku
            and es_computable_en_consolidado(r)
        )
        dif_actual_sin_q = round(float(prev_comp) - float(st_teo), 4)
        linea_1 = (
            f"<b>COD_SKU:</b> {html.escape(cod_sku)} &nbsp;<span class='abcxyz-badge'>{html.escape(seg_sku_lbl)}</span>&nbsp; "
            f"<b>Desc:</b> {html.escape(flex_exacto('DESCRIPCIÓN', 'DESCRIPCION', 'DESC'))} &nbsp;|&nbsp; "
            f"<b>Und:</b> {html.escape(flex_exacto('UNIDAD', 'UND'))} &nbsp;|&nbsp; "
            f"<b>Cód. Proveedor:</b> <code>{html.escape(prov_cod)}</code> &nbsp;|&nbsp; "
            f"<b>Costo Unit:</b> {fmt_moneda_ec(c_unit_vista, 4)}"
        )
        if cant_modificada:
            aplica_rev_ya = (q_efectiva >= 0) or es_admin or pin_valido_cust
            aporte_proy = float(q_efectiva) if aplica_rev_ya else 0.0
            q_acum_calc = round(float(prev_comp) + aporte_proy, 4)
            dif_proy = round(q_acum_calc - float(st_teo), 4)
            nota_proy = " (Reverso pendiente de aprobación)" if (q_efectiva < 0 and not aplica_rev_ya) else ""
            linea_2 = (
                f"<b>Acum. Anterior:</b> {fmt_miles_comas(prev_comp, 2)} &nbsp;|&nbsp; "
                f"<b>Dif. Actual:</b> {fmt_miles_comas(dif_actual_sin_q, 2)} &nbsp;|&nbsp; "
                f"<b>Proyectado Q:</b> {fmt_miles_comas(q_acum_calc, 2)} &nbsp;|&nbsp; "
                f"<b>Dif. Proy:</b> {fmt_miles_comas(dif_proy, 2)}{html.escape(nota_proy)}"
            )
        else:
            linea_2 = (
                f"<b>Acum. Anterior:</b> {fmt_miles_comas(prev_comp, 2)} &nbsp;|&nbsp; "
                f"<b>Dif. Actual:</b> {fmt_miles_comas(dif_actual_sin_q, 2)} &nbsp;|&nbsp; "
                f"<span style='color:#475569;'><i>Proyección oculta hasta ajustar Cantidad (Q)</i></span>"
            )
        st.markdown(
            f'<div class="notranslate" translate="no" style="background:#0c4a6e;color:#ffffff;border:1.5px solid #38bdf8;border-radius:8px;padding:10px 14px;margin-bottom:10px;font-size:14px;line-height:1.5;">'
            f'{linea_1}<br>{linea_2}'
            f'</div>',
            unsafe_allow_html=True,
        )
        val_teo_fmt = fmt_miles_comas(st_teo, 0 if float(st_teo).is_integer() else 2)
        val_nac_fmt = fmt_miles_comas(st_nac, 0 if float(st_nac).is_integer() else 2)
        estilo_celeste = (
            "background:#0c4a6e;color:#ffffff;border:1.5px solid #38bdf8;"
            "border-radius:8px;padding:10px 14px;display:flex;align-items:baseline;gap:8px;"
        )
        m1, m2 = st.columns(2)
        m1.markdown(
            f'<div class="notranslate" translate="no" style="{estilo_celeste}">'
            f'<span style="font-size:14px;font-weight:700;color:#FFFFFF;">QSA_Teorico ({html.escape(bod_norm)}):</span>'
            f'<span style="font-size:22px;font-weight:900;color:#ffffff !important;-webkit-text-fill-color:#ffffff !important;">{html.escape(val_teo_fmt)}</span>'
            f'</div>',
            unsafe_allow_html=True,
        )
        m2.markdown(
            f'<div class="notranslate" translate="no" style="{estilo_celeste}">'
            f'<span style="font-size:14px;font-weight:700;color:#FFFFFF;">Nacional:</span>'
            f'<span style="font-size:22px;font-weight:900;color:#ffffff !important;-webkit-text-fill-color:#ffffff !important;">{html.escape(val_nac_fmt)}</span>'
            f'</div>',
            unsafe_allow_html=True,
        )

    if btn_reg:
        q_reg = float(cant)
        if q_reg == 0.0 and not es_pend_scan_act:
            q_reg = float(st.session_state.get("ultima_q_valida", 0) or 0)
        if q_reg == 0.0:
            st.warning("La Cantidad (Q) debe ser distinta de 0 antes de registrar.")
            st.stop()

        firma_actual = f"{periodo_act}|{bod_norm}|{cod_sku}|{ubic}|{q_reg}"
        ahora_epoch = time.time()
        if (
            st.session_state.get("ultimo_disparo_firma") == firma_actual
            and (ahora_epoch - float(st.session_state.get("ultimo_disparo_ts", 0.0))) < 3.0
        ):
            st.warning("Disparo repetido bloqueado automáticamente (menos de 3 segundos con la misma Ubicación/Percha, SKU y cantidad).")
        else:
            st.session_state["ultimo_disparo_firma"] = firma_actual
            st.session_state["ultimo_disparo_ts"] = ahora_epoch

            art = dict_maestro.get(cod_sku, {})

            def flex_r(*ks):
                for k in ks:
                    for ak, v in art.items():
                        if ak.strip().upper() == k.upper() and v:
                            return str(v).strip()
                for k in ks:
                    for ak, v in art.items():
                        if k.upper() in ak.upper() and v:
                            return str(v).strip()
                return ""

            st_teo_r, c_unit_r = 0.0, 0.0
            encontrado_nac_r = False
            if len(nac_rows) > 1:
                for row in nac_rows[1:]:
                    if row and row[0] and norm_mayus_limpio(row[0]) == cod_sku:
                        encontrado_nac_r = True
                        st_teo_r = num_es(row[idx_b], max_abs=1e12) if (idx_b < len(row) and sku_habilitado_movimiento(row, muestreo=muestreo)) else 0.0
                        c_unit_r = obtener_costo_nac_col_w(row)
                        break
            if (not encontrado_nac_r or st_teo_r == 0.0) and (bod_norm, cod_sku) in teo_bod_sku_hist:
                _hist_v = float(teo_bod_sku_hist[(bod_norm, cod_sku)])
                if _hist_v != 0.0 or not encontrado_nac_r:
                    st_teo_r = _hist_v
            if st_teo_r == 0.0:
                _art_teo = num_es(art.get("QSA_Teorico", art.get("Q(SA) TEÓRICO", art.get("Q(SA) TEORICO", 0))), max_abs=1e12)
                if _art_teo != 0.0:
                    st_teo_r = _art_teo
            if c_unit_r <= 0:
                c_unit_r = limpiar_costo_unit(art.get("COSTO UNITARIO", 0))
            if c_unit_r <= 0:
                c_unit_r = next(
                    (limpiar_costo_unit(v) for k, v in art.items() if any(t in k.upper() for t in ["COSTO", "PRECIO", "VAL_UNIT", "V_UNIT", "P_UNIT"]) and limpiar_costo_unit(v) > 0),
                    0.0,
                )

            prev_comp = sum(
                num_es(r.get("Q", 0), max_abs=1e12)
                for r in regs_respaldo_all
                if str(r.get("Periodo", "")).strip() == periodo_act
                and norm_bod(r.get("Bodega", "")) == bod_norm
                and norm_mayus_limpio(r.get("COD_SKU", "")) == cod_sku
                and es_computable_en_consolidado(r)
            )
            now = ahora_ec()
            _seq_tx = int(st.session_state.get("_seq_tx_cnt", 0)) + 1
            st.session_state["_seq_tx_cnt"] = _seq_tx
            tx_id_nuevo = f"TX-{now.strftime('%Y%m%d%H%M%S')}-{now.microsecond // 1000:03d}-{_seq_tx % 100:02d}"
            _firma_envio = f"{periodo_act}|{bod_norm}|{cod_sku}|{q_reg}|{motivo.strip()}"
            _prev_firma = st.session_state.get("_ultima_firma_tx")
            _prev_ts = float(st.session_state.get("_ultimo_ts_tx", 0.0))
            if _prev_firma == _firma_envio and (now.timestamp() - _prev_ts) < 2.0:
                st.warning("Envío duplicado bloqueado (menos de 2 segundos para el mismo SKU y cantidad).")
                st.stop()
            st.session_state["_ultima_firma_tx"] = _firma_envio
            st.session_state["_ultimo_ts_tx"] = now.timestamp()
            motivo_final = motivo
            if q_reg < 0:
                if es_admin:
                    est_rev_ini = "APROBADO"
                elif pin_valido_cust:
                    est_rev_ini = "APROBADO"
                    motivo_final = f"{motivo} [PIN_{pin_autorizacion_act}_AUTORIZADO]".strip()
                else:
                    est_rev_ini = "PENDIENTE_APROBACION"
            else:
                est_rev_ini = "NO_APLICA"

            _k_dup = f"{periodo_act}|{bod_norm}|{norm_mayus_limpio(ubic)}|{cod_sku}|{round(float(q_reg), 4)}"
            _d_prev = [r for r in regs_respaldo_all if str(r.get("Periodo", "")).strip() == periodo_act and norm_bod(r.get("Bodega", "")) == bod_norm and norm_mayus_limpio(r.get("Ubicacion", r.get("Ubicación", ""))) == norm_mayus_limpio(ubic) and norm_mayus_limpio(r.get("COD_SKU", "")) == cod_sku and round(num_es(r.get("Q", 0), max_abs=1e12), 4) == round(float(q_reg), 4) and norm_mayus_limpio(r.get("Estado_Reverso", "")) not in {"REVERSADO", "ANULADO", "RECHAZADO"}]
            if _d_prev:
                _tx_p = str(_d_prev[-1].get("ID_Tx", "sin ID_Tx"))
                _hr_p = str(_d_prev[-1].get("Fecha_Hora", _d_prev[-1].get("Timestamp", "")))
                st.warning(f"Registro duplicado: ya existe un ingreso ({_tx_p} {_hr_p}) para Bodega {bod_norm}, Ubicación {ubic}, SKU {cod_sku} y Q={q_reg}. ¿Está seguro de guardar?")
                if not st.checkbox("Sí, estoy seguro: guardar registro duplicado", key=f"chk_dup_{_k_dup}"):
                    st.stop()
            q_acum_final = round(float(prev_comp) + (q_reg if est_rev_ini != "PENDIENTE_APROBACION" else 0.0), 4)
            dif_f, est_f, costo_total, costo_dif, c_unit_limpio = calcular_dif_estado_costo(
                q_acum_final, st_teo_r, q_reg, c_unit_r, est_rev=est_rev_ini
            )
            desc_r = flex_r("DESCRIPCIÓN", "DESCRIPCION", "DESC")
            prov_r = norm_mayus_limpio(flex_r("PROVEEDOR", "COD_PROV", "PROV"))
            linea_r = resolver_linea_inventario(
                flex_r("LÍNEA DE INVENTARIO", "LINEA DE INVENTARIO", "LINEA", "INVENTARIO"),
                cod_sku,
                st.session_state.get("_mapa_linea_sku_maestro", {}),
            )
            alt_r = norm_mayus_limpio(flex_r("ALTERNO", "ALT"))
            und_r = norm_mayus_limpio(flex_r("UNIDAD", "UND"))
            abc_r = mapa_abcxyz.get(cod_sku, {}).get("ABCXYZ", "CZ")
            nuevo = {
                "Periodo": periodo_act,
                "ID_Tx": tx_id_nuevo,
                "Timestamp": now.strftime("%Y-%m-%d %H:%M:%S"),
                "Correo_Usuario": usuario,
                "Ciudad": norm_mayus_limpio(ciudad),
                "Bodega": bod_norm,
                "Ubicacion": ubic,
                "COD_SKU": cod_sku,
                "ABCXYZ": abc_r,
                "Q": q_reg,
                "BOD/SKU": f"{bod_norm}-{cod_sku}",
                "Motivo": motivo_final,
                "Estado_Reverso": est_rev_ini,
                "LINEA DE INVENTARIO": linea_r,
                "PROVEEDOR": prov_r,
                "ALTERNO": alt_r,
                "DESCRIPCIÓN": desc_r,
                "UNIDAD": und_r,
                "DIFERENCIA": float(dif_f),
                "ESTADO": est_f,
                "COSTO UNITARIO": float(c_unit_limpio),
                "COSTO TOTAL": float(costo_total),
                "COSTO DIF": float(costo_dif),
                "QSA_Teorico": float(st_teo_r),
            }
            st.session_state["tx_en_proceso"] = True
            with st.spinner("Espera, estoy procesando tu transacción..."):
                _proc_box = st.empty()
                _proc_box.info("Espera, estoy procesando tu transacción... Guardando local y confirmando GS.")
                if guardar_json(nuevo):
                    try:
                        if marcar_etq:
                            agregar_etiqueta_cola(cod_sku, desc_r, bod_norm, ubic, usuario_lbl=usuario, copias=copias_etq)
                        consolidar_estado_sku_en_json(periodo_act, bod_norm, cod_sku, st_teo_r)
                        # Guardado local ya hecho; encolar para sync rápido sin bloquear al operario
                        try:
                            _p_cola = _pl.Path(__file__).resolve().parent / "pendientes_gs.json"
                            _cola = json.loads(_p_cola.read_text(encoding="utf-8")) if _p_cola.exists() else []
                            if not isinstance(_cola, list): _cola = []
                            _item = dict(nuevo); _item["ID_Tx_Env"] = tx_id_nuevo; _item["GS_Pendiente"] = True
                            _cola.append(_item)
                            _p_cola.write_text(json.dumps(_cola, ensure_ascii=False, indent=2), encoding="utf-8")
                            def _bg_gs(item=_item, tx=tx_id_nuevo):
                                try:
                                    enviar_gs(item, modo_dup="omitir")
                                except Exception as _e:
                                    print(f"[GS_BG_ERR] {tx}: {_e}")
                            threading.Thread(target=_bg_gs, daemon=True).start()
                            ok_g, est_g, tx_g = True, "enviando_bg", tx_id_nuevo
                        except Exception:
                            ok_g, est_g, tx_g = enviar_gs(nuevo, modo_dup="omitir")
                        _dup_prev = any(str(r.get("Periodo", "")).strip() == periodo_act and norm_bod(r.get("Bodega", "")) == bod_norm and norm_mayus_limpio(r.get("COD_SKU", "")) == cod_sku and norm_mayus_limpio(r.get("Ubicacion", "")) == ubic and float(num_es(r.get("Q", 0), max_abs=1e12)) == float(q_reg) for r in regs_respaldo_all[-300:-1])
                        st.session_state["cap_v"] += 1
                        st.session_state["sku_pend_scan"] = ""
                        st.session_state["scan_confirmado_cant"] = False
                        st.session_state["ultima_q_valida"] = 0
                        _alerta_dup = " | ¿Está seguro de registrar? Ya existe un registro previo con los mismos datos (Ubicación/Percha, SKU y Cantidad)." if _dup_prev else ""
                        if est_rev_ini == "PENDIENTE_APROBACION":
                            st.session_state["ultimo_tx_resumen"] = (
                                f"Registro ingresado: {html.escape(tx_id_nuevo)} | "
                                f"Bodega: {html.escape(bod_norm)} | SKU: {html.escape(cod_sku)} [{html.escape(abc_r)}] | "
                                f"Q: {fmt_miles_comas(q_reg, 0)} | Ubicación/Percha: {html.escape(ubic)} | "
                                f"Estado: PENDIENTE_REVERSO | GS: {html.escape(est_g)} ({html.escape(tx_g)}){_alerta_dup}"
                            )
                        else:
                            st.session_state["ultimo_tx_resumen"] = (
                                f"Registro ingresado: {html.escape(tx_id_nuevo)} | "
                                f"Bodega: {html.escape(bod_norm)} | SKU: {html.escape(cod_sku)} [{html.escape(abc_r)}] | "
                                f"Q: {fmt_miles_comas(q_reg, 0)} | Ubicación/Percha: {html.escape(ubic)} | "
                                f"Acum: {fmt_miles_comas(q_acum_final, 2)} | Dif: {fmt_miles_comas(dif_f, 2)} | "
                                f"Estado: {html.escape(est_f)} | GS: {html.escape(est_g)} ({html.escape(tx_g)}){_alerta_dup}"
                            )
                        try: st.toast("Transacción registrada y enviada a GS.", icon="✅")
                        except Exception: pass
                        st.rerun()
                    finally:
                        st.session_state["tx_en_proceso"] = False

    st.markdown("---")
    if st.session_state.get("ultimo_tx_resumen"):
        st.markdown(
            f'<div class="last-tx-banner notranslate" translate="no">{st.session_state["ultimo_tx_resumen"]}</div>',
            unsafe_allow_html=True,
        )
    st.caption("REPORTES Y TRAZABILIDAD")
    st.markdown("### Últimos Registros")
    prev_df = df_rep.copy() if not df_rep.empty else pd.DataFrame(columns=COLS_REP)
    if not prev_df.empty and "COD_SKU" in prev_df.columns:
        if "ABCXYZ" not in prev_df.columns: prev_df["ABCXYZ"] = ""
        prev_df["ABCXYZ"] = prev_df.apply(lambda r: r["ABCXYZ"] if str(r.get("ABCXYZ","")).strip() else mapa_abcxyz.get(str(r.get("COD_SKU","") or "").strip().upper(),{}).get("ABCXYZ",""), axis=1)
    if not prev_df.empty and str(st.session_state.get("rol_act", "")).lower() == "custodio" and "Bodega" in prev_df.columns:
        prev_df = prev_df[prev_df["Bodega"].apply(norm_bod) == bod_norm].copy()
    render_tabla_segura(prev_df.iloc[::-1], ["Timestamp", "Bodega", "COD_SKU", "ABCXYZ", "Q", "DIFERENCIA", "ESTADO", "Estado_Reverso"], max_filas=6)

if tab_dash is not None:
    with tab_rev_adm:
        st.markdown("### Autorización de Diferencias y Reversos (Revisión con Custodio)")
        if st.button("Sincronizar GS -> JSON", use_container_width=True, key="btn_sync_gs_rev"):
            _ag_r, _tot_r = sincronizar_gs_a_json(forzar_refresco=True)
            st.session_state["ultimo_tx_resumen"] = f"<b>Sync GS -> JSON:</b> {_ag_r} nuevos de {_tot_r} registros remotos."
            st.rerun()
        pend_rev_df = df_base_rep[
            (df_base_rep["Q"] < 0) & (df_base_rep["Estado_Reverso"] == "PENDIENTE_REVERSO")
        ] if not df_base_rep.empty else pd.DataFrame(columns=COLS_REP)
        if not pend_rev_df.empty:
            st.markdown("#### Reversos pendientes (Q < 0)")
            render_tabla_segura(pend_rev_df.iloc[::-1], [c for c in ["Timestamp", "Bodega", "COD_SKU", "Q", "DIFERENCIA", "ESTADO", "Estado_Reverso", "ID_Tx"] if c in pend_rev_df.columns], max_filas=25)
        if es_admin and df_base_rep.empty:
            st.warning("Sin registros base cargados en esta sesion para evaluar diferencias o estadisticas.")
        if es_admin and not df_base_rep.empty and "Estado_Auditoria" in df_base_rep.columns:
            _cuar_df = df_base_rep[(df_base_rep.apply(lambda r: _es_estado_pendiente_auditoria(r.get("ESTADO", ""), r.get("Estado_Reverso", "")) or str(r.get("Estado_Auditoria", "")).strip().upper() in {"EN_REVISION", "PENDIENTE_AUTORIZACION", "POR_AUTORIZAR", "POR AUTORIZAR (CUARENTENA)", "PENDIENTE_REVERSO", ""}, axis=1)) & (df_base_rep["DIFERENCIA"].apply(lambda x: num_es(x, max_abs=1e12) != 0))]
            if not _cuar_df.empty:
                st.markdown("#### Autorizacion de Diferencias (Sobrantes y Faltantes)")
                _opts_cuar = list(dict.fromkeys([f"{str(r.get('Periodo','')).strip()} | {norm_bod(r.get('Bodega',''))} | {norm_mayus_limpio(r.get('COD_SKU',''))} | Teo:{num_es(r.get('QSA_Teorico',0))} | Dif:{num_es(r.get('DIFERENCIA',0))} | TX:{str(r.get('ID_Tx','')).strip()}" for _, r in _cuar_df.iterrows()]))
                _sel_cuar = st.selectbox("Seleccionar SKU con diferencia pendiente de autorizacion:", _opts_cuar, key="sel_cuar_admin")
                _pin_dif = st.text_input("PIN Autorización Diferencia (4 dígitos):", type="password", max_chars=4, key="pin_dif_cuar_in").strip()
                if st.button("Autorizar Diferencia Seleccionada", key="btn_aut_cuar"):
                    _parts = [x.strip() for x in _sel_cuar.split("|")]
                    _teo_val = float(_parts[3].split(":", 1)[1].strip()) if len(_parts) >= 4 else 0.0
                    if len(_parts) >= 3:
                        _ok_d, _msg_d = autorizar_diferencia_sku(
                            _parts[0],
                            _parts[1],
                            _parts[2],
                            _teo_val,
                            admin_usr=usuario,
                            pin_ingresado=_pin_dif,
                        )
                        if _ok_d:
                            st.session_state["ultimo_tx_resumen"] = f"<b>Diferencia autorizada:</b> {_msg_d}"
                            st.session_state["aviso_aut_cuar"] = _msg_d
                            st.rerun()
                        else:
                            st.error(_msg_d)
                if st.session_state.get("aviso_aut_cuar"):
                    st.markdown(f"<div style='background:#14532D;color:#FFFFFF;border:1px solid #4ADE80;padding:10px 14px;border-radius:6px;font-weight:600;'>{html.escape(str(st.session_state.get('aviso_aut_cuar','')))}</div>", unsafe_allow_html=True)
                render_tabla_segura(_cuar_df.iloc[::-1], [col for col in ["Periodo", "Bodega", "COD_SKU", "DESCRIPCIÓN", "Q", "QSA_Teorico", "DIFERENCIA", "ESTADO", "Estado_Auditoria", "COSTO DIF"] if col in _cuar_df.columns], max_filas=25)
        if pend_rev_df.empty:
            st.caption("No hay reversos pendientes de aprobación en este momento.")
        else:
            render_tabla_segura(
                pend_rev_df.iloc[::-1],
                ["ID_Tx", "Timestamp", "Periodo", "Bodega", "COD_SKU", "Q", "QSA_Teorico", "COSTO UNITARIO", "Correo_Usuario", "Motivo"],
                max_filas=20,
            )
            lista_tx_pend = [norm_mayus_limpio(x) for x in pend_rev_df["ID_Tx"].tolist() if norm_mayus_limpio(x)]
            sel_tx_rev = st.selectbox("Seleccionar reverso pendiente:", lista_tx_pend, key="sel_tx_rev_admin")
            st.caption(f"PIN de autorización activo: **`{normalizar_pin_4d(st.session_state.get('pin_reverso_act', '7031'))}`**")
            r_col1, r_col2 = st.columns(2)
            if r_col1.button("Aprobar Reverso", use_container_width=True, key="btn_aprobar_rev"):
                ok_r, reg_mod = resolver_reverso_pendiente(sel_tx_rev, aprobar=True, admin_usr=usuario)
                if ok_r and reg_mod is not None:
                    enviar_gs(reg_mod, modo_dup="omitir")
                    st.session_state["ultimo_tx_resumen"] = f"<b>Reverso aprobado:</b> <code>{html.escape(sel_tx_rev)}</code> y consolidado aplicado."
                    st.rerun()
            if r_col2.button("Rechazar Reverso", use_container_width=True, key="btn_rechazar_rev"):
                ok_r, reg_mod = resolver_reverso_pendiente(sel_tx_rev, aprobar=False, admin_usr=usuario)
                if ok_r and reg_mod is not None:
                    enviar_gs(reg_mod, modo_dup="omitir")
                    st.session_state["ultimo_tx_resumen"] = f"<b>Reverso rechazado:</b> <code>{html.escape(sel_tx_rev)}</code>; no altera el consolidado oficial."
                    st.rerun()
        st.divider()


    with tab_dash:
        _c_tit, _c_btn = st.columns([4, 1.3])
        with _c_tit:
            st.markdown("### Panorama General de Toma Física & Avance Nacional")
        with _c_btn:
            if st.button("Actualizar avance", use_container_width=True, key="btn_upd_avance_kpi"):
                # TX_FAST: omitir clear_cache tras POST
                st.rerun()
        st.markdown("""
        <style>
        .kpi-grid-tf { display:grid; grid-template-columns:repeat(auto-fit, minmax(190px, 1fr)); gap:10px; margin:6px 0 12px 0; }
        .kpi-card-tf { background:#0F2942; border:1px solid #254E78; border-radius:10px; padding:10px 12px; min-width:0; }
        .kpi-lbl-tf { font-size:0.74rem; color:#CBD5E1; text-transform:uppercase; letter-spacing:0.04em; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
        .kpi-val-tf { font-size:1.35rem; font-weight:700; color:#FFFFFF; font-variant-numeric:tabular-nums; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; margin-top:2px; }
        </style>
        """, unsafe_allow_html=True)
        st.caption(
            f"**Fuente de datos:** `{origen_label}` | **Filas base:** `{len(df_base_rep)}` -> **Filtradas:** `{len(df_rep)}` | "
            f"**Filtros:** Periodo `{f_per}` | Bodega `{f_bod}` | Ciudad `{f_ciu}` | Custodio `{f_cus}` | SKU `{f_sku}` | Prov `{f_prv}`"
        )


        if df_rep.empty:
            st.markdown("<div style=\"color:#FFFFFF;font-weight:600;padding:8px 0;\">No hay registros que coincidan con los filtros seleccionados en la carpeta 3 del panel izquierdo.</div>", unsafe_allow_html=True)
            if not df_base_rep.empty:
                st.warning(f"Hay {len(df_base_rep)} fila(s) base disponibles pero 0 con el filtro actual (`Periodo: {f_per}`, `Bodega: {f_bod}`, `Ciudad: {f_ciu}`).")
                if st.button("Mostrar todos los registros (Ver todo)", key="btn_ver_todo_dash"):
                    resetear_filtros_estadistica()
                    st.rerun()
        else:
            sob_cnt = int((df_sku_rep["Estado_Neto"] == "SOBRANTE").sum()) if not df_sku_rep.empty else 0
            fal_cnt = int((df_sku_rep["Estado_Neto"] == "FALTANTE").sum()) if not df_sku_rep.empty else 0
            ok_cnt = int((df_sku_rep["Estado_Neto"] == "CUADRADO (OK)").sum()) if not df_sku_rep.empty else 0
            pend_r_cnt = int((df_rep["ESTADO"] == "PENDIENTE_REVERSO").sum())
            q_neta_sum = float(df_sku_rep["Q_Neta"].sum()) if not df_sku_rep.empty else 0.0
            val_neto_sum = float(df_sku_rep["Costo_Total_Neto"].sum()) if not df_sku_rep.empty else 0.0
            dif_neto_sum = float(df_sku_rep["Costo_Dif_Neto"].sum()) if not df_sku_rep.empty else 0.0

            df_bod_av = construir_resumen_bodega(df_rep, nac_rows, muestreo=muestreo_rep, bodega_filtro=f_bod)
            _teo_tot = int(df_bod_av["SKU_Teoricos"].sum()) if (not df_bod_av.empty and "SKU_Teoricos" in df_bod_av.columns) else 0
            _con_tot = int(df_bod_av["SKU_Contados"].sum()) if (not df_bod_av.empty and "SKU_Contados" in df_bod_av.columns) else 0
            _av_pct  = (_con_tot / _teo_tot * 100.0) if _teo_tot > 0 else 0.0
            _q_fmt   = fmt_miles_comas(q_neta_sum, 0)
            _val_fmt = fmt_moneda_ec(val_neto_sum, 2)
            _dif_fmt = fmt_moneda_ec(dif_neto_sum, 2)
            _cards = [
                ("Transacciones (Tx)", fmt_miles_comas(len(df_rep), 0)),
                ("SKUs Contados / NAC", f"{fmt_miles_comas(_con_tot, 0)} / {fmt_miles_comas(_teo_tot, 0)}"),
                ("Avance vs NAC", f"{fmt_miles_comas(_av_pct, 1)}%"),
                ("Cantidad Física Neta (Q)", _q_fmt),
                ("Valor Contado Neto", _val_fmt),
                ("Impacto Dif. Neto", _dif_fmt),
            ]
            _html_cards = "".join(
                f"<div class='kpi-card-tf'><div class='kpi-lbl-tf'>{html.escape(lbl)}</div><div class='kpi-val-tf'>{html.escape(val)}</div></div>"
             for lbl, val in _cards
            )
            st.markdown(f"<div class='kpi-grid-tf'>{_html_cards}</div>", unsafe_allow_html=True)

            st.markdown(
                f"**Estados Netos por SKU:** &nbsp; **SOBRANTE:** `{sob_cnt}` &nbsp;|&nbsp; **FALTANTE:** `{fal_cnt}` "
                f"&nbsp;|&nbsp; **CUADRADO (OK):** `{ok_cnt}` &nbsp;|&nbsp; **Tx PENDIENTE_REVERSO:** `{pend_r_cnt}`"
            )
            df_bod_av = construir_resumen_bodega(df_rep, nac_rows, muestreo=muestreo_rep, bodega_filtro=f_bod)
            if not df_bod_av.empty:
                _aut_b = df_rep[df_rep["Estado_Auditoria"].astype(str).str.strip().str.upper() == "AUTORIZADO"].groupby("Bodega")["COD_SKU"].nunique().to_dict() if "Estado_Auditoria" in df_rep.columns else {}
                _dv = df_bod_av.assign(Autorizados=df_bod_av["Bodega"].map(lambda b: int(_aut_b.get(b, 0))))[["Bodega", "SKU_Teoricos", "SKU_Contados", "Avance_Pct", "Sobrantes", "Faltantes", "Autorizados", "Cuadrados"]]
                st.markdown("""
                <style>
                .panel-matrices-tf { background:#10253A; border:1px solid #2B5B84; border-left:4px solid #38BDF8; border-radius:10px; padding:12px 14px; margin:8px 0 14px 0; }
                .panel-matrices-tf [data-testid="stDataFrame"], .panel-matrices-tf .stTable { background:#16324F !important; border-radius:8px; padding:4px; }
                </style>
                <div class="panel-matrices-tf">
                """, unsafe_allow_html=True)
                st.markdown("**Avance por Bodega para Custodios**")
                render_tabla_segura(_dv, list(_dv.columns), max_filas=20)
                st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
                st.markdown("#### Matriz de Avance y Valoración Total por Bodega")
                if not df_bod_av.empty:
                    render_tabla_segura(
                        df_bod_av,
                        ["Bodega", "SKU_Teoricos", "SKU_Contados", "SKU_Pendientes", "Avance_Pct", "Tx", "Cantidad_Q", "QSA_Teorico_Tot", "Diferencia_Q_Tot", "Sobrantes", "Faltantes", "Cuadrados", "Costo_Total_USD", "Costo_Dif_USD"],
                        max_filas=20,
                    )
                st.markdown("</div>", unsafe_allow_html=True)
            if "Correo_Usuario" in df_rep.columns and not df_rep.empty:
                _tc = pd.to_datetime(df_rep["Timestamp"], errors="coerce", utc=True).dt.tz_convert("America/Guayaquil").dt.tz_localize(None)
                _da = df_rep.assign(_ts=_tc).groupby("Correo_Usuario", as_index=False).agg(Bodegas=("Bodega", lambda x: ", ".join(sorted(set(str(v) for v in x if str(v).strip())))), Tx_Total=("ID_Tx", "count"), Ultimo_Registro=("_ts", "max")).sort_values("Ultimo_Registro", ascending=False)
                _ah = pd.Timestamp.now()
                _dt_u = pd.to_datetime(_da["Ultimo_Registro"], errors="coerce")
                if getattr(_dt_u.dt, "tz", None) is not None:
                    _dt_u = _dt_u.dt.tz_convert(None)
                _ah_n = pd.Timestamp(_ah)
                if _ah_n.tzinfo is not None:
                    _ah_n = _ah_n.tz_convert(None)
                _da["Estado_Login"] = _dt_u.apply(lambda x: "ACTIVO / TRABAJANDO" if pd.notna(x) and (_ah_n - x).total_seconds() <= 7200 else "INACTIVO / SIN REPORTE RECIENTE")
                _da["Ultimo_Registro"] = _dt_u.dt.strftime("%Y-%m-%d %H:%M:%S").fillna("-")
                st.markdown("**Estado de Login y Actividad de Custodios**")
                render_tabla_segura(_da[["Correo_Usuario", "Estado_Login", "Bodegas", "Tx_Total", "Ultimo_Registro"]], ["Correo_Usuario", "Estado_Login", "Bodegas", "Tx_Total", "Ultimo_Registro"], max_filas=25)

            st.divider()
            render_graficos_avance_operativo(df_bod_av)
            st.divider()

            df_cus_g = (
                df_rep[~df_rep["ESTADO"].isin(["PENDIENTE_REVERSO", "REVERSO_RECHAZADO"])]
                .groupby("Correo_Usuario", as_index=False)
                .agg(Transacciones=("ID_Tx", "count"), Unidades_Q=("Q", "sum"))
                .sort_values("Transacciones", ascending=False)
            )
            render_svg_barras_simples(df_cus_g, "Correo_Usuario", "Unidades_Q", "Totales de Unidades Contadas (Q) por Custodio", color_pos="#2563EB", es_moneda=False)

            df_est_g = (
                df_sku_rep.groupby("Estado_Neto", as_index=False)
                .agg(SKUs=("COD_SKU", "count"), Costo_Dif_Neto=("Costo_Dif_Neto", "sum"))
                if not df_sku_rep.empty else pd.DataFrame()
            )
            render_svg_barras_simples(df_est_g, "Estado_Neto", "Costo_Dif_Neto", "Impacto Económico Total por Estado de SKU", color_pos="#16A34A", color_neg="#DC2626", es_moneda=True)

            st.divider()
            st.markdown("#### Consolidado Neto por SKU (Una fila por SKU sin duplicar diferencias)")
            if not df_sku_rep.empty:
                render_tabla_segura(
                    df_sku_rep,
                    ["Periodo", "Ciudad", "Bodega", "COD_SKU", "ABCXYZ", "DESCRIPCIÓN", "PROVEEDOR", "Tx_Count", "Q_Neta", "QSA_Teorico", "Diferencia_Neta", "Estado_Neto", "Costo_Unitario", "Costo_Total_Neto", "Costo_Dif_Neto"],
                    max_filas=40,
                )
            st.markdown("#### Bitácora de Transacciones Filtradas")
            render_tabla_segura(
                df_rep.iloc[::-1],
                ["ID_Tx", "Timestamp", "Correo_Usuario", "Ciudad", "Bodega", "PROVEEDOR", "COD_SKU", "ABCXYZ", "Q", "QSA_Teorico", "DIFERENCIA", "ESTADO", "Estado_Reverso", "COSTO UNITARIO", "COSTO TOTAL", "COSTO DIF"],
                max_filas=30,
            )

with tab_etq:
    st.markdown("### Cola de Etiquetas (~5,8 × 2,5 cm) & Armado de Hoja A4")
    st.caption("Diseño centrado: `DESCRIPCIÓN` arriba + código de barras `CODE 128` al centro + `COD_SKU` abajo + bodega en negrita inferior izquierda + borde punteado para recorte.")
    ec1, ec2, ec3, ec4 = st.columns([2.2, 1.0, 1.0, 1.4])
    sku_etq_man = norm_mayus_limpio(ec1.text_input("Agregar COD_SKU a cola:", key="sku_etq_man_in"))
    cop_etq_man = ec2.number_input("Copias:", min_value=1, max_value=33, value=1, step=1, key="cop_etq_man_in")
    if ec3.button("Agregar", use_container_width=True, disabled=not bool(sku_etq_man), key="btn_add_etq_man"):
        desc_m = dict_maestro.get(sku_etq_man, {}).get("DESCRIPCIÓN") or dict_maestro.get(sku_etq_man, {}).get("DESCRIPCION") or ""
        prov_m = dict_maestro.get(sku_etq_man, {}).get("PROVEEDOR") or dict_maestro.get(sku_etq_man, {}).get("COD_PROV") or ""
        agregar_etiqueta_cola(sku_etq_man, desc_m, bod_norm, "", usuario_lbl=usuario, copias=cop_etq_man, prov=prov_m)
        st.rerun()
    if ec4.button("Vaciar cola", use_container_width=True, disabled=len(st.session_state["cola_etiquetas"]) == 0, key="btn_vaciar_etq"):
        st.session_state["cola_etiquetas"] = []
        st.rerun()

    if not df_rep.empty:
        skus_filt = sorted([s for s in df_rep["COD_SKU"].unique() if s])
        if skus_filt:
            f_et1, f_et2 = st.columns([3, 1.5])
            sel_skus_etq = f_et1.multiselect("Marcar SKUs del filtro actual para etiqueta:", skus_filt, key="ms_skus_etq")
            if f_et2.button("Sumar seleccionados a cola", use_container_width=True, disabled=not bool(sel_skus_etq), key="btn_sum_ms_etq"):
                for s_item in sel_skus_etq:
                    d_s = dict_maestro.get(s_item, {}).get("DESCRIPCIÓN") or dict_maestro.get(s_item, {}).get("DESCRIPCION") or ""
                    prv_s = dict_maestro.get(s_item, {}).get("PROVEEDOR") or dict_maestro.get(s_item, {}).get("COD_PROV") or ""
                    agregar_etiqueta_cola(s_item, d_s, bod_norm, "", usuario_lbl=usuario, copias=1, prov=prv_s)
                st.rerun()

    cola_act = st.session_state.get("cola_etiquetas", [])
    st.caption(f"Etiquetas acumuladas en cola: **{len(cola_act)}** (hasta 33 etiquetas por hoja A4 en grilla 3×11 de ~5,8×2,5 cm).")
    if cola_act:
        render_tabla_segura(pd.DataFrame(cola_act), ["DESCRIPCION", "COD_SKU", "BODEGA"], max_filas=60)
    render_hoja_a4_etiquetas(cola_act, cod_label=st.session_state["cod_label_act"], ancho_mm=58, alto_mm=25)

if tab_exp is not None:
    with tab_exp:
        st.markdown("### Detalle Filtrado & Exportación a Excel")
        if df_rep.empty:
            st.info("No hay registros disponibles con los filtros actuales.")
        else:
            st.download_button(
                f"Descargar Excel Completo ({len(df_rep)} registros)",
                data=excel_bytes(df_rep, nac_rows=nac_rows, muestreo=muestreo_rep),
                file_name=f"TomaFisica_V7gPro_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="btn_dl_tab",
            )
            render_tabla_segura(df_rep.iloc[::-1], COLS_REP, max_filas=50)

            st.markdown('---')
            st.markdown('#### Descarga Controlada para Micro (Cuadrados OK y Autorizados - Sin Duplicados)')
            _ruta_log_micro = _pl.Path(resolver_ruta("micro_subidos_log.json", "micro_subidos_log.json"))
            try:
                _log_micro = json.loads(_ruta_log_micro.read_text(encoding='utf-8')) if _ruta_log_micro.exists() else {}
            except Exception:
                _log_micro = {}
            _df_m = df_base_rep.copy() if not df_base_rep.empty else df_rep.copy()
            if 'Timestamp' in _df_m.columns:
                _df_m = _df_m.sort_values('Timestamp', ascending=True)
            _col_aut = next((c for c in ['AUTORIZADO', 'Autorizado', 'Estado_Autorizacion', 'AUTORIZACION'] if c in _df_m.columns), None)
            if _col_aut:
                _mask_aut = _df_m[_col_aut].astype(str).str.strip().str.upper().isin(['SI', 'SÍ', 'TRUE', '1', 'AUTORIZADO', 'APROBADO', 'OK'])
                _df_m = _df_m[_mask_aut]
            _mask_sq = _df_m['ESTADO'].astype(str).str.strip().str.upper().isin(['CUADRADO (OK)', 'CUADRADO', 'OK']) if 'ESTADO' in _df_m.columns else pd.Series(False, index=_df_m.index)
            _df_sq = _df_m[_mask_sq].copy()
            if not _df_sq.empty and all(c in _df_sq.columns for c in ['Bodega', 'COD_SKU']):
                _df_sq = _df_sq.drop_duplicates(subset=['Bodega', 'COD_SKU'], keep='last')
            if not _df_sq.empty:
                _df_sq['_huella_micro'] = _df_sq.apply(lambda r: '::'.join([norm_bod(r.get('Bodega', '')), norm_mayus_limpio(r.get('COD_SKU', '')), str(r.get('Timestamp', '')).strip()]), axis=1)
                _df_pend = _df_sq[~_df_sq['_huella_micro'].isin(_log_micro.keys())].copy()
                _df_ya = _df_sq[_df_sq['_huella_micro'].isin(_log_micro.keys())].copy()
            else:
                _df_pend = pd.DataFrame(columns=list(_df_sq.columns) + ['_huella_micro'])
                _df_ya = pd.DataFrame(columns=list(_df_sq.columns) + ['_huella_micro'])
            _c1, _c2 = st.columns(2)
            _c1.metric('Pendientes Micro (Cuadrado OK)', len(_df_pend))
            _c2.metric('Ya descargados / registrados', len(_df_ya))
            _inc_ya = st.checkbox('Incluir registros ya marcados como subidos a Micro', value=False, key='chk_inc_ya_micro')
            _df_exp_m = pd.concat([_df_pend, _df_ya], ignore_index=True) if _inc_ya else _df_pend
            _cols_m = [c for c in ['Periodo', 'Timestamp', 'Bodega', 'COD_SKU', 'Q', 'QSA_Teorico', 'DIFERENCIA', 'ESTADO'] if c in _df_exp_m.columns]
            _huellas_a_marcar = _df_exp_m['_huella_micro'].tolist() if not _df_exp_m.empty else []
            def _marcar_descarga_micro(_hs=_huellas_a_marcar):
                _now_s = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                _usr_s = str(st.session_state.get('usr_act', 'oficina')).strip()
                for _h in _hs:
                    _log_micro[_h] = {'fecha_descarga': _now_s, 'usuario': _usr_s}
                _ruta_log_micro.write_text(json.dumps(_log_micro, ensure_ascii=False, indent=2), encoding='utf-8')
                st.session_state['ultimo_descarga_micro_ts'] = _now_s
            if not _df_exp_m.empty:
                st.download_button(f'Descargar Reporte Micro ({len(_df_exp_m)} SKU)', data=excel_bytes(_df_exp_m[_cols_m] if _cols_m else _df_exp_m, nac_rows=[], muestreo=False), file_name=f'Micro_CuadradosOK_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx', mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', use_container_width=True, key='btn_dl_micro_ctrl', on_click=_marcar_descarga_micro)
            else:
                st.info('No hay SKU en CUADRADO (OK) (y autorizados) pendientes de descarga para Micro.')
            if st.session_state.get('ultimo_descarga_micro_ts'):
                st.success(f'Ultima descarga registrada para Micro: {st.session_state["ultimo_descarga_micro_ts"]} - lote guardado en micro_subidos_log.json para evitar duplicados.')

        st.markdown("---")
        st.markdown(f"**Reporte de LOGS** — {PESTANA_LOGS_GS} (Columnas A:C)")
        logs_act = cargar_logs()
        pend_logs = [lg for lg in logs_act if str(lg.get("Enviado_GS", "NO")).upper() != "SI"]
        lcol1, lcol2, lcol3 = st.columns([1.6, 1.4, 2])
        if lcol1.button(f"Enviar a {PESTANA_LOGS_GS} ({len(pend_logs)})", use_container_width=True, key="btn_send_logs"):
            if pend_logs:
                ok_cnt_l, tot_cnt_l = enviar_logs_a_gs(pend_logs)
                guardar_logs_lista(logs_act)
                st.session_state["ultimo_tx_resumen"] = f"<b>Logs enviados a {html.escape(PESTANA_LOGS_GS)}:</b> {ok_cnt_l}/{tot_cnt_l} registros."
                st.rerun()
            else:
                st.info(f"No hay logs pendientes por enviar a {PESTANA_LOGS_GS}.")
        if lcol2.button("Limpiar LOGS locales", use_container_width=True, key="btn_clear_logs"):
            if logs_act:
                guardar_logs_lista([])
                st.session_state["ultimo_tx_resumen"] = "<b>Historial de LOGS locales limpiado.</b>"
                st.rerun()
            else:
                st.info("No hay logs locales para limpiar.")
        lcol3.caption(f"Pestaña destino: `{PESTANA_LOGS_GS}` (`A:C`) | Total: `{len(logs_act)}` | Pendientes: `{len(pend_logs)}`")
        if logs_act:
            df_logs = pd.DataFrame(logs_act).iloc[::-1]
            for c_l in COLS_LOG_UI:
                if c_l not in df_logs.columns:
                    df_logs[c_l] = ""
            render_tabla_segura(df_logs, COLS_LOG_UI, max_filas=40)
        else:
            st.info("Sin errores registrados en este momento.")


def _aplicar_tema_grafico(fig, fondo_claro=False):
    if fig is None:
        return fig
    if fondo_claro:
        bg, fg, grid = "#FFFFFF", "#0F172A", "rgba(15,23,42,0.14)"
    else:
        bg, fg, grid = "#162033", "#F1F5F9", "rgba(226,232,240,0.18)"
    try:
        fig.update_layout(
            paper_bgcolor=bg,
            plot_bgcolor=bg,
            font=dict(color=fg),
            xaxis=dict(color=fg, gridcolor=grid, tickfont=dict(color=fg)),
            yaxis=dict(color=fg, gridcolor=grid, tickfont=dict(color=fg)),
            legend=dict(font=dict(color=fg)),
        )
    except Exception:
        pass
    return fig

if "regs_respaldo_all" in globals() or "regs_respaldo_all" in locals():
    try:
        _regs_hook = regs_respaldo_all if "regs_respaldo_all" in locals() else globals().get("regs_respaldo_all", [])
        _bod_hook = bod_norm if "bod_norm" in locals() else "TODAS"
        def _render_bloque_v916_docs_y_reportes(_regs, _bod):
            with st.expander("Acta imprimible de cierre de inventario", expanded=False):
                _c1, _c2, _c3 = st.columns(3)
                _ciudad = _c1.text_input("Ciudad", value="Quito", key="acta_ciudad")
                _periodo = _c2.text_input("Periodo", value=datetime.now().strftime("%Y-%m"), key="acta_periodo")
                _custodio = _c3.text_input("Custodio responsable", value=str(st.session_state.get("usr_act", "")), key="acta_custodio")
                _n_tx = len(_regs) if isinstance(_regs, list) else 0
                _now = datetime.now()
                _acta_html = f'<!doctype html><html lang="es"><head><meta charset="utf-8"><title>Acta Cierre Inventario</title><style>body{{font-family:Arial,sans-serif;margin:40px;color:#111;line-height:1.5}}h2{{text-align:center;margin-bottom:24px}}.firmas{{display:flex;justify-content:space-between;margin-top:70px}}.firma{{width:30%;text-align:center;border-top:1px solid #111;padding-top:6px;font-size:12px}}@media print{{body{{margin:20px}}}}</style></head><body><h2>ACTA DE LEVANTAMIENTO Y CONCILIACIÓN DE INVENTARIO FÍSICO</h2><p>En la ciudad de <b>{html.escape(_ciudad)}</b>, a los <b>{_now.day}</b> días del mes de <b>{_now.strftime("%m")}</b> de <b>{_now.year}</b>, siendo las <b>{_now.strftime("%H:%M")}</b>, los abajo firmantes dejamos constancia de la ejecución del conteo físico correspondiente al período <b>{html.escape(_periodo)}</b>, Bodega <b>{html.escape(str(_bod))}</b>, registrado en <b>TomaFisicaApp v9.16</b>.</p><p><b>Alcance y trazabilidad:</b> se procesaron <b>{_n_tx}</b> transacciones (<code>ID_Tx</code>) con respaldo en hoja activa y registro de telemetría.</p><p><b>Diferencias y estados:</b> las diferencias detectadas quedaron clasificadas bajo estados canónicos y sujetas a revisión/autorización documentada. Los registros anulados o reversos no computan como conteo válido.</p><p><b>Conformidad:</b> el procedimiento se ejecutó conforme a los controles internos establecidos, sin perjuicio de ajustes posteriores respaldados por informe técnico.</p><div class="firmas"><div class="firma">Jefe de Logística / Admin</div><div class="firma">Custodio: {html.escape(_custodio or "_________________")}</div><div class="firma">Auditoría / Gerencia</div></div></body></html>'
                st.download_button(
                    "Descargar Acta Imprimible (HTML)",
                    data=_acta_html.encode("utf-8"),
                    file_name=f"Acta_Inventario_{str(_bod)}_{_now.strftime('%Y%m%d_%H%M')}.html",
                    mime="text/html",
                    use_container_width=True,
                    key="btn_dl_acta_html",
                )

        _render_bloque_v916_docs_y_reportes(_regs_hook, _bod_hook)
    except Exception as _e_hook:
        st.caption(f"Nota modulo docs/reportes: {_e_hook}")

# === VISOR_LOGS_PREVENTIVOS ===
if bool(globals().get('es_admin', False)):
    _lp = st.session_state.get('logs_preventivos', [])
    if _lp:
        with st.expander(f'Telemetria preventiva GS / Inactividad ({len(_lp)} eventos)', expanded=False):
            _df_lp = pd.DataFrame(_lp)
            st.dataframe(_df_lp.tail(50), use_container_width=True)
            st.download_button('Descargar logs preventivos CSV', _df_lp.to_csv(index=False).encode('utf-8-sig'), file_name='logs_preventivos_gs.csv', mime='text/csv', key='dl_logs_prev_csv')
