import py_compile
import re

p = "streamlit_app.py"
s = open(p, encoding="utf-8").read()

nuevo_bloque = '''def _parsear_filas_a_maestro_y_nac(filas):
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
                if "COSTO" in h and ("UNIT" in h or h == "COSTO" or "W" == h) and vs_cell != "":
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
def cargar_fuente_gs_externa(url_gs):
    u = str(url_gs or "").strip()
    if not u:
        u = "https://docs.google.com/spreadsheets/d/18wP5AIAaJU1zSMu5GSza7wOmMyZwpYWd1CxlFwBeW5M/gviz/tq?tqx=out:csv&sheet=NAC_Maestro"
    elif "docs.google.com/spreadsheets/d/" in u and "sheet=" not in u and "gid=" not in u:
        base_id = u.split("/d/", 1)[1].split("/", 1)[0]
        u = f"https://docs.google.com/spreadsheets/d/{base_id}/gviz/tq?tqx=out:csv&sheet=NAC_Maestro"
    elif "/edit" in u and "/export" not in u and "/gviz" not in u:
        u = u.split("/edit", 1)[0] + "/export?format=csv"
    if not u:
        return {}, []
    try:
        r = requests.get(u, headers={"User-Agent": "Mozilla/5.0"}, verify=False, timeout=15, allow_redirects=True)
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
        return {}, []'''

patron = r"def _parsear_filas_a_maestro_y_nac\(filas\):.*?log_err\(f\"GS Catálogo: \{e\}\", origen=\"GS_CAT\"\)\s*return \{\}, \[\]"
out, n = re.subn(patron, nuevo_bloque, s, count=1, flags=re.S)
assert n == 1, f"No se encontró el bloque exacto (matches={n})"
open(p, "w", encoding="utf-8").write(out)
py_compile.compile(p, doraise=True)
print("PARCHE_MAESTRO_GS_OK | LINEAS:", len(out.splitlines()))