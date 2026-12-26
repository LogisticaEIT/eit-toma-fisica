import csv, json, re

rows = json.load(open("snap_rw_audit.json", encoding="utf-8"))
excl = json.load(open("excl_multicaptura_huerfanos.json", encoding="utf-8"))
excl_ids = {str(x).strip() for x in excl.get("ids_tx", [])}
drop_ids = {"TX-20261223102630-929-02", "TX-20261223102254-045-01"}

def num(x):
    if isinstance(x, (int, float)): return float(x)
    s = str(x or "").strip()
    if not s: return 0.0
    if re.match(r"^-?\d{1,3}(\.\d{3})*(,\d+)?$", s):
        return float(re.sub(r"[^0-9.-]", "", s.replace(".", "").replace(",", ".")))
    if re.match(r"^-?\d{1,3}(,\d{3})*(\.\d+)?$", s):
        return float(s.replace(",", ""))
    return float(s.replace(",", "."))

def norm_sku(s):
    return re.sub(r"\s+", " ", str(s or "").strip().upper())

def key_from_row(r):
    cod = norm_sku(r.get("COD_SKU") or "")
    if cod:
        return cod
    v = norm_sku(r.get("BOD/SKU") or "")
    return v.split("-", 1)[1] if "-" in v else v

nac = {}
with open("nac_maestro_w.csv", newline="", encoding="utf-8-sig") as f:
    for r in csv.DictReader(f):
        k = norm_sku(r.get("CODIGO") or r.get("SKU") or r.get("BOD/SKU") or "")
        vals = list(r.values())
        w = r.get("COSTO UNITARIO") or r.get("W") or r.get("COSTO_W") or (vals[22] if len(vals) > 22 else 0)
        if k:
            nac[k] = num(w)

out = []
for r in rows:
    tid = str(r.get("ID_Tx") or r.get("id_tx") or "").strip()
    if tid in excl_ids or tid in drop_ids:
        continue
    k = key_from_row(r)
    c = nac.get(k)
    fis = num(r.get("Q") if r.get("Q") not in (None, "") else (r.get("CONTADO") or r.get("CANT_FISICA") or 0))
    sis = num(r.get("QSA_Teorico") if r.get("QSA_Teorico") not in (None, "") else (r.get("STOCK_SISTEMA") or r.get("SISTEMA") or 0))
    d = dict(r)
    if c is not None:
        d["COSTO_NAC_W"] = round(c, 4)
        d["COSTO_DIF_NAC"] = round((fis - sis) * c, 2)
        d["COSTO_TOTAL_NAC"] = round(fis * c, 2)
    d["ESTADO_HELPER"] = "CONTABILIZADO"
    out.append(d)

with open("helper_nac_cierre.json", "w", encoding="utf-8") as f:
    json.dump(out, f, ensure_ascii=False, indent=2)
miss = sum(1 for x in out if "COSTO_NAC_W" not in x)
print(f"OK -> {len(out)} filas | {len(nac)} SKUs NAC | sin_match={miss}")