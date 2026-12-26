import collections, json, re

rows = json.load(open("snap_rw_audit.json", encoding="utf-8"))
excl = json.load(open("excl_multicaptura_huerfanos.json", encoding="utf-8"))
excl_ids = {str(x).strip() for x in excl.get("ids_tx", [])}
drop_ids = {"TX-20261223102630-929-02", "TX-20261223102254-045-01"}
fixes = {"03-050560.0000.415": 8.21, "05-W0970530052": 1.18}
ck = "COSTO DIF." if any("COSTO DIF." in r for r in rows) else "COSTO DIF"


def num(x):
    if isinstance(x, (int, float)):
        return float(x)
    s = str(x or "").strip()
    if not s:
        return 0.0
    if re.match(r"^-?\d{1,3}(\.\d{3})*(,\d+)?$", s):
        return float(re.sub(r"[^0-9.-]", "", s.replace(".", "").replace(",", ".")))
    if re.match(r"^-?\d{1,3}(,\d{3})*(\.\d+)?$", s):
        return float(s.replace(",", ""))
    return float(s.replace(",", "."))


def fmt(v):
    return f"{v:,.2f}".replace(",", "X").replace(".", " ").replace("X", ".").replace(" ", ",")


kept = [
    r for r in rows
    if (tid := str(r.get("ID_Tx") or r.get("id_tx") or "").strip()) not in excl_ids
    and tid not in drop_ids
]

for w in ("EN_REVISION", "REVISAR_DIF"):
    acc = collections.defaultdict(lambda: [0, 0.0, 0.0])
    for r in kept:
        if str(r.get("TM-MICRO") or "").strip().upper() != w:
            continue
        sku = str(r.get("BOD/SKU") or "").strip()
        cd = num(r.get(ck, 0))
        if sku in fixes and w == "EN_REVISION" and abs(cd) > abs(fixes[sku]) * 50:
            cd = fixes[sku]
        ct = num(r.get("COSTO TOTAL", 0))
        acc[sku][0] += 1
        acc[sku][1] += cd
        acc[sku][2] += ct
    print(f"\n=== TOP 15 {w} ===")
    for i, (sku, (n, cd, ct)) in enumerate(
        sorted(acc.items(), key=lambda kv: abs(kv[1][1]), reverse=True)[:15], 1
    ):
        print(f"{i:>2}. {sku:<22} | N={n:>2} | CDIF={fmt(cd):>11} | CT={fmt(ct):>11}")