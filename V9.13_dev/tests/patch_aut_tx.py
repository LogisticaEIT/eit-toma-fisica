import pathlib
import py_compile

p = pathlib.Path(r"C:\Users\hp\TomaFisica_Oficial_GitHub\V9.13_dev\TomaFisicaApp_V9.13_dev.py")
s = p.read_text(encoding="utf-8", errors="ignore")

old_sig = "def autorizar_diferencia_sku(periodo_k, bod_k, sku_k, st_teo_k, admin_usr=\"\", pin_ingresado=\"\"):"
new_sig = "def autorizar_diferencia_sku(periodo_k, bod_k, sku_k, st_teo_k, admin_usr=\"\", pin_ingresado=\"\", id_tx_k=\"\"):"
assert old_sig in s, "NO_SIG"
s = s.replace(old_sig, new_sig, 1)

old_match = """            if (
                str(r.get("Periodo", "")).strip() == per_s
                and norm_bod(r.get("Bodega", "")) == bod_s
                and norm_mayus_limpio(r.get("COD_SKU", "")) == sku_s
            ):"""
new_match = """            tx_r = str(r.get("ID_Tx", "") or "").strip().upper()
            tx_k = str(id_tx_k or "").strip().upper()
            if (
                str(r.get("Periodo", "")).strip() == per_s
                and norm_bod(r.get("Bodega", "")) == bod_s
                and norm_mayus_limpio(r.get("COD_SKU", "")) == sku_s
                and (not tx_k or tx_r == tx_k)
            ):"""
assert old_match in s, "NO_MATCH_M"
s = s.replace(old_match, new_match, 1)

old_json = """        if os.path.exists(json_path):
            d = json.load(open(json_path, encoding="utf-8"))
            if isinstance(d, list) and _m(d):
                json.dump(d, open(json_path, "w", encoding="utf-8"), indent=2, ensure_ascii=False)"""
new_json = """        if os.path.exists(json_path):
            with open(json_path, encoding="utf-8") as f_in:
                d = json.load(f_in)
            if isinstance(d, list) and _m(d):
                with open(json_path, "w", encoding="utf-8") as f_out:
                    json.dump(d, f_out, indent=2, ensure_ascii=False)"""
assert old_json in s, "NO_JSON"
s = s.replace(old_json, new_json, 1)

old_act = """    act = [
        dict(r)
        for r in _src_list
        if str(r.get("Periodo", "")).strip() == per_s
        and norm_bod(r.get("Bodega", "")) == bod_s
        and norm_mayus_limpio(r.get("COD_SKU", "")) == sku_s
    ]"""
new_act = """    tx_k_act = str(id_tx_k or "").strip().upper()
    act = [
        dict(r)
        for r in _src_list
        if str(r.get("Periodo", "")).strip() == per_s
        and norm_bod(r.get("Bodega", "")) == bod_s
        and norm_mayus_limpio(r.get("COD_SKU", "")) == sku_s
        and (not tx_k_act or str(r.get("ID_Tx", "") or "").strip().upper() == tx_k_act)
    ]"""
assert old_act in s, "NO_ACT"
s = s.replace(old_act, new_act, 1)

old_call = """                            pin_ingresado=_pin_dif,
                        )"""
new_call = """                            pin_ingresado=_pin_dif,
                            id_tx_k=(_parts[5].split(":", 1)[1].strip() if len(_parts) >= 6 and ":" in _parts[5] else ""),
                        )"""
assert old_call in s, "NO_CALL"
s = s.replace(old_call, new_call, 1)

p.write_text(s, encoding="utf-8")
py_compile.compile(str(p), doraise=True)
print("AUT_TX_OK")