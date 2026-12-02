import py_compile

p = "streamlit_app.py"
s = open(p, encoding="utf-8").read()

viejo_ya_aud = '''    ya_aud = {
        norm_mayus_limpio(r.get("COD_SKU", ""))
        for r in regs_respaldo_all
        if str(r.get("Periodo", "")).strip() == periodo_act and norm_bod(r.get("Bodega", "")) == bod_norm and es_computable_en_consolidado(r) and str(r.get("ESTADO", "")).strip().upper() == "CUADRADO (OK)"
    }'''

nuevo_ya_aud = '''    ya_aud = {
        norm_mayus_limpio(r.get("COD_SKU", ""))
        for r in regs_respaldo_all
        if str(r.get("Periodo", "")).strip() == periodo_act and norm_bod(r.get("Bodega", "")) == bod_norm and es_computable_en_consolidado(r)
    }'''

assert viejo_ya_aud in s, "No se encontró viejo_ya_aud"
s = s.replace(viejo_ya_aud, nuevo_ya_aud, 1)

viejo_saldos = '''        m1, m2 = st.columns(2)
        m1.markdown(f'<div class="saldo-box notranslate" translate="no"><span class="saldo-lbl">QSA_Teorico ({bod_norm})</span><span class="saldo-val">{fmt_miles_comas(st_teo, 0 if float(st_teo).is_integer() else 2)}</span></div>', unsafe_allow_html=True)
        m2.markdown(f'<div class="saldo-box notranslate" translate="no"><span class="saldo-lbl">Nacional</span><span class="saldo-val">{fmt_miles_comas(st_nac, 0 if float(st_nac).is_integer() else 2)}</span></div>', unsafe_allow_html=True)'''

nuevo_saldos = '''        val_teo_fmt = fmt_miles_comas(st_teo, 0 if float(st_teo).is_integer() else 2)
        val_nac_fmt = fmt_miles_comas(st_nac, 0 if float(st_nac).is_integer() else 2)
        estilo_celeste = (
            "background:#E0F2FE;color:#0F172A;border:1px solid #38BDF8;"
            "border-radius:8px;padding:10px 14px;display:flex;align-items:baseline;gap:8px;"
        )
        m1, m2 = st.columns(2)
        m1.markdown(
            f'<div class="notranslate" translate="no" style="{estilo_celeste}">'
            f'<span style="font-size:14px;font-weight:700;color:#0369A1;">QSA_Teorico ({html.escape(bod_norm)}):</span>'
            f'<span style="font-size:21px;font-weight:900;color:#0F172A;">{html.escape(val_teo_fmt)}</span>'
            f'</div>',
            unsafe_allow_html=True,
        )
        m2.markdown(
            f'<div class="notranslate" translate="no" style="{estilo_celeste}">'
            f'<span style="font-size:14px;font-weight:700;color:#0369A1;">Nacional:</span>'
            f'<span style="font-size:21px;font-weight:900;color:#0F172A;">{html.escape(val_nac_fmt)}</span>'
            f'</div>',
            unsafe_allow_html=True,
        )'''

assert viejo_saldos in s, "No se encontró viejo_saldos"
s = s.replace(viejo_saldos, nuevo_saldos, 1)

open(p, "w", encoding="utf-8").write(s)
py_compile.compile(p, doraise=True)
print("PARCHE_YA_AUD_CELESTE_OK | LINEAS:", len(s.splitlines()))