import py_compile

p = "streamlit_app.py"
s = open(p, encoding="utf-8").read()

objetivo = (
    '    sel_combo = st.selectbox("Catálogo Teórico (Priorizado ABCXYZ):", opts, key=f"cb_{bod_norm}_{cap_v}")\n'
    '    pre_sku = norm_mayus_limpio(sel_combo.split(" [")[0].split(" | ")[0]) if sel_combo != "-- SELECCIONE O ESCANEE SKU --" else ""'
)

reemplazo = (
    '    sel_combo = st.selectbox("Catálogo Teórico (Priorizado ABCXYZ):", opts, key=f"cb_{bod_norm}_{cap_v}")\n'
    '    pre_sku = norm_mayus_limpio(sel_combo.split(" [")[0].split(" | ")[0]) if sel_combo != "-- SELECCIONE O ESCANEE SKU --" else ""\n'
    '    _cb_prev_k = f"_last_cb_{bod_norm}_{cap_v}"\n'
    '    _sku_inp_k = f"sku_{bod_norm}_{cap_v}"\n'
    '    if st.session_state.get(_cb_prev_k) != sel_combo:\n'
    '        st.session_state[_cb_prev_k] = sel_combo\n'
    '        if pre_sku:\n'
    '            st.session_state[_sku_inp_k] = pre_sku'
)

assert objetivo in s, "No se encontró el bloque sel_combo / pre_sku"
out = s.replace(objetivo, reemplazo, 1)
open(p, "w", encoding="utf-8").write(out)
py_compile.compile(p, doraise=True)
print("PARCHE_SYNC_SKU_OK | LINEAS:", len(out.splitlines()))