import pathlib

p = pathlib.Path(r"C:\Users\hp\TomaFisica_Oficial_GitHub\V9.13_dev\TomaFisicaApp_V9.13_dev.py")
s = p.read_text(encoding="utf-8", errors="ignore")
idx = s.find("if not _cuar_df.empty:")
assert idx != -1, "NO_CUAR"
end_sel = s.find('if st.button("Autorizar Diferencia Seleccionada"', idx)
assert end_sel != -1, "NO_BTN"
bloque = """if not _cuar_df.empty:
                st.markdown("#### Autorizacion de Diferencias (Sobrantes y Faltantes)")
                _c1, _c2, _c3 = st.columns(3)
                _umb_q = _c1.number_input("Umbral mínimo (unidades):", min_value=0.0, value=5.0, step=1.0, key="umb_dif_q")
                _umb_usd = _c2.number_input("Umbral mínimo (USD):", min_value=0.0, value=100.0, step=10.0, key="umb_dif_usd")
                _modo_umb = _c3.selectbox("Criterio umbral:", ["O (Q o USD)", "Y (Q y USD)"], key="modo_umb_dif")
                _q_abs = _cuar_df["DIFERENCIA"].apply(lambda x: abs(num_es(x, max_abs=1e12)))
                _usd_abs = _cuar_df["COSTO DIF"].apply(lambda x: abs(num_es(x, max_abs=1e12))) if "COSTO DIF" in _cuar_df.columns else pd.Series(0.0, index=_cuar_df.index)
                _mask_sig = (_q_abs >= _umb_q) & (_usd_abs >= _umb_usd) if _modo_umb.startswith("Y") else ((_q_abs >= _umb_q) | (_usd_abs >= _umb_usd))
                _cuar_sig = _cuar_df[_mask_sig]
                st.caption(f"Significativas: {len(_cuar_sig)} | Menores ocultas: {len(_cuar_df) - len(_cuar_sig)}")
                if _cuar_sig.empty:
                    st.info("No hay diferencias que superen el umbral configurado.")
                    _opts_cuar = []
                else:
                    _opts_cuar = list(dict.fromkeys([f"{str(r.get('Periodo','')).strip()} | {norm_bod(r.get('Bodega',''))} | {norm_mayus_limpio(r.get('COD_SKU',''))} | Teo:{num_es(r.get('QSA_Teorico',0))} | Dif:{num_es(r.get('DIFERENCIA',0))} | TX:{str(r.get('ID_Tx','')).strip()}" for _, r in _cuar_sig.iterrows()]))
                _sel_cuar = st.selectbox("Seleccionar SKU con diferencia significativa:", _opts_cuar, key="sel_cuar_admin") if _opts_cuar else None
                _chk_aud = st.checkbox("Auditoría física/documental verificada", key="chk_aud_cuar")
                _pin_dif = st.text_input("PIN Autorización Diferencia (4 dígitos):", type="password", max_chars=4, key="pin_dif_cuar_in").strip()
                """
s = s[:idx] + bloque + s[end_sel:]
s = s.replace('if st.button("Autorizar Diferencia Seleccionada", key="btn_aut_cuar"):', 'if st.button("Autorizar Diferencia Seleccionada", key="btn_aut_cuar", disabled=not (_opts_cuar and _chk_aud)):', 1)
p.write_text(s, encoding="utf-8")
print("UI_PARCHE_OK")