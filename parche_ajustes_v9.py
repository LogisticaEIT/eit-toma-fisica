import py_compile
import re

p = "streamlit_app.py"
s = open(p, encoding="utf-8").read()

# 1. agregar_etiqueta_cola + render_hoja_a4_etiquetas con PROVEEDOR//BODEGA
viejo_etq = '''def agregar_etiqueta_cola(sku, desc="", bod="", ubic="", usuario_lbl="", copias=1):
    sku_n = norm_mayus_limpio(sku)
    if not sku_n:
        return
    n_cop = max(1, min(int(copias or 1), 60))
    st.session_state.setdefault("cola_etiquetas", [])
    fecha_hoy = date.today().strftime("%Y-%m-%d")
    login_corto = str(usuario_lbl or st.session_state.get("usr_act", "")).split("@")[0].upper()[:14]
    for _ in range(n_cop):
        st.session_state["cola_etiquetas"].append({
            "COD_SKU": sku_n,
            "DESCRIPCION": norm_mayus_limpio(desc)[:42],
            "FECHA_LOGIN": f"{fecha_hoy} | {login_corto}".strip(" |"),
            "BODEGA": norm_bod(bod),
            "UBICACION": norm_mayus_limpio(ubic),
        })


def render_hoja_a4_etiquetas(cola, cod_label="LBL-EIT-A4", ancho_mm=58, alto_mm=25):
    if not cola:
        st.info("Aún no hay etiquetas marcadas en la cola.")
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
            s_bod = html.escape(norm_bod(it.get("BODEGA", "")))
            svg_bar = generar_svg_code128(s_sku, alto_px=44)
            celdas.append(
                f'<div class="notranslate" translate="no" style="position:relative;width:{ancho_mm}mm;height:{alto_mm}mm;'
                f'border:1px dashed #64748B;box-sizing:border-box;padding:0.8mm 1.5mm;display:flex;flex-direction:column;'
                f'justify-content:space-between;align-items:center;text-align:center;background:#FFFFFF;overflow:hidden;">'
                f'<div style="width:100%;font-size:5.8pt;font-weight:700;color:#0F172A;line-height:1.0;'
                f'white-space:nowrap;overflow:hidden;text-overflow:ellipsis;text-align:center;">{s_desc}</div>'
                f'<div style="width:100%;display:flex;justify-content:center;align-items:center;background:#FFFFFF;">{svg_bar}</div>'
                f'<div style="position:relative;width:100%;display:flex;justify-content:center;align-items:center;">'
                f'<span style="position:absolute;left:0;bottom:0;font-size:7.8pt;font-weight:900;color:#000000;line-height:1.0;">{s_bod}</span>'
                f'<span style="font-size:8.8pt;font-weight:900;letter-spacing:0.6px;color:#000000;'
                f'line-height:1.0;text-align:center;font-family:Arial,Helvetica,sans-serif;">{html.escape(s_sku)}</span>'
                f'</div>'
                f'</div>'
            )'''

nuevo_etq = '''def agregar_etiqueta_cola(sku, desc="", bod="", ubic="", usuario_lbl="", copias=1, prov=""):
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
        st.info("Aún no hay etiquetas marcadas en la cola.")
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
            )'''

assert viejo_etq in s, "No se encontró viejo_etq"
s = s.replace(viejo_etq, nuevo_etq, 1)

# 2. Colores de letras en gráficos SVG
viejo_svg = '''        elems.append(f'<text x="10" y="{y + 24}" font-size="16" font-weight="800" fill="#0F172A">{lbl}</text>')
        elems.append(f'<rect x="{left_w}" y="{y + 4}" width="{wa}" height="17" rx="4" fill="{color_a}"/>')
        elems.append(f'<text x="{left_w + wa + 10}" y="{y + 18}" font-size="15" font-weight="800" fill="#0F172A">{html.escape(fa)}</text>')
        elems.append(f'<rect x="{left_w}" y="{y + 25}" width="{wb}" height="17" rx="4" fill="{color_b}"/>')
        elems.append(f'<text x="{left_w + wb + 10}" y="{y + 39}" font-size="15" font-weight="700" fill="#1E293B">{html.escape(fb)}</text>')'''

nuevo_svg = '''        elems.append(f'<text x="10" y="{y + 24}" font-size="16" font-weight="800" fill="#111827">{lbl}</text>')
        elems.append(f'<rect x="{left_w}" y="{y + 4}" width="{wa}" height="17" rx="4" fill="{color_a}"/>')
        elems.append(f'<text x="{left_w + wa + 10}" y="{y + 18}" font-size="15" font-weight="800" fill="#065F46">{html.escape(fa)}</text>')
        elems.append(f'<rect x="{left_w}" y="{y + 25}" width="{wb}" height="17" rx="4" fill="{color_b}"/>')
        elems.append(f'<text x="{left_w + wb + 10}" y="{y + 39}" font-size="15" font-weight="800" fill="#1E3A8A">{html.escape(fb)}</text>')'''

assert viejo_svg in s, "No se encontró viejo_svg"
s = s.replace(viejo_svg, nuevo_svg, 1)

viejo_svg_s = '''        elems.append(f'<text x="10" y="{y + 22}" font-size="15.5" font-weight="800" fill="#0F172A">{lbl}</text>')
        elems.append(f'<rect x="{left_w}" y="{y + 6}" width="{w}" height="22" rx="4" fill="{col_b}"/>')
        elems.append(f'<text x="{left_w + w + 10}" y="{y + 22}" font-size="15" font-weight="800" fill="#0F172A">{html.escape(fv)}</text>')'''

nuevo_svg_s = '''        col_txt = "#991B1B" if v < 0 else "#065F46"
        elems.append(f'<text x="10" y="{y + 22}" font-size="15.5" font-weight="800" fill="#111827">{lbl}</text>')
        elems.append(f'<rect x="{left_w}" y="{y + 6}" width="{w}" height="22" rx="4" fill="{col_b}"/>')
        elems.append(f'<text x="{left_w + w + 10}" y="{y + 22}" font-size="15" font-weight="800" fill="{col_txt}">{html.escape(fv)}</text>')'''

assert viejo_svg_s in s, "No se encontró viejo_svg_s"
s = s.replace(viejo_svg_s, nuevo_svg_s, 1)

# 3. st_teo y st_nac + color de tarjeta del SKU
viejo_teo = '''        encontrado_nac = False
        if len(nac_rows) > 1:
            for row in nac_rows[1:]:
                if row and row[0] and norm_mayus_limpio(row[0]) == cod_sku:
                    encontrado_nac = True
                    st_nac = num_es(row[IDX_TOTAL_NAC], max_abs=1e12) if IDX_TOTAL_NAC < len(row) else 0.0
                    st_teo = num_es(row[idx_b], max_abs=1e12) if (idx_b < len(row) and sku_habilitado_movimiento(row, muestreo=muestreo)) else 0.0
                    c_unit_vista = obtener_costo_nac_col_w(row)
                    break
        if not encontrado_nac and (bod_norm, cod_sku) in teo_bod_sku_hist:
            st_teo = float(teo_bod_sku_hist[(bod_norm, cod_sku)])'''

nuevo_teo = '''        encontrado_nac = False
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
            )'''

assert viejo_teo in s, "No se encontró viejo_teo"
s = s.replace(viejo_teo, nuevo_teo, 1)

viejo_card = '''        st.markdown(
            f'<div class="notranslate" translate="no" style="background:#EFF6FF;border:1px solid #93C5FD;border-radius:8px;padding:10px 14px;margin-bottom:10px;font-size:14px;line-height:1.5;">'
            f'{linea_1}<br>{linea_2}'
            f'</div>','''

nuevo_card = '''        st.markdown(
            f'<div class="notranslate" translate="no" style="background:#FEF9C3;color:#111827;border:1px solid #CA8A04;border-radius:8px;padding:10px 14px;margin-bottom:10px;font-size:14px;line-height:1.5;">'
            f'{linea_1}<br>{linea_2}'
            f'</div>','''

assert viejo_card in s, "No se encontró viejo_card"
s = s.replace(viejo_card, nuevo_card, 1)

# 4. Pasar proveedor al agregar etiquetas
s = s.replace(
    'agregar_etiqueta_cola(sku_etq_man, desc_m, bod_norm, "", usuario_lbl=usuario, copias=cop_etq_man)',
    'prov_m = dict_maestro.get(sku_etq_man, {}).get("PROVEEDOR") or dict_maestro.get(sku_etq_man, {}).get("COD_PROV") or ""\n        agregar_etiqueta_cola(sku_etq_man, desc_m, bod_norm, "", usuario_lbl=usuario, copias=cop_etq_man, prov=prov_m)',
    1,
)
s = s.replace(
    'agregar_etiqueta_cola(s_item, d_s, bod_norm, "", usuario_lbl=usuario, copias=1)',
    'prv_s = dict_maestro.get(s_item, {}).get("PROVEEDOR") or dict_maestro.get(s_item, {}).get("COD_PROV") or ""\n                    agregar_etiqueta_cola(s_item, d_s, bod_norm, "", usuario_lbl=usuario, copias=1, prov=prv_s)',
    1,
)

open(p, "w", encoding="utf-8").write(s)
py_compile.compile(p, doraise=True)
print("PARCHE_AJUSTES_V9_OK | LINEAS:", len(s.splitlines()))