import pathlib,py_compile
f=pathlib.Path(r"C:\Users\hp\TomaFisica_Oficial_GitHub\V9.13_dev\TomaFisicaApp_V9.13_dev.py")
s=f.read_text(encoding="utf-8",errors="ignore")
old="st.caption("Login custodios: "+", ".join(f"{k}[{v.get('bodega','-')}]" for k,v in list(_hl_d.items())[-5:])) if _hl_d else st.caption("Sin huella login")"
new="st.caption("\\n".join(f"{chr(128994) if (datetime.now()-datetime.strptime(v.get('ultimo_login','2000-01-01 00:00:00'),'%Y-%m-%d %H:%M:%S')).total_seconds()<=900 else chr(9898)} [{v.get('bodega','-')}] {k}" for k,v in list(_hl_d.items())[-5:])) if _hl_d else st.caption("Sin huella login")"
assert old in s,"NO_MATCH"
f.write_text(s.replace(old,new,1),encoding="utf-8")
py_compile.compile(str(f),doraise=True)
print("SIDEBAR_ONLINE_OK")
