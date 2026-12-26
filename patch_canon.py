import pathlib,re
p=pathlib.Path("TomaFisicaApp_V9_14_D.py")
s=p.read_text(encoding="utf-8")
s=re.sub(r""CONTABIKLIZADO"\s*:\s*"CONTABILIZADO",\s*\r?\n","",s)
repl=lambda m:"def _limpiar_token(val):\n    s = re.sub(r"\\s+", " ", str(val or "").strip().upper())\n    return s.replace("CONTABILIKZADO", "CONTABILIZADO")"
s=re.sub(r"def _limpiar_token\(val\):\s*\r?\n\s*return re\.sub\(r"\\\\s\+", " ", str\(val or ""\)\.strip\(\)\.upper\(\)\)",repl,s)
p.write_text(s,encoding="utf-8")
print("OK_PARCHE")
