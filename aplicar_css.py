import py_compile
import re

p = "streamlit_app.py"
s = open(p, encoding="utf-8").read()

s = re.sub(
    r'st\.markdown\(\s*"""<style>.*?</style>\s*""",\s*unsafe_allow_html=True\s*\),?\s*',
    "",
    s,
    flags=re.S,
)
s = re.sub(
    r"st\.markdown\(\s*'<style>.*?</style>',\s*unsafe_allow_html=True\s*\),?\s*",
    "",
    s,
    flags=re.S,
)
s = re.sub(r"<style>.*?</style>", "", s, flags=re.S)

css = """<style>
html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"], .main, .block-container, [data-testid="stHeader"] {
    background-color: #0b1120 !important;
    color: #f8fafc !important;
}
[data-testid="stSidebar"], [data-testid="stSidebar"] > div {
    background-color: #111827 !important;
    border-right: 1px solid #1e293b !important;
}
[data-testid="stExpander"], [data-testid="stExpander"] details, [data-testid="stExpander"] summary, [data-testid="stExpander"] summary *, [data-testid="stExpanderDetails"] {
    background-color: #1e293b !important;
    color: #f8fafc !important;
}
[data-testid="stSidebar"] label, [data-testid="stSidebar"] p, [data-testid="stSidebar"] span, [data-testid="stSidebar"] div,
.stApp label, .stApp p, .stApp span, .stApp h1, .stApp h2, .stApp h3, [data-testid="stWidgetLabel"] *, .stTabs button {
    color: #f8fafc !important;
    opacity: 1 !important;
}
[data-testid="stDateInput"] input, [data-testid="stDateInput"] div, [data-testid="stDateInput"] span {
    background-color: #1e293b !important;
    color: #ffffff !important;
    border-color: #475569 !important;
    opacity: 1 !important;
    font-weight: 700 !important;
}
.stApp input, .stApp textarea, [data-baseweb="select"] > div, [data-baseweb="input"] > div {
    background-color: #fef3c7 !important;
    color: #0f172a !important;
    border: 1.5px solid #d97706 !important;
    font-weight: 700 !important;
}
[data-baseweb="select"] * { color: #0f172a !important; }
[data-testid="stSidebar"] [data-baseweb="select"] > div {
    background-color: #1e293b !important;
    color: #fef3c7 !important;
    border-color: #f59e0b !important;
}
[data-testid="stSidebar"] [data-baseweb="select"] * { color: #fef3c7 !important; }
::placeholder { color: #475569 !important; opacity: 1 !important; }
[data-testid="stAlert"], [data-testid="stNotification"] {
    background-color: rgba(234, 179, 8, 0.16) !important;
    border: 1px solid #eab308 !important;
    color: #fef08a !important;
}
[data-testid="stAlert"] *, [data-testid="stNotification"] * { color: #fef08a !important; opacity: 1 !important; }
.stButton > button, .stDownloadButton > button, button[kind="primary"], button[kind="secondary"] {
    background: linear-gradient(135deg, #ea580c 0%, #f97316 100%) !important;
    color: #ffffff !important;
    border: 1px solid #fb923c !important;
    font-weight: 700 !important;
    opacity: 1 !important;
    -webkit-text-fill-color: #ffffff !important;
}
.stButton > button *, .stDownloadButton > button *, button[kind="primary"] *, button[kind="secondary"] * {
    color: #ffffff !important;
    opacity: 1 !important;
    -webkit-text-fill-color: #ffffff !important;
}
.main-title {
    background: #111827 !important;
    color: #ffffff !important;
    padding: 14px 18px;
    border-radius: 10px;
    font-size: 20px !important;
    font-weight: 800;
    border-bottom: 4px solid #f97316;
    margin-bottom: 8px;
}
.card-box, .chart-card {
    background: #111827 !important;
    border: 1px solid #334155 !important;
    border-radius: 10px;
    padding: 14px;
    margin-bottom: 12px;
    color: #f8fafc !important;
}
table.tf-table { width: 100%; border-collapse: collapse; background: #111827 !important; }
table.tf-table thead th {
    background-color: #0f172a !important;
    color: #ffffff !important;
    padding: 8px 10px !important;
    border: 1px solid #334155 !important;
}
table.tf-table tbody td {
    padding: 7px 10px !important;
    border: 1px solid #334155 !important;
    color: #f8fafc !important;
    background-color: #162033 !important;
}
</style>"""

anchor = "st.set_page_config("
i = s.find(anchor)
j = s.find(")", i) + 1 if i != -1 else -1
out = (
    (s[:j] + f"\nst.markdown({css!r}, unsafe_allow_html=True)\n" + s[j:])
    if j > 0
    else (s + f"\nst.markdown({css!r}, unsafe_allow_html=True)\n")
)

open(p, "w", encoding="utf-8").write(out)
py_compile.compile(p, doraise=True)
print("CSS_UNICO_OK | STYLES:", out.count("<style>"), "| LINEAS:", len(out.splitlines()))