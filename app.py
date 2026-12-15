import importlib
import inspect
import io
import os
import re
import time
import docx
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from google import genai
from google.genai import types
import openpyxl
import pypdf
import streamlit as st

from cneb_datos import CNEB_PRIMARIA, obtener_ciclo_primaria
import prompts_ef

CAPACIDADES_CNEB = {
    "Se desenvuelve de manera autónoma a través de su motricidad": [
        "Comprende su cuerpo.",
        "Se expresa corporalmente."
    ],
    "Asume una vida saludable": [
        "Comprende las relaciones entre la actividad física, alimentación, postura e higiene personal y del ambiente, y la salud.",
        "Incorpora prácticas que mejoran su calidad de vida."
    ],
    "Interactúa a través de sus habilidades sociomotrices": [
        "Se relaciona utilizando sus habilidades sociomotrices.",
        "Crea y aplica estrategias y tácticas de juego."
    ]
}

ENFOQUES_TRANSVERSALES_CNEB = [
    "Enfoque Inclusivo o de Atención a la Diversidad",
    "Enfoque de Derechos",
    "Enfoque Intercultural",
    "Enfoque Igualdad de Género",
    "Enfoque Ambiental",
    "Enfoque Orientación al Bien Común",
    "Enfoque Búsqueda de la Excelencia"
]

GRADOS_OPCIONES = [
    "1er Grado", "2do Grado", "3er Grado",
    "4to Grado", "5to Grado", "6to Grado"
]
SECCIONES_OPCIONES = ["A", "B", "C", "D", "E", "Única"]
TODAS_LAS_AULAS = [f"{g} {s}" for g in GRADOS_OPCIONES for s in SECCIONES_OPCIONES]


def llamar_funcion_segura(fn, kwargs_dict: dict) -> str:
    params_validos = inspect.signature(fn).parameters
    kwargs_filtrados = {k: v for k, v in kwargs_dict.items() if k in params_validos}
    return fn(**kwargs_filtrados)


def normalizar_grado_cneb(grado_str: str) -> str:
    if "1" in grado_str:
        return "1° de Primaria"
    if "2" in grado_str:
        return "2° de Primaria"
    if "3" in grado_str:
        return "3° de Primaria"
    if "4" in grado_str:
        return "4° de Primaria"
    if "5" in grado_str:
        return "5° de Primaria"
    if "6" in grado_str:
        return "6° de Primaria"
    return "2° de Primaria"


def detectar_aula_desde_texto(texto: str) -> str:
    if not texto:
        return "1er Grado A"
    t = texto.upper()
    for k, v in {"Á": "A", "É": "E", "Í": "I", "Ó": "O", "Ú": "U"}.items():
        t = t.replace(k, v)
    t = re.sub(r'[_\-\./]+', ' ', t)

    grado_detectado = None
    patrones_grado = [
        ("1er Grado", r'\b(1RO|1ER|1ERO|PRIMERO|1°|1º|1)\b|(?<!\d)1(?=[°º]?[A-E]\b)'),
        ("2do Grado", r'\b(2DO|SEGUNDO|2°|2º|2)\b|(?<!\d)2(?=[°º]?[A-E]\b)'),
        ("3er Grado", r'\b(3RO|3ER|3ERO|TERCERO|3°|3º|3)\b|(?<!\d)3(?=[°º]?[A-E]\b)'),
        ("4to Grado", r'\b(4TO|CUARTO|4°|4º|4)\b|(?<!\d)4(?=[°º]?[A-E]\b)'),
        ("5to Grado", r'\b(5TO|QUINTO|5°|5º|5)\b|(?<!\d)5(?=[°º]?[A-E]\b)'),
        ("6to Grado", r'\b(6TO|SEXTO|6°|6º|6)\b|(?<!\d)6(?=[°º]?[A-E]\b)'),
    ]
    for nombre_g, pat in patrones_grado:
        if re.search(pat, t):
            grado_detectado = nombre_g
            break

    seccion_detectada = None
    if re.search(r'\bUNIC[OA]\b', t):
        seccion_detectada = "Única"
    else:
        m_sec = re.search(r'\b(?:SECCION|SEC)\s*[:\-]?\s*([A-E])\b', t)
        if not m_sec:
            m_sec = re.search(r'(?<!\d)[1-6]\s*(?:RO|DO|TO|ER|ERO)?\s*[°º]?\s*(?:GRADO\s*)?([A-E])\b', t)
        if not m_sec:
            m_sec = re.search(r'\b([B-E])\b', t)
        if not m_sec:
            m_sec = re.search(r'\b(A)\b\s*$', t)
        if m_sec:
            seccion_detectada = m_sec.group(1)

    if grado_detectado and seccion_detectada:
        return f"{grado_detectado} {seccion_detectada}"
    if grado_detectado:
        return f"{grado_detectado} A"
    return "1er Grado A"


def extraer_texto_docx(archivo_subido) -> str:
    """Lee párrafos y tablas en el orden exacto en que aparecen en el documento Word."""
    try:
        if hasattr(archivo_subido, "seek"):
            archivo_subido.seek(0)
        data = archivo_subido.read()
        if not data:
            return ""
        doc = docx.Document(io.BytesIO(data))
        mapa_p = {p._p: p for p in doc.paragraphs}
        mapa_t = {t._tbl: t for t in doc.tables}
        contenido = []
        for child in doc.element.body:
            if child in mapa_p:
                txt = mapa_p[child].text.strip()
                if txt:
                    contenido.append(txt)
            elif child in mapa_t:
                for fila in mapa_t[child].rows:
                    celdas = [c.text.strip().replace("\n", " ") for c in fila.cells]
                    contenido.append(" | ".join(celdas))
        return "\n".join(contenido)
    except Exception:
        return ""


def extraer_texto_pdf(archivo_subido, max_paginas=20) -> str:
    try:
        if hasattr(archivo_subido, "seek"):
            archivo_subido.seek(0)
        data = archivo_subido.read()
        if not data:
            return ""
        stream = io.BytesIO(data)
        reader = pypdf.PdfReader(stream, strict=False)
        if reader.is_encrypted:
            try:
                reader.decrypt("")
            except Exception:
                return ""
        texto = []
        for page in reader.pages[:max_paginas]:
            try:
                t = page.extract_text()
                if t:
                    texto.append(t)
            except Exception:
                continue
        return "\n".join(texto)
    except Exception:
        return ""


def extraer_sesion_de_unidad(texto_unidad: str, num_doc: str) -> str:
    """Extrae exactamente los bloques y filas de tabla correspondientes a la Sesión N.° X."""
    if not texto_unidad.strip():
        return ""
    m_num = re.search(r'\d+', str(num_doc))
    if not m_num:
        return ""
    n_int = int(m_num.group(0))

    fragmentos = []

    pat_inicio = re.compile(
        rf'(?im)^[📌➤•\-\#\s\*]*(?:SESI[ÓO]N(?:\s+DE\s+APRENDIZAJE)?|ACTIVIDAD)\s*(?:N\.?[°º]?|#)?\s*0?{n_int}\b.*$'
    )
    pat_siguiente = re.compile(
        r'(?im)^[📌➤•\-\#\s\*]*(?:(?:SESI[ÓO]N(?:\s+DE\s+APRENDIZAJE)?|ACTIVIDAD)\s*(?:N\.?[°º]?|#)?\s*\d+\b|(?:V|VI|VII|VIII|IX|X)\.\s+[A-ZÁÉÍÓÚÑ])'
    )

    for match in pat_inicio.finditer(texto_unidad):
        start_pos = match.start()
        next_match = pat_siguiente.search(texto_unidad, pos=match.end() + 1)
        end_pos = next_match.start() if next_match else min(len(texto_unidad), start_pos + 2500)
        bloque = texto_unidad[start_pos:end_pos].strip()
        if bloque and bloque not in fragmentos:
            fragmentos.append(bloque[:2500])

    pat_celda = re.compile(
        rf'(?i)^(?:SESI[ÓO]N\s*(?:N\.?[°º]?)?\s*|ACTIVIDAD\s*(?:N\.?[°º]?)?\s*|S\s*)?0?{n_int}(?!\s*(?:er|do|to|°|º)\s*grado)(?:\b|:|\s*-|\s*\()'
    )
    filas_encontradas = []
    for linea in texto_unidad.splitlines():
        if "|" in linea:
            celdas = [c.strip() for c in linea.split("|") if c.strip()]
            if any(pat_celda.search(celda) for celda in celdas[:2]):
                if linea.strip() not in filas_encontradas:
                    filas_encontradas.append(linea.strip())

    if filas_encontradas:
        fragmentos.append("FILAS ENCONTRADAS EN TABLAS:\n" + "\n".join(filas_encontradas))

    return "\n\n".join(fragmentos).strip()


def leer_biblioteca_local(carpeta="biblioteca_ef", max_paginas_por_libro=10) -> str:
    if not os.path.exists(carpeta):
        return ""
    fragmentos = []
    for nombre in os.listdir(carpeta):
        if nombre.lower().endswith(".pdf"):
            ruta = os.path.join(carpeta, nombre)
            try:
                with open(ruta, "rb") as f:
                    txt = extraer_texto_pdf(f, max_paginas=max_paginas_por_libro)
                    if txt.strip():
                        fragmentos.append(f"--- LIBRO DE BIBLIOTECA ({nombre}) ---\n{txt[:4500]}")
            except Exception:
                pass
    return "\n\n".join(fragmentos)


def obtener_hojas_excel(archivo_excel) -> list:
    try:
        if hasattr(archivo_excel, "seek"):
            archivo_excel.seek(0)
        data = archivo_excel.read()
        if not data:
            return []
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        hojas = wb.sheetnames
        wb.close()
        return hojas
    except Exception:
        return []


def extraer_nomina_excel_con_cabecera(archivo_excel, sheet_name=None) -> tuple:
    try:
        if hasattr(archivo_excel, "seek"):
            archivo_excel.seek(0)
        data = archivo_excel.read()
        if not data:
            return "", ""
        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
        sheet = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active
        estudiantes = []
        cabecera_filas = []
        idx = 1
        palabras_ignorar = [
            "APELLIDOS", "NOMBRES", "N°", "ORDEN", "GRADO",
            "LISTA", "SECCION", "SECCIÓN", "ESTUDIANTE",
            "NOMINA", "NÓMINA", "MATRICULA", "MATRÍCULA",
            "MINISTERIO DE EDUCACION", "MINISTERIO DE EDUCACIÓN",
            "INSTITUCION EDUCATIVA", "INSTITUCIÓN EDUCATIVA",
            "CODIGO MODULAR", "CÓDIGO MODULAR", "AÑO ESCOLAR",
            "NIVEL", "TURNO", "UGEL", "TOTAL DE"
        ]
        for row_idx, row in enumerate(sheet.iter_rows(values_only=True)):
            fila_txt = [str(c).strip() for c in row if c is not None and str(c).strip() != ""]
            if fila_txt:
                if row_idx < 10:
                    cabecera_filas.append(" ".join(fila_txt))
                posibles_nombres = [x for x in fila_txt if not x.isdigit() and len(x) > 3]
                if posibles_nombres:
                    nombre_completo = " ".join(posibles_nombres)
                    if not any(k in nombre_completo.upper() for k in palabras_ignorar):
                        estudiantes.append(f"{idx}. {nombre_completo}")
                        idx += 1
        wb.close()
        return "\n".join(estudiantes), " ".join(cabecera_filas)
    except Exception:
        return "", ""


st.set_page_config(
    page_title="PlanificaEF Primaria - Plataforma de Educación Física",
    page_icon="⚽",
    layout="wide"
)

st.markdown('''
<style>
    @import url('https://fonts.googleapis.com/css2?family=Outfit:wght@600;700;800&family=Playfair+Display:wght@700;800&family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    header, footer, [data-testid="stHeader"], [data-testid="stDecoration"], 
    [data-testid="stStatusWidget"], [data-testid="stViewerBadge"], 
    [data-testid="manage-app-button"], .stAppDeployButton, .viewerBadge_container__1613n {
        display: none !important;
        visibility: hidden !important;
        opacity: 0 !important;
    }

    /* Proteger siempre la fuente de íconos Material de Streamlit para evitar textos superpuestos */
    [data-testid="stIconMaterial"],
    .material-symbols-rounded,
    .material-icons {
        font-family: 'Material Symbols Rounded', 'Material Icons' !important;
    }

    html, body, [data-testid="stAppViewContainer"], .stApp, [data-testid="stMain"] {
        background: linear-gradient(180deg, #F4F7FC 0%, #EEF2FF 100%) !important;
        color: #0F172A !important;
        font-family: 'Plus Jakarta Sans', sans-serif !important;
    }
    .block-container {
        padding-top: 1.2rem !important;
        padding-bottom: 1.8rem !important;
        max-width: 1220px !important;
    }

    .hero-card {
        background: linear-gradient(135deg, #1E1B4B 0%, #1E3A8A 55%, #0F766E 100%);
        padding: 1.6rem 2rem;
        border-radius: 18px;
        box-shadow: 0 12px 32px rgba(30, 58, 138, 0.22);
        margin-bottom: 1.4rem;
        border: 1px solid rgba(255, 255, 255, 0.18);
        text-align: center;
    }
    .main-header {
        font-family: 'Playfair Display', Georgia, serif !important;
        font-size: 2.35rem;
        color: #FFFFFF !important;
        font-weight: 800;
        letter-spacing: 0.4px;
        margin-bottom: 0.35rem;
        text-shadow: 0 2px 10px rgba(0, 0, 0, 0.25);
    }
    .sub-header {
        font-family: 'Outfit', sans-serif !important;
        font-size: 1.02rem;
        color: #E0E7FF !important;
        font-weight: 600;
        letter-spacing: 0.3px;
        margin: 0;
    }

    [data-testid="stMain"] h1,
    [data-testid="stMain"] h2,
    [data-testid="stMain"] h3,
    [data-testid="stMain"] h4,
    [data-testid="stMain"] h5 {
        font-family: 'Outfit', sans-serif !important;
        color: #1E1B4B !important;
        letter-spacing: -0.2px;
    }

    [data-testid="stSidebar"], [data-testid="stSidebarContent"] {
        background: linear-gradient(180deg, #EEF2FF 0%, #E0E7FF 100%) !important;
        color: #0F172A !important;
        border-right: 1px solid #C7D2FE !important;
    }
    [data-testid="stSidebar"] h1,
    [data-testid="stSidebar"] h2,
    [data-testid="stSidebar"] h3,
    [data-testid="stSidebar"] label,
    [data-testid="stSidebar"] [data-testid="stWidgetLabel"] p {
        font-family: 'Outfit', sans-serif !important;
        color: #1E1B4B !important;
        font-weight: 700 !important;
    }

    [data-testid="stWidgetLabel"],
    [data-testid="stWidgetLabel"] p,
    [data-testid="stWidgetLabel"] label,
    [data-testid="stCheckbox"] label,
    [data-testid="stCheckbox"] p,
    [data-testid="stSlider"] [data-testid="stTickBarMin"],
    [data-testid="stSlider"] [data-testid="stTickBarMax"],
    [data-testid="stThumbValue"] {
        font-family: 'Plus Jakarta Sans', sans-serif !important;
        color: #0F172A !important;
        font-weight: 700 !important;
    }

    [data-testid="stExpander"] {
        background-color: #FFFFFF !important;
        border: 1.5px solid #C7D2FE !important;
        border-radius: 14px !important;
        box-shadow: 0 4px 16px rgba(30, 58, 138, 0.06) !important;
        margin-bottom: 0.75rem !important;
    }
    [data-testid="stExpander"] details,
    [data-testid="stExpander"] summary {
        background: linear-gradient(90deg, #EEF2FF 0%, #F8FAFC 100%) !important;
        color: #1E1B4B !important;
        border-radius: 12px !important;
        padding: 0.35rem 0.6rem !important;
    }
    [data-testid="stExpander"] summary p {
        font-family: 'Outfit', sans-serif !important;
        color: #1E1B4B !important;
        font-weight: 700 !important;
        font-size: 1.02rem !important;
    }
    [data-testid="stExpander"] summary svg {
        fill: #1E3A8A !important;
        color: #1E3A8A !important;
    }

    [data-testid="stFileUploaderDropzone"] {
        background-color: #F8FAFC !important;
        border: 2px dashed #6366F1 !important;
        border-radius: 12px !important;
        color: #0F172A !important;
    }
    [data-testid="stFileUploaderDropzone"] span,
    [data-testid="stFileUploaderDropzone"] small,
    [data-testid="stFileUploaderDropzone"] div {
        color: #1E293B !important;
        font-family: 'Plus Jakarta Sans', sans-serif !important;
    }
    [data-testid="stFileUploaderDropzone"] svg {
        fill: #4F46E5 !important;
        color: #4F46E5 !important;
    }
    [data-testid="stFileUploaderDropzone"] button {
        background: linear-gradient(135deg, #4F46E5 0%, #2563EB 100%) !important;
        color: #FFFFFF !important;
        border: none !important;
        border-radius: 8px !important;
        font-weight: 700 !important;
        padding: 0.4rem 1rem !important;
    }
    [data-testid="stFileUploaderDropzone"] button * {
        color: #FFFFFF !important;
    }
    [data-testid="stFileUploaderFile"] {
        background-color: #EEF2FF !important;
        border: 1px solid #A5B4FC !important;
        border-radius: 10px !important;
        padding: 6px 10px !important;
    }
    [data-testid="stFileUploaderFile"] * {
        color: #1E1B4B !important;
        font-weight: 600 !important;
    }
    [data-testid="stFileUploaderFile"] svg {
        fill: #4338CA !important;
        color: #4338CA !important;
    }

    .stTextInput input, .stTextArea textarea, .stNumberInput input,
    .stSelectbox [data-baseweb="select"],
    .stMultiSelect [data-baseweb="select"] {
        background-color: #FFFFFF !important;
        color: #0F172A !important;
        border: 1.5px solid #CBD5E1 !important;
        border-radius: 10px !important;
        font-family: 'Plus Jakarta Sans', sans-serif !important;
    }
    .stSelectbox [data-baseweb="select"] *,
    .stMultiSelect [data-baseweb="select"] * {
        color: #0F172A !important;
    }
    [data-baseweb="tag"] {
        background-color: #4F46E5 !important;
        border: 1px solid #4338CA !important;
        border-radius: 8px !important;
    }
    [data-baseweb="tag"] span, [data-baseweb="tag"] svg {
        color: #FFFFFF !important;
        fill: #FFFFFF !important;
        font-weight: 600 !important;
    }
    [data-baseweb="popover"], [role="listbox"], [role="listbox"] li {
        background-color: #FFFFFF !important;
        color: #0F172A !important;
    }
    [data-baseweb="tab"] {
        font-family: 'Outfit', sans-serif !important;
        color: #475569 !important;
        font-weight: 700 !important;
        font-size: 1.02rem !important;
    }
    [data-baseweb="tab"][aria-selected="true"] {
        color: #4F46E5 !important;
    }

    div.stButton > button {
        background: linear-gradient(135deg, #F59E0B 0%, #EA580C 50%, #DC2626 100%) !important;
        border: none !important;
        border-radius: 14px !important;
        padding: 0.85rem 1.6rem !important;
        box-shadow: 0 8px 22px rgba(234, 88, 12, 0.38) !important;
        transition: all 0.25s ease !important;
    }
    div.stButton > button:hover {
        transform: translateY(-2px) !important;
        box-shadow: 0 12px 26px rgba(234, 88, 12, 0.5) !important;
    }
    div.st-key-btn_unidad > button {
        background: linear-gradient(135deg, #8B5CF6 0%, #6D28D9 100%) !important;
        border: 2px solid #7C3AED !important;
        box-shadow: 0 6px 20px rgba(124, 58, 237, 0.35) !important;
    }
    div.st-key-btn_unidad > button:hover {
        box-shadow: 0 10px 26px rgba(124, 58, 237, 0.5) !important;
    }
    div.st-key-btn_proyecto > button {
        background: linear-gradient(135deg, #10B981 0%, #059669 100%) !important;
        border: 2px solid #047857 !important;
        box-shadow: 0 6px 20px rgba(5, 150, 105, 0.35) !important;
    }
    div.st-key-btn_proyecto > button:hover {
        box-shadow: 0 10px 26px rgba(5, 150, 105, 0.5) !important;
    }
    div.st-key-btn_sesion > button {
        background: linear-gradient(135deg, #3B82F6 0%, #1D4ED8 100%) !important;
        border: 2px solid #2563EB !important;
        box-shadow: 0 6px 20px rgba(37, 99, 235, 0.35) !important;
    }
    div.st-key-btn_sesion > button:hover {
        box-shadow: 0 10px 26px rgba(37, 99, 235, 0.5) !important;
    }
    div.st-key-btn_limpiar_listas > button {
        background: linear-gradient(135deg, #EF4444 0%, #B91C1C 100%) !important;
        border: none !important;
        padding: 0.45rem 1rem !important;
        box-shadow: 0 4px 12px rgba(220, 38, 38, 0.3) !important;
    }
    div.stDownloadButton > button {
        background: linear-gradient(135deg, #059669 0%, #0D9488 100%) !important;
        border: none !important;
        border-radius: 14px !important;
        padding: 0.85rem 1.6rem !important;
        box-shadow: 0 8px 22px rgba(5, 150, 105, 0.38) !important;
    }
    div.stButton > button,
    div.stButton > button p,
    div.stDownloadButton > button,
    div.stDownloadButton > button p {
        font-family: 'Outfit', sans-serif !important;
        color: #FFFFFF !important;
        font-weight: 800 !important;
        font-size: 1.04rem !important;
        letter-spacing: 0.2px !important;
        text-shadow: 0 1px 2px rgba(0, 0, 0, 0.35) !important;
    }
</style>
''', unsafe_allow_html=True)

st.markdown('''
<div class="hero-card">
    <div class="main-header">⚽ PlanificaEF — Plataforma de Educación Física</div>
    <p class="sub-header">Sistema Inteligente de Planificación Curricular Especializado en Educación Física Primaria (CNEB - MINEDU Perú)</p>
</div>
''', unsafe_allow_html=True)


def check_password():
    if "password_correct" not in st.session_state:
        st.session_state["password_correct"] = False

    if st.session_state["password_correct"]:
        return True

    st.markdown("---")
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.subheader("🔒 Acceso Restringido")
        pwd_input = st.text_input("Contraseña de acceso:", type="password", key="pwd_input")
        if st.button("Ingresar 🚀"):
            target_pwd = st.secrets.get("APP_PASSWORD", "docente2026ef")
            if pwd_input == target_pwd:
                st.session_state["password_correct"] = True
                st.rerun()
            else:
                st.error("❌ Contraseña incorrecta.")
    return False


if not check_password():
    st.stop()

if 'resultado_md' not in st.session_state:
    st.session_state['resultado_md'] = None
if 'tipo_doc_generado' not in st.session_state:
    st.session_state['tipo_doc_generado'] = None
if 'fname_clean' not in st.session_state:
    st.session_state['fname_clean'] = None
if 'tipo_documento' not in st.session_state:
    st.session_state['tipo_documento'] = "Unidad de Aprendizaje"
if 'listas_cargadas' not in st.session_state:
    st.session_state['listas_cargadas'] = {}
if 'uploader_excel_ver' not in st.session_state:
    st.session_state['uploader_excel_ver'] = 0
if 'modelos_activos_cache' not in st.session_state:
    st.session_state['modelos_activos_cache'] = {}

st.sidebar.title("⚙️ Configuración EF")
if st.sidebar.button("🔒 Cerrar Sesión"):
    st.session_state["password_correct"] = False
    st.rerun()

st.sidebar.markdown("---")
if "GEMINI_API_KEY" in st.secrets and st.secrets["GEMINI_API_KEY"]:
    api_key = st.secrets["GEMINI_API_KEY"]
    st.sidebar.success("🔑 API Key activada.")
else:
    api_key = st.sidebar.text_input("🔑 Google AI Studio API Key:", type="password")

model_choice = st.sidebar.selectbox(
    "Modelo de Gemini:",
    [
        "gemini-4-hydrogen",
        "gemini-3.5-flash-lite",
        "gemini-3.6-flash",
        "gemini-3.8-flash",
        "gemini-3.7-flash",
        "gemini-3.1-flash-lite",
        "gemini-2.5-flash"
    ],
    index=0,
    help="Si un modelo tiene saturación temporal (503), la plataforma cambiará automáticamente a otro modelo rápido disponible."
)

st.markdown("### 📋 Selecciona el Documento de Educación Física a Elaborar:")

col_b1, col_b2, col_b3 = st.columns(3)

with col_b1:
    if st.button("📘 Unidad de Aprendizaje", key="btn_unidad", use_container_width=True):
        st.session_state['tipo_documento'] = "Unidad de Aprendizaje"
        st.rerun()

with col_b2:
    if st.button("🚀 Proyecto de Aprendizaje", key="btn_proyecto", use_container_width=True):
        st.session_state['tipo_documento'] = "Proyecto de Aprendizaje"
        st.rerun()

with col_b3:
    if st.button("🏃 Sesión de Aprendizaje de Ed. Física", key="btn_sesion", use_container_width=True):
        st.session_state['tipo_documento'] = "Sesión de Aprendizaje de Ed. Física"
        st.rerun()

tipo_documento = st.session_state['tipo_documento']

COLOR_MAP = {
    "Unidad de Aprendizaje": "linear-gradient(90deg, #7C3AED 0%, #5B21B6 100%)",
    "Proyecto de Aprendizaje": "linear-gradient(90deg, #059669 0%, #047857 100%)",
    "Sesión de Aprendizaje de Ed. Física": "linear-gradient(90deg, #2563EB 0%, #1D4ED8 100%)"
}
banner_bg = COLOR_MAP.get(tipo_documento, "linear-gradient(90deg, #7C3AED 0%, #5B21B6 100%)")
st.markdown(
    f'''
    <div style="background: {banner_bg}; color: #FFFFFF; padding: 12px 18px; border-radius: 12px; text-align: center; font-family: 'Outfit', sans-serif; font-weight: 700; font-size: 1.05rem; letter-spacing: 0.4px; margin: 0.8rem 0 1.25rem 0; box-shadow: 0 4px 14px rgba(15, 23, 42, 0.14);">
        📍 Área Exclusiva: EDUCACIÓN FÍSICA &nbsp;|&nbsp; Herramienta Activa: {tipo_documento.upper()}
    </div>
    ''',
    unsafe_allow_html=True
)


def format_run_aptos(run, font_size=Pt(11.0), color_rgb=None, bold=False):
    run.font.name = 'Aptos'
    if font_size:
        run.font.size = font_size
    if color_rgb:
        run.font.color.rgb = color_rgb
    if bold:
        run.font.bold = True
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:ascii'), 'Aptos')
    rFonts.set(qn('w:hAnsi'), 'Aptos')
    rFonts.set(qn('w:cs'), 'Aptos')
    lang = rPr.find(qn('w:lang'))
    if lang is None:
        lang = OxmlElement('w:lang')
        rPr.append(lang)
    lang.set(qn('w:val'), 'es-PE')
    lang.set(qn('w:eastAsia'), 'es-PE')
    lang.set(qn('w:bidi'), 'es-PE')


def limpiar_texto_asteriscos(text: str) -> str:
    if not text:
        return ""
    text = re.sub(r'\*\s+\*', ' ', text)
    text = re.sub(r'\*{3,}', '**', text)
    text = re.sub(r'(?<!\*)\*(?!\*)', '', text)
    text = re.sub(r'\*\*\s*\*\*', '', text)
    return text


COLOR_LLAMATIVO = RGBColor(29, 78, 216)      # Azul eléctrico para destacados
COLOR_SUBTITULOS = RGBColor(106, 27, 154)    # Púrpura exacto #6A1B9A


def add_formatted_text(paragraph, text, font_size=Pt(11.0), font_color=RGBColor(15, 23, 42), bold_color=COLOR_LLAMATIVO, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY):
    paragraph.paragraph_format.alignment = alignment
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.space_before = Pt(0)
    text_limpio = limpiar_texto_asteriscos(text)
    if text_limpio.count('**') % 2 != 0:
        idx_last = text_limpio.rfind('**')
        if idx_last != -1:
            text_limpio = text_limpio[:idx_last] + text_limpio[idx_last + 2:]
    parts = re.split(r'(\*\*.*?\*\*)', text_limpio)
    for part in parts:
        if not part:
            continue
        if part.startswith('**') and part.endswith('**'):
            clean_part = part[2:-2].replace('**', '').strip()
            if clean_part:
                run = paragraph.add_run(clean_part)
                format_run_aptos(run, font_size=font_size, color_rgb=bold_color, bold=True)
        else:
            clean_part = part.replace('*', '')
            if clean_part:
                run = paragraph.add_run(clean_part)
                format_run_aptos(run, font_size=font_size, color_rgb=font_color, bold=False)


def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn('w:shd'))
    if shd is not None:
        tcPr.remove(shd)
    shading_elm = OxmlElement('w:shd')
    shading_elm.set(qn('w:val'), 'clear')
    shading_elm.set(qn('w:color'), 'auto')
    shading_elm.set(qn('w:fill'), fill_hex)
    tcPr.append(shading_elm)


def set_cell_margins(cell, top=85, bottom=85, left=110, right=110):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m_name, val in [('w:top', top), ('w:bottom', bottom), ('w:left', left), ('w:right', right)]:
        node = OxmlElement(m_name)
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="93C5FD", sz="6", val="single"):
    tblPr = table._tbl.tblPr
    tblBorders = OxmlElement('w:tblBorders')
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), val)
        border.set(qn('w:sz'), sz)
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), color)
        tblBorders.append(border)
    tblPr.append(tblBorders)


def set_paragraph_shading(p, fill_hex):
    pPr = p._p.get_or_add_pPr()
    shd = pPr.find(qn('w:shd'))
    if shd is not None:
        pPr.remove(shd)
    shading_elm = OxmlElement('w:shd')
    shading_elm.set(qn('w:val'), 'clear')
    shading_elm.set(qn('w:color'), 'auto')
    shading_elm.set(qn('w:fill'), fill_hex)
    pPr.append(shading_elm)


def markdown_to_docx(md_text, ie_nombre="I.E. N° 22314", es_horizontal=False):
    doc = docx.Document()
    style = doc.styles['Normal']
    style.font.name = 'Aptos'
    style.font.size = Pt(11.0)
    style.font.color.rgb = RGBColor(15, 23, 42)
    style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    style.paragraph_format.space_after = Pt(0)
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.line_spacing = 1.15

    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:ascii'), 'Aptos')
    rFonts.set(qn('w:hAnsi'), 'Aptos')
    rFonts.set(qn('w:cs'), 'Aptos')
    lang = rPr.find(qn('w:lang'))
    if lang is None:
        lang = OxmlElement('w:lang')
        rPr.append(lang)
    lang.set(qn('w:val'), 'es-PE')
    lang.set(qn('w:eastAsia'), 'es-PE')
    lang.set(qn('w:bidi'), 'es-PE')

    # Paleta pastel llamativa y moderna: azul cielo pastel, verde menta pastel, durazno/naranja pastel y lila/lavanda pastel
    AFICHE_THEMES = [
        {"header": "BAE6FD", "text": RGBColor(12, 74, 110), "alt": "F0F9FF", "border": "7DD3FC"},
        {"header": "A7F3D0", "text": RGBColor(6, 78, 59), "alt": "ECFDF5", "border": "6EE7B7"},
        {"header": "FED7AA", "text": RGBColor(124, 45, 18), "alt": "FFF7ED", "border": "FDBA74"},
        {"header": "DDD6FE", "text": RGBColor(76, 29, 149), "alt": "F5F3FF", "border": "C4B5FD"}
    ]
    table_count = 0
    salto_cotejo_agregado = False

    for section in doc.sections:
        # Márgenes exactos: izquierdo 2.0 cm, derecho 1.0 cm, superior e inferior 1.5 cm en A4
        section.top_margin = Cm(1.5)
        section.bottom_margin = Cm(1.5)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(1.0)
        if es_horizontal:
            section.orientation = WD_ORIENT.LANDSCAPE
            section.page_width = Cm(29.7)
            section.page_height = Cm(21.0)
        else:
            section.orientation = WD_ORIENT.PORTRAIT
            section.page_width = Cm(21.0)
            section.page_height = Cm(29.7)

    lines = md_text.split('\n')
    in_table = False
    table_data = []

    def render_table(t_data, theme):
        rows = len(t_data)
        cols = max(len(r) for r in t_data) if rows > 0 else 0
        if rows > 0 and cols > 0:
            t = doc.add_table(rows=rows, cols=cols)
            t.alignment = WD_TABLE_ALIGNMENT.CENTER
            set_table_borders(t, color=theme["border"], sz="6", val="single")
            es_tabla_ilustracion = (
                cols == 2
                and any("ILUSTRACIÓN" in c.upper() or "AFICHE" in c.upper() for row_c in t_data for c in row_c)
            )
            es_tabla_cotejo = (
                cols == 8
                and any("SÍ" in c.upper() or "NO" in c.upper() for c in t_data[0])
            )
            fsize_celda = Pt(9.5) if cols >= 5 else Pt(10.5)
            anchos_cotejo = [Cm(1.0), Cm(7.4), Cm(1.6), Cm(1.6), Cm(1.6), Cm(1.6), Cm(1.6), Cm(1.6)]

            for r_idx, row_cells in enumerate(t_data):
                is_header = (r_idx == 0)
                row_bg = theme["header"] if is_header else (theme["alt"] if r_idx % 2 == 1 else "FFFFFF")
                for c_idx, cell_value in enumerate(row_cells):
                    if c_idx < cols:
                        cell = t.cell(r_idx, c_idx)
                        if es_tabla_ilustracion:
                            cell.width = Cm(12.2) if c_idx == 0 else Cm(5.8)
                        elif es_tabla_cotejo and c_idx < len(anchos_cotejo):
                            cell.width = anchos_cotejo[c_idx]

                        set_cell_background(cell, row_bg)
                        set_cell_margins(cell, top=75, bottom=75, left=95, right=95)
                        p_cell = cell.paragraphs[0]
                        p_cell.text = ""
                        cell_clean = limpiar_texto_asteriscos(cell_value)

                        if es_tabla_cotejo:
                            align_c = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 1 else WD_ALIGN_PARAGRAPH.CENTER
                        else:
                            align_c = WD_ALIGN_PARAGRAPH.CENTER if is_header else WD_ALIGN_PARAGRAPH.JUSTIFY

                        if is_header:
                            add_formatted_text(
                                p_cell, cell_clean, font_size=fsize_celda,
                                font_color=theme["text"], bold_color=theme["text"],
                                alignment=align_c
                            )
                            for r in p_cell.runs:
                                r.font.bold = True
                        else:
                            if "ESPACIO PARA ILUSTRACIÓN" in cell_clean.upper() or "ILUSTRACIÓN" in cell_clean.upper():
                                set_cell_background(cell, "FEF9E7")
                            add_formatted_text(
                                p_cell, cell_clean, font_size=fsize_celda,
                                font_color=RGBColor(15, 23, 42), bold_color=COLOR_LLAMATIVO,
                                alignment=align_c
                            )

    for line in lines:
        line_str = line.strip()
        line_str = re.sub(r'<br\s*/?>', ' ', line_str)
        line_str = limpiar_texto_asteriscos(line_str)

        if line_str.startswith('|') and line_str.endswith('|'):
            in_table = True
            if re.match(r'^\|[\s:\-\|]+\|$', line_str):
                continue
            cells = [c.strip() for c in line_str.split('|')[1:-1]]
            table_data.append(cells)
            continue
        elif in_table:
            if table_data:
                table_count += 1
                theme_sel = AFICHE_THEMES[(table_count - 1) % len(AFICHE_THEMES)]
                render_table(table_data, theme_sel)
            in_table = False
            table_data = []

        line_upper = line_str.upper()
        clean_momento = re.sub(r'^[#\-•*\s]+', '', line_upper).replace('*', '').strip()
        is_inicio = bool(
            re.match(r'^((1\.|I\.|MOMENTO\s*1:?)\s*)?INICIO(\s*\(|:|\s*-|\s*$)', clean_momento)
            and len(clean_momento) <= 120
        )
        is_desarrollo = bool(
            re.match(r'^((2\.|II\.|MOMENTO\s*2:?)\s*)?DESARROLLO(\s*\(|:|\s*-|\s*$)', clean_momento)
            and len(clean_momento) <= 120
        )
        is_cierre = bool(
            re.match(r'^((3\.|III\.|MOMENTO\s*3:?)\s*)?CIERRE(\s*\(|:|\s*-|\s*$)', clean_momento)
            and len(clean_momento) <= 120
        )

        if is_inicio:
            p = doc.add_paragraph()
            set_paragraph_shading(p, "E0F2FE")
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.space_before = Pt(4)
            clean_t = re.sub(r'^[#\-•\s]+', '', line_str).replace('*', '').strip()
            run = p.add_run(f" 🚀  {clean_t} ")
            format_run_aptos(run, font_size=Pt(11.5), color_rgb=RGBColor(12, 74, 110), bold=True)
            continue

        if is_desarrollo:
            p = doc.add_paragraph()
            set_paragraph_shading(p, "D1FAE5")
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.space_before = Pt(4)
            clean_t = re.sub(r'^[#\-•\s]+', '', line_str).replace('*', '').strip()
            run = p.add_run(f" ⚡  {clean_t} ")
            format_run_aptos(run, font_size=Pt(11.5), color_rgb=RGBColor(6, 78, 59), bold=True)
            continue

        if is_cierre:
            p = doc.add_paragraph()
            set_paragraph_shading(p, "FFEDD5")
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.space_before = Pt(4)
            clean_t = re.sub(r'^[#\-•\s]+', '', line_str).replace('*', '').strip()
            run = p.add_run(f" 🏁  {clean_t} ")
            format_run_aptos(run, font_size=Pt(11.5), color_rgb=RGBColor(124, 45, 18), bold=True)
            continue

        heading_match = re.match(r'^(#{1,6})\s*(.+)$', line_str)
        if heading_match:
            hashes = heading_match.group(1)
            title_text = heading_match.group(2).strip().replace('**', '')
            level = len(hashes)

            # Página independiente para Lista de Cotejo / Instrumento de Evaluación
            if (
                not es_horizontal
                and not salto_cotejo_agregado
                and level <= 3
                and re.search(r'(INSTRUMENTO DE EVALUACI[ÓO]N|LISTA DE COTEJO)', title_text.upper())
            ):
                doc.add_page_break()
                salto_cotejo_agregado = True

            p = doc.add_paragraph()
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.space_before = Pt(4)
            if level == 1:
                set_paragraph_shading(p, "6A1B9A")
                run = p.add_run(f" ⚽  {title_text}  ")
                format_run_aptos(run, font_size=Pt(13.0), color_rgb=RGBColor(255, 255, 255), bold=True)
            elif level == 2:
                run = p.add_run(f"📌 {title_text}")
                format_run_aptos(run, font_size=Pt(12.0), color_rgb=COLOR_SUBTITULOS, bold=True)
            elif level == 3:
                run = p.add_run(f"➤ {title_text}")
                format_run_aptos(run, font_size=Pt(11.5), color_rgb=COLOR_SUBTITULOS, bold=True)
            else:
                run = p.add_run(f"• {title_text}")
                format_run_aptos(run, font_size=Pt(11.0), color_rgb=COLOR_SUBTITULOS, bold=True)
            continue

        if line_str.startswith('>'):
            clean_quote = re.sub(r'^>\s*', '', line_str)
            p = doc.add_paragraph()
            set_paragraph_shading(p, "F5F3FF")
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.space_before = Pt(2)
            add_formatted_text(
                p, clean_quote, font_size=Pt(11.0),
                font_color=RGBColor(15, 23, 42), bold_color=COLOR_SUBTITULOS
            )
            continue

        if line_str.startswith('• ') or line_str.startswith('- '):
            p = doc.add_paragraph()
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.space_before = Pt(1)
            bullet_run = p.add_run("▸ ")
            format_run_aptos(bullet_run, font_size=Pt(11.0), color_rgb=COLOR_SUBTITULOS, bold=True)
            clean_bullet = line_str[2:].strip()
            add_formatted_text(p, clean_bullet, font_size=Pt(11.0), bold_color=COLOR_LLAMATIVO)
        elif line_str != "":
            p = doc.add_paragraph()
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.space_before = Pt(1)
            add_formatted_text(p, line_str, font_size=Pt(11.0), bold_color=COLOR_LLAMATIVO)

    if in_table and table_data:
        table_count += 1
        theme_sel = AFICHE_THEMES[(table_count - 1) % len(AFICHE_THEMES)]
        render_table(table_data, theme_sel)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


# ==============================================================================
# FORMULARIO DE DATOS
# ==============================================================================
st.subheader(f"📝 Configuración de Datos para Educación Física: {tipo_documento}")

c1, c2, c3 = st.columns(3)
with c1:
    dre_ugel = st.text_input("DRE / UGEL:", "Ica / Ica")
    ie_nombre = st.text_input("Institución Educativa:", "N.° 22314 'Vicenta Aquije de Huamán'")
with c2:
    director = st.text_input("Directora:", "Prof. Luisa Ruth Aronés Herrera")
    docente = st.text_input("Docente de Educación Física:", "Mario A. García Torres")
with c3:
    col_gr, col_sec = st.columns(2)
    with col_gr:
        grado_sel = st.selectbox("Grado:", GRADOS_OPCIONES, index=1)
    with col_sec:
        seccion_sel = st.selectbox("Sección:", SECCIONES_OPCIONES, index=0)
    grado_seccion = f"{grado_sel} {seccion_sel}"
    grado_normalizado_cneb = normalizar_grado_cneb(grado_seccion)
    ciclo_actual = obtener_ciclo_primaria(grado_normalizado_cneb)
    lugar_fecha = st.text_input("Lugar y Fecha (Cierre formal):", "Ica, 2026")
    st.info(f"Aula Activa: {grado_seccion} | {ciclo_actual}")

# ==============================================================================
# MÓDULO INDEPENDIENTE: MÚLTIPLES LISTAS DE ESTUDIANTES (EXCEL)
# ==============================================================================
with st.expander("📋 PADRÓN INDEPENDIENTE DE ESTUDIANTES (Carga varias listas por Grado y Sección)", expanded=True):
    archivos_excel = st.file_uploader(
        "Sube uno o varios archivos Excel (.xlsx) — uno por salón o un archivo con varias pestañas. La plataforma elegirá automáticamente la lista según el Grado y Sección que estés trabajando:",
        type=["xlsx"],
        accept_multiple_files=True,
        key=f"uploader_multi_excel_{st.session_state['uploader_excel_ver']}"
    )

    if archivos_excel:
        ids_actuales = set()
        for archivo_xl in archivos_excel:
            hojas = obtener_hojas_excel(archivo_xl)
            if not hojas:
                st.warning(f"⚠️ No se pudo leer el archivo Excel '{archivo_xl.name}'. Verifica que sea un .xlsx válido.")
                continue
            for hoja in hojas:
                item_id = f"{archivo_xl.name}::{hoja}"
                ids_actuales.add(item_id)
                if item_id not in st.session_state['listas_cargadas']:
                    nomina_leida, cabecera_txt = extraer_nomina_excel_con_cabecera(archivo_xl, sheet_name=hoja)
                    if nomina_leida.strip():
                        aula_auto = detectar_aula_desde_texto(f"{archivo_xl.name} {hoja} {cabecera_txt}")
                        st.session_state['listas_cargadas'][item_id] = {
                            "archivo": archivo_xl.name,
                            "hoja": hoja,
                            "aula": aula_auto,
                            "nomina": nomina_leida,
                            "cantidad": len(nomina_leida.splitlines())
                        }
                    else:
                        st.warning(f"⚠️ No se detectaron nombres en '{archivo_xl.name}' (Hoja: {hoja}).")
        for existing_id in list(st.session_state['listas_cargadas'].keys()):
            if existing_id not in ids_actuales:
                del st.session_state['listas_cargadas'][existing_id]
    else:
        st.session_state['listas_cargadas'] = {}

    if st.session_state['listas_cargadas']:
        st.markdown("##### 🗂️ Listas cargadas y asignadas por Grado / Sección:")
        for item_id, info in st.session_state['listas_cargadas'].items():
            col_l1, col_l2, col_l3 = st.columns([2.2, 1.5, 1.3])
            with col_l1:
                st.markdown(
                    f"**📄 {info['archivo']}** *(Hoja: {info['hoja']})* — **{info['cantidad']} estudiantes**"
                )
            with col_l2:
                idx_aula = TODAS_LAS_AULAS.index(info['aula']) if info['aula'] in TODAS_LAS_AULAS else 0
                nueva_aula = st.selectbox(
                    "Grado y Sección:",
                    TODAS_LAS_AULAS,
                    index=idx_aula,
                    key=f"asignar_aula_{item_id}",
                    label_visibility="collapsed"
                )
                st.session_state['listas_cargadas'][item_id]['aula'] = nueva_aula
            with col_l3:
                if nueva_aula == grado_seccion:
                    st.success("✅ En uso ahora")
                else:
                    st.info("⏳ En espera")

        col_btn_clear, _ = st.columns([1.4, 3.6])
        with col_btn_clear:
            if st.button("🗑️ Limpiar todas las listas", key="btn_limpiar_listas", use_container_width=True):
                st.session_state['listas_cargadas'] = {}
                st.session_state['uploader_excel_ver'] += 1
                st.rerun()

listas_coincidentes = [
    info for info in st.session_state['listas_cargadas'].values()
    if info['aula'] == grado_seccion
]

if listas_coincidentes:
    lista_activa_info = listas_coincidentes[0]
    lista_estudiantes_extraida = lista_activa_info['nomina']
    total_est_detectados = lista_activa_info['cantidad']
    st.success(
        f"👩‍🎓 **Lista vinculada automáticamente para {grado_seccion}:** "
        f"{total_est_detectados} estudiantes cargados desde '{lista_activa_info['archivo']}' (Hoja: {lista_activa_info['hoja']})."
    )
    with st.expander(f"👀 Ver nómina activa de {grado_seccion} ({total_est_detectados} estudiantes)", expanded=False):
        st.text_area(
            f"Estudiantes de {grado_seccion}:",
            value=lista_estudiantes_extraida,
            height=130,
            disabled=True
        )
else:
    lista_estudiantes_extraida = ""
    total_est_detectados = 30
    if st.session_state['listas_cargadas']:
        st.info(
            f"ℹ️ Tienes {len(st.session_state['listas_cargadas'])} lista(s) cargada(s), pero ninguna está asignada a **{grado_seccion}**. "
            "Asígnala en el Padrón arriba o cambia el Grado/Sección; de lo contrario se usarán 30 filas en blanco."
        )

contexto_unidad_extraido = ""
contexto_libros_extraido = ""
extracto_sesion_exacta = ""
tomar_de_unidad = True
detalle_motivacion = ""

if tipo_documento == "Sesión de Aprendizaje de Ed. Física":
    with st.expander("🔗 1. VENTANA DE COHERENCIA: Cargar Unidad o Proyecto previo (Recomendado)", expanded=True):
        archivo_unidad_previa = st.file_uploader(
            "Sube el archivo Word (.docx) o PDF (.pdf) de tu Unidad o Proyecto para extraer la secuencia exacta de esta sesión:",
            type=["docx", "pdf"],
            help="La plataforma leerá la matriz y secuencia de tu unidad/proyecto para continuar exactamente donde corresponde."
        )
        if archivo_unidad_previa is not None:
            if archivo_unidad_previa.name.lower().endswith(".docx"):
                contexto_unidad_extraido = extraer_texto_docx(archivo_unidad_previa)
            else:
                contexto_unidad_extraido = extraer_texto_pdf(archivo_unidad_previa, max_paginas=60)
            if contexto_unidad_extraido.strip():
                st.success(
                    f"✅ Unidad/Proyecto vinculado: {archivo_unidad_previa.name} "
                    f"({len(contexto_unidad_extraido)} caracteres analizados en orden exacto)."
                )
            else:
                st.warning(
                    f"⚠️ No se pudo extraer texto de '{archivo_unidad_previa.name}'. "
                    "Verifica que no sea un PDF escaneado como imagen, dañado o protegido."
                )

    with st.expander("📚 2. BIBLIOTECA DE INNOVACIÓN (Libros de Ed. Física en PDF)", expanded=True):
        libros_subidos = st.file_uploader(
            "Sube libros o manuales de juegos motores y deportes (.pdf) para innovar las actividades:",
            type=["pdf"],
            accept_multiple_files=True,
            help="La IA tomará juegos modernos, dinámicas predeportivas y metodologías de estos libros."
        )
        texto_libros_local = leer_biblioteca_local("biblioteca_ef")
        fragmentos_subidos = []
        if libros_subidos:
            for libro in libros_subidos:
                txt_l = extraer_texto_pdf(libro, max_paginas=12)
                if txt_l.strip():
                    fragmentos_subidos.append(f"--- LIBRO SUBIDO ({libro.name}) ---\n{txt_l[:4500]}")
                else:
                    st.warning(
                        f"⚠️ No se pudo leer el PDF '{libro.name}' (archivo incompleto, dañado, escaneado como imagen o protegido). Se omitirá."
                    )
        contexto_libros_extraido = "\n\n".join(
            [x for x in [texto_libros_local, "\n\n".join(fragmentos_subidos)] if x.strip()]
        )
        if contexto_libros_extraido:
            st.success("📖 Fuentes bibliográficas de Educación Física listas para innovar la clase.")

    st.markdown("---")
    f1, f2, f3, f4 = st.columns(4)
    with f1:
        num_doc = st.text_input("N.° de Sesión:", "01")
    with f2:
        fecha_sugerida = st.text_input("Fecha:", "15 de diciembre de 2026")
    with f3:
        duracion_sesion = st.selectbox("Duración de la Clase:", ["45 minutos", "90 minutos", "135 minutos"], index=1)
    with f4:
        cant_estudiantes_num = st.number_input(
            "Cantidad real de estudiantes:",
            min_value=1,
            max_value=500,
            value=max(1, min(500, total_est_detectados)),
            key=f"cant_est_{grado_seccion}_{total_est_detectados}"
        )
        cantidad_estudiantes_str = f"{cant_estudiantes_num} estudiantes"

    if contexto_unidad_extraido.strip():
        extracto_sesion_exacta = extraer_sesion_de_unidad(contexto_unidad_extraido, num_doc)
        tomar_de_unidad = st.checkbox(
            f"✅ Priorizar Título, Competencia, Desempeño y Criterios exactamente como están en la Sesión N.° {num_doc} de la Unidad subida",
            value=True
        )
        if extracto_sesion_exacta.strip():
            with st.expander(f"🎯 Sesión N.° {num_doc} detectada automáticamente en tu Unidad (haz clic para verificar)", expanded=True):
                st.text_area(
                    f"Contenido extraído para la Sesión N.° {num_doc}:",
                    value=extracto_sesion_exacta,
                    height=130,
                    disabled=True
                )
        else:
            st.warning(
                f"⚠️ No se encontró un encabezado o fila explícita con 'Sesión {num_doc}' en el archivo subido; "
                "la IA revisará todo el texto de la Unidad buscando esa sesión."
            )

    st.markdown("##### 📌 Configuración Pedagógica de la Sesión")
    titulo_sesion_input = st.text_input(
        "Título de la Actividad / Sesión de Clase (Si subiste Unidad, déjalo vacío para usar el título exacto de la Unidad):",
        value="",
        placeholder="Ej. Leemos señales para desplazarnos y reconocer direcciones en el patio"
    )

    col_s1, col_s2 = st.columns(2)
    with col_s1:
        comps_seleccionadas = st.multiselect(
            "Competencia(s) a Trabajar (Si priorizas Unidad subida, la Unidad manda):",
            list(CAPACIDADES_CNEB.keys()),
            default=["Se desenvuelve de manera autónoma a través de su motricidad"]
        )
        capacidades_disponibles = []
        for comp in comps_seleccionadas:
            for cap in CAPACIDADES_CNEB.get(comp, []):
                capacidades_disponibles.append(f"{comp}: {cap}")
        capacidades_seleccionadas = st.multiselect(
            "Capacidad(es) a Utilizar:",
            options=capacidades_disponibles,
            default=capacidades_disponibles
        )
        estandar_custom = st.text_area(
            "Estándar de la Competencia (Opcional - En blanco toma de Unidad o cneb_datos.py):",
            value="",
            height=65
        )
        desempeno_custom = st.text_area(
            "Desempeño Precisado del Grado (Opcional - En blanco toma de Unidad o cneb_datos.py):",
            value="",
            height=65
        )
    with col_s2:
        tipo_motivacion = st.selectbox(
            "Tipo de Motivación para el Inicio de la Clase:",
            ["A través de un afiche / imagen educativa", "A través de una dinámica física inicial", "A través de una historia"],
            index=0
        )
        desc_motivacion_map = {
            "A través de un afiche / imagen educativa": "🖼️ Se generará un cuadro con el afiche educativo, las preguntas de observación y el espacio lateral para la ilustración.",
            "A través de una dinámica física inicial": "🤸 Se generará un cuadro con una dinámica lúdica rompehielo paso a paso (dosificada al total de alumnos) y su ilustración lateral.",
            "A través de una historia": "📖 Se generará un cuadro con un relato breve motivador narrado a los niños, conectado con el reto motor y su ilustración lateral."
        }
        st.markdown(
            f'''
            <div style="background: linear-gradient(135deg, #EFF6FF 0%, #EEF2FF 100%); border: 1.5px solid #6366F1; border-left: 6px solid #4F46E5; border-radius: 10px; padding: 10px 14px; margin: 4px 0 10px 0;">
                <div style="font-weight: 800; color: #1E1B4B; font-size: 0.95rem;">🎯 Cuadro de Motivación Elegida: {tipo_motivacion}</div>
                <div style="color: #334155; font-size: 0.86rem; margin-top: 3px;">{desc_motivacion_map.get(tipo_motivacion, "")}</div>
            </div>
            ''',
            unsafe_allow_html=True
        )
        detalle_motivacion = st.text_input(
            "Tema o idea específica para la motivación (Opcional):",
            value="",
            placeholder="Ej. Afiche de niños saltando aros / Juego 'El semáforo'"
        )
        enfoques_sel = st.multiselect(
            "Enfoque(s) Transversal(es):",
            ENFOQUES_TRANSVERSALES_CNEB,
            default=["Enfoque Inclusivo o de Atención a la Diversidad", "Enfoque de Derechos"]
        )
        criterios_custom = st.text_area(
            "Criterios de Evaluación (Opcional - En blanco toma de Unidad o automático):",
            value="",
            height=65
        )
        evidencia_custom = st.text_input(
            "Evidencia de Aprendizaje (Opcional - En blanco toma de Unidad o automático):",
            value=""
        )

    st.markdown("##### 🎒 Cuadro de Recursos y Materiales Reales a Utilizar en la Sesión:")
    col_mat1, col_mat2 = st.columns(2)
    with col_mat1:
        materiales_patio = st.text_area(
            "⚽ Materiales Deportivos y del Patio (indica cantidades reales):",
            value="28 aros, 16 conos, 12 cuerdas individuales, 4 balones blandos, 24 petos y 1 silbato.",
            height=70
        )
    with col_mat2:
        materiales_estudiante = st.text_area(
            "🧴 Recursos de Higiene y del Estudiante:",
            value="Botella de agua personal, toalla de mano, jabón, polo de cambio deportivo.",
            height=70
        )

    fechas_duracion = fecha_sugerida
    duracion_semanas = 1
    sesiones_por_semana = 1
    producto_unidad = ""
    if titulo_sesion_input.strip():
        problema_contexto = titulo_sesion_input.strip()
    elif contexto_unidad_extraido.strip():
        problema_contexto = f"RESPETAR EL TÍTULO EXACTO DE LA SESIÓN N.° {num_doc} SEGÚN LA UNIDAD/PROYECTO SUBIDO"
    else:
        problema_contexto = "Desarrollo de nociones espaciales, coordinación motriz y convivencia en juegos de Educación Física."
else:
    desempeno_custom = ""
    with st.expander("📚 BIBLIOTECA DE INNOVACIÓN OPCIONAL (Libros de Ed. Física en PDF)", expanded=False):
        libros_subidos_up = st.file_uploader(
            "Sube libros o manuales de juegos motores y deportes (.pdf) para inspirar la secuencia de sesiones:",
            type=["pdf"],
            accept_multiple_files=True
        )
        texto_libros_local_up = leer_biblioteca_local("biblioteca_ef")
        fragmentos_subidos_up = []
        if libros_subidos_up:
            for libro in libros_subidos_up:
                txt_l = extraer_texto_pdf(libro, max_paginas=10)
                if txt_l.strip():
                    fragmentos_subidos_up.append(f"--- LIBRO SUBIDO ({libro.name}) ---\n{txt_l[:4000]}")
                else:
                    st.warning(
                        f"⚠️ No se pudo leer el PDF '{libro.name}' (archivo incompleto, dañado, escaneado como imagen o protegido). Se omitirá."
                    )
        contexto_libros_extraido = "\n\n".join(
            [x for x in [texto_libros_local_up, "\n\n".join(fragmentos_subidos_up)] if x.strip()]
        )
        if contexto_libros_extraido:
            st.success("📖 Fuentes bibliográficas cargadas para enriquecer las sesiones de la Unidad/Proyecto.")

    f1, f2, f3, f4, f5 = st.columns(5)
    with f1:
        num_doc = st.text_input("N.° de Unidad / Proyecto:", "04")
    with f2:
        fechas_duracion = st.text_input("Fechas / Periodo:", "Del 22 de junio al 17 de julio de 2026")
        fecha_sugerida = fechas_duracion
    with f3:
        duracion_semanas = st.slider("Número de Semanas:", min_value=2, max_value=8, value=4)
    with f4:
        sesiones_por_semana = st.selectbox("Sesiones por Semana:", [1, 2, 3], index=1)
    with f5:
        producto_unidad = st.text_input("Producto Final Tangible:", "Festival Lúdico-Motor Peruanito")

    duracion_sesion = "90 minutos"
    problema_contexto = st.text_area(
        "📋 Describe el Tema, Problema de Contexto o Necesidad Motriz/Saludable de los Estudiantes:",
        height=120,
        value="Dificultades de coordinación motriz, orientación espacial en el patio al desplazarse en grupo, poco conocimiento de juegos tradicionales peruanos y falta de hábitos de higiene personal (lavado de manos, cambio de polo) al finalizar la actividad física."
    )
    capacidades_seleccionadas = []
    materiales_patio = ""
    materiales_estudiante = ""
    enfoques_sel = []
    cantidad_estudiantes_str = f"{total_est_detectados} estudiantes"


def construir_cneb_datos_completo() -> str:
    bloques = []
    for comp_nombre, comp_info in CNEB_PRIMARIA.items():
        est_txt = comp_info["estandares"].get(ciclo_actual, "")
        des_list = comp_info["desempenos"].get(grado_normalizado_cneb, [])
        bloques.append(
            f"COMPETENCIA: {comp_nombre}\n"
            f"ESTÁNDAR OFICIAL COMPLETO ({ciclo_actual}):\n{est_txt}\n"
            f"DESEMPEÑOS OFICIALES ({grado_normalizado_cneb}):\n" + "\n".join(des_list)
        )
    return "\n\n".join(bloques)


def construir_prompt_sesion() -> str:
    importlib.reload(prompts_ef)
    params_sesion = inspect.signature(prompts_ef.obtener_prompt_sesion).parameters

    usar_unidad_prioridad = bool(contexto_unidad_extraido.strip() and tomar_de_unidad)

    if usar_unidad_prioridad:
        cneb_datos_sesion_txt = construir_cneb_datos_completo()
        comps_str = f"USAR EXACTAMENTE LA COMPETENCIA DE LA SESIÓN N.° {num_doc} EN LA UNIDAD/PROYECTO SUBIDO"
        cap_str = f"USAR EXACTAMENTE LAS CAPACIDADES DE LA SESIÓN N.° {num_doc} EN LA UNIDAD/PROYECTO SUBIDO"
    else:
        comps_str = ", ".join(comps_seleccionadas) if comps_seleccionadas else "Se desenvuelve de manera autónoma a través de su motricidad"
        cneb_datos_sesion_txt = ""
        for comp in comps_seleccionadas:
            if comp in CNEB_PRIMARIA:
                est_oficial = CNEB_PRIMARIA[comp]["estandares"].get(ciclo_actual, "")
                des_oficiales = CNEB_PRIMARIA[comp]["desempenos"].get(grado_normalizado_cneb, [])
                cneb_datos_sesion_txt += f"\n\n--- COMPETENCIA: {comp} ---"
                cneb_datos_sesion_txt += f"\nESTÁNDAR OFICIAL COMPLETO ({ciclo_actual}):\n{est_oficial}"
                cneb_datos_sesion_txt += f"\nDESEMPEÑOS OFICIALES ({grado_normalizado_cneb}):\n" + "\n".join(des_oficiales)
        cap_str = (
            "\n".join([f"- {c}" for c in capacidades_seleccionadas])
            if capacidades_seleccionadas
            else "Generar automáticamente según la(s) competencia(s) elegida(s)"
        )

    est_str = (
        estandar_custom.strip()
        if estandar_custom.strip()
        else f"Transcribir 100% COMPLETO el Estándar Oficial de la Sesión N.° {num_doc} en la Unidad subida (o del {ciclo_actual} en cneb_datos.py), resaltando ÚNICAMENTE en **negrita** la parte movilizada en esta sesión."
    )
    desemp_str = (
        desempeno_custom.strip()
        if desempeno_custom.strip()
        else f"Copiar exactamente el Desempeño Precisado de la Sesión N.° {num_doc} en la Unidad subida (o transcribir el desempeño de {grado_normalizado_cneb} resaltando en **negrita** la parte precisada)."
    )
    crit_str = (
        criterios_custom.strip()
        if criterios_custom.strip()
        else f"Copiar los 3 Criterios de Evaluación de la Sesión N.° {num_doc} de la Unidad subida (o formular 3 criterios observables y medibles integrados sin etiquetas)."
    )
    evid_str = (
        evidencia_custom.strip()
        if evidencia_custom.strip()
        else f"Tomar la Evidencia de la Sesión N.° {num_doc} de la Unidad subida (o generar la demostración práctica adecuada)."
    )
    enfoque_str = ", ".join(enfoques_sel) if enfoques_sel else "Enfoque Inclusivo o de Atención a la Diversidad, Enfoque de Derechos"
    mat_patio_str = materiales_patio.strip() if materiales_patio.strip() else "28 aros, 16 conos, 12 cuerdas individuales, 4 balones blandos, 24 petos y 1 silbato."
    mat_est_str = materiales_estudiante.strip() if materiales_estudiante.strip() else "Botella de agua personal, toalla de mano, jabón, polo de cambio."

    contexto_unidad_final = contexto_unidad_extraido
    if contexto_unidad_extraido.strip() and "extracto_sesion_exacta" not in params_sesion:
        bloque_extra = ""
        if extracto_sesion_exacta.strip():
            bloque_extra = (
                f"🎯 BLOQUE EXACTO DE LA SESIÓN N.° {num_doc} (USA ESTA SESIÓN Y NO OTRA):\n"
                f"{extracto_sesion_exacta}\n\n"
            )
        contexto_unidad_final = (
            f"🚨 PRIORIDAD ABSOLUTA #1: GENERAR ÚNICAMENTE LA SESIÓN N.° {num_doc} DE {grado_seccion} "
            f"({cantidad_estudiantes_str}). PROHIBIDO tomar la Sesión 1 u otra distinta.\n"
            f"{bloque_extra}"
            f"TEXTO DE LA UNIDAD:\n{contexto_unidad_extraido[:24000]}"
        )

    return llamar_funcion_segura(
        prompts_ef.obtener_prompt_sesion,
        {
            "num_doc": num_doc,
            "ciclo_actual": ciclo_actual,
            "grado_seccion": grado_seccion,
            "ie_nombre": ie_nombre,
            "director": director,
            "docente": docente,
            "fecha_sugerida": fecha_sugerida,
            "duracion_sesion": duracion_sesion,
            "tipo_motivacion": tipo_motivacion,
            "titulo_sesion": problema_contexto,
            "comps_str": comps_str,
            "cap_str": cap_str,
            "est_str": est_str,
            "desemp_str": desemp_str,
            "crit_str": crit_str,
            "evid_str": evid_str,
            "enfoque_str": enfoque_str,
            "mat_patio_str": mat_patio_str,
            "mat_est_str": mat_est_str,
            "cantidad_estudiantes": cantidad_estudiantes_str,
            "cneb_datos_sesion_txt": cneb_datos_sesion_txt,
            "contexto_unidad_previa": contexto_unidad_final,
            "contexto_libros_ef": contexto_libros_extraido,
            "lista_estudiantes_txt": lista_estudiantes_extraida,
            "extracto_sesion_exacta": extracto_sesion_exacta,
            "tomar_de_unidad": tomar_de_unidad,
            "detalle_motivacion": detalle_motivacion,
        }
    )


# ==============================================================================
# EJECUCIÓN RÁPIDA CON STREAMING EN VIVO Y BLINDAJE DE MODELOS
# ==============================================================================
st.markdown("---")
if st.button(f"✨ Generar {tipo_documento}", use_container_width=True):
    if not api_key:
        st.error("⚠️ Ingresa tu API Key de Google AI Studio en la barra lateral izquierda.")
    elif not problema_contexto:
        st.warning("⚠️ Completa el campo del Tema o Problemática de Educación Física.")
    else:
        estado_box = None
        live_placeholder = st.empty()
        try:
            importlib.reload(prompts_ef)
            client = genai.Client(api_key=api_key)
            if tipo_documento == "Unidad de Aprendizaje":
                prompt_maestro = llamar_funcion_segura(
                    prompts_ef.obtener_prompt_unidad,
                    {
                        "num_doc": num_doc,
                        "ciclo_actual": ciclo_actual,
                        "grado_seccion": grado_seccion,
                        "ie_nombre": ie_nombre,
                        "docente": docente,
                        "director": director,
                        "duracion_semanas": duracion_semanas,
                        "sesiones_por_semana": sesiones_por_semana,
                        "fechas_duracion": fechas_duracion,
                        "problema_contexto": problema_contexto,
                        "producto_unidad": producto_unidad,
                        "cneb_datos_text": construir_cneb_datos_completo(),
                        "lugar_fecha": lugar_fecha,
                        "contexto_libros_ef": contexto_libros_extraido,
                    }
                )
            elif tipo_documento == "Proyecto de Aprendizaje":
                prompt_maestro = llamar_funcion_segura(
                    prompts_ef.obtener_prompt_proyecto,
                    {
                        "num_doc": num_doc,
                        "ciclo_actual": ciclo_actual,
                        "grado_seccion": grado_seccion,
                        "dre_ugel": dre_ugel,
                        "ie_nombre": ie_nombre,
                        "docente": docente,
                        "director": director,
                        "duracion_semanas": duracion_semanas,
                        "sesiones_por_semana": sesiones_por_semana,
                        "fechas_duracion": fechas_duracion,
                        "problema_contexto": problema_contexto,
                        "producto_unidad": producto_unidad,
                        "cneb_datos_text": construir_cneb_datos_completo(),
                        "lugar_fecha": lugar_fecha,
                        "contexto_libros_ef": contexto_libros_extraido,
                    }
                )
            else:
                prompt_maestro = construir_prompt_sesion()

            sys_inst = '''Eres un Especialista Curricular del MINEDU Perú dedicado exclusivamente al área de Educación Física. Generas documentos pedagógicos completos en Markdown alineados estrictamente al CNEB.
REGLA ABSOLUTA DE FORMATO DE VIÑETAS: Para viñetas utiliza únicamente el guion ("- ") seguido del texto en negrita con doble asterisco ("**Título:** detalle"). Queda terminantemente PROHIBIDO usar asteriscos duplicados como "* *" o dejar asteriscos flotantes.
REGLA ABSOLUTA SOBRE ESTÁNDARES Y DESEMPEÑOS: Los Estándares de Aprendizaje del CNEB y los Desempeños del grado NUNCA deben resumirse, recortarse ni acortarse con "...". Deben transcribirse ÍNTEGRAMENTE palabra por palabra, resaltando ÚNICAMENTE en **negrita** la parte exacta que se moviliza/precisa en cada sesión (prohibido poner todo el estándar en negrita).
REGLA ABSOLUTA DE COHERENCIA CON UNIDAD PREVIA: Si el docente subió una Unidad/Proyecto y pidió la Sesión N.° X, respeta exactamente esa Sesión N.° X (su título, competencia, desempeño, criterios y propósito) sin confundirla con otra sesión.
REGLA ABSOLUTA DE COMPLETITUD: Queda ESTRICTAMENTE PROHIBIDO recortar, abreviar, usar "..." o dejar incompletos los documentos al final (incluidas las 30 filas de la Lista de Cotejo cuando no haya Excel). Concluye obligatoriamente todas las secciones hasta las firmas correspondientes.'''

            config = types.GenerateContentConfig(
                system_instruction=sys_inst,
                temperature=0.15,
                max_output_tokens=16384
            )

            if api_key not in st.session_state['modelos_activos_cache']:
                modelos_detectados = []
                try:
                    for m in client.models.list():
                        modelos_detectados.append(m.name.replace("models/", ""))
                except Exception:
                    pass
                st.session_state['modelos_activos_cache'][api_key] = modelos_detectados

            modelos_activos_cuenta = st.session_state['modelos_activos_cache'].get(api_key, [])

            candidatos = [
                model_choice,
                "gemini-4-hydrogen",
                "gemini-3.5-flash-lite",
                "gemini-3.6-flash",
                "gemini-3.8-flash",
                "gemini-3.7-flash",
                "gemini-3.1-flash-lite",
                "gemini-2.5-flash"
            ]
            if modelos_activos_cuenta:
                modelos_a_probar = [m for m in dict.fromkeys(candidatos) if m in modelos_activos_cuenta]
                extras = [
                    m for m in modelos_activos_cuenta
                    if m not in modelos_a_probar
                    and any(k in m for k in ["flash", "hydrogen", "neon"])
                    and not any(b in m for b in ["image", "tts", "audio", "embedding", "live", "robotics"])
                ]
                modelos_a_probar.extend(extras[:3])
                if not modelos_a_probar:
                    modelos_a_probar = [
                        m for m in modelos_activos_cuenta
                        if any(k in m for k in ["flash", "hydrogen", "pro"])
                        and not any(b in m for b in ["image", "tts", "audio", "embedding", "live", "robotics"])
                    ]
            else:
                modelos_a_probar = list(dict.fromkeys(candidatos))

            estado_box = st.status(f"⚡ Redactando {tipo_documento} para {grado_seccion} en tiempo real...", expanded=True)
            texto_generado = ""
            ultimo_err = None

            for mod in modelos_a_probar:
                try:
                    estado_box.write(f"🔄 Conectando con `{mod}`...")
                    texto_acumulado = ""
                    ultimo_update = time.time()
                    stream = client.models.generate_content_stream(
                        model=mod,
                        contents=prompt_maestro,
                        config=config
                    )
                    for chunk in stream:
                        parte = getattr(chunk, "text", None)
                        if parte:
                            texto_acumulado += parte
                            ahora = time.time()
                            if ahora - ultimo_update >= 0.25:
                                live_placeholder.markdown(texto_acumulado + " ▌")
                                ultimo_update = ahora
                    if texto_acumulado.strip():
                        texto_generado = texto_acumulado
                        break
                except Exception as err:
                    err_msg = str(err)
                    if "429" in err_msg or "RESOURCE_EXHAUSTED" in err_msg:
                        raise err
                    ultimo_err = err
                    if "503" in err_msg or "UNAVAILABLE" in err_msg:
                        estado_box.write(f"⏳ `{mod}` con alta demanda (503). Probando modelo alternativo...")
                        time.sleep(1.0)
                    continue

            live_placeholder.empty()
            if not texto_generado.strip():
                estado_box.update(label="❌ No se pudo completar la generación", state="error")
                raise ultimo_err

            estado_box.update(label=f"✅ ¡{tipo_documento} generado con éxito!", state="complete", expanded=False)
            st.session_state['resultado_md'] = texto_generado
            st.session_state['tipo_doc_generado'] = tipo_documento
            st.session_state['fname_clean'] = f"{tipo_documento.replace(' ', '')}EF_{grado_seccion.replace(' ', '')}.docx"
            st.success(f"✅ ¡{tipo_documento} de Educación Física generado con éxito!")
        except Exception as e:
            live_placeholder.empty()
            if estado_box is not None:
                estado_box.update(label="⚠️ No se pudo completar en este intento", state="error")
            err_str = str(e)
            if "429" in err_str or "RESOURCE_EXHAUSTED" in err_str:
                st.warning("⏳ Límite de velocidad / cuota alcanzado. Por favor, espera 60 segundos y vuelve a intentarlo.")
            elif "503" in err_str or "UNAVAILABLE" in err_str or "high demand" in err_str.lower():
                st.warning(
                    "⏳ Los servidores de Google AI Studio están temporalmente saturados por alta demanda (Error 503). "
                    "Espera 15 a 30 segundos y vuelve a hacer clic en Generar, o prueba otro modelo en la barra lateral."
                )
            elif "404" in err_str or "NOT_FOUND" in err_str:
                st.error("❌ Error 404: La clave API no tiene acceso a este modelo o la API no está habilitada. Asegúrate de generar tu clave directamente en Google AI Studio.")
            else:
                st.error(f"❌ Ocurrió un error con la API de Google AI Studio: {err_str}")


# ==============================================================================
# DESPLIEGUE DE RESULTADOS Y DESCARGA EN WORD
# ==============================================================================
if st.session_state['resultado_md'] is not None:
    st.markdown("---")
    tab_preview, tab_download = st.tabs(["📄 Vista Previa (Permanente)", "📥 Descargar en Word (.docx)"])
    with tab_preview:
        st.markdown(st.session_state['resultado_md'])
    with tab_download:
        es_horizontal_doc = st.session_state['tipo_doc_generado'] in ["Unidad de Aprendizaje", "Proyecto de Aprendizaje"]
        buffer_doc = markdown_to_docx(
            st.session_state['resultado_md'],
            ie_nombre=ie_nombre,
            es_horizontal=es_horizontal_doc
        )
        st.download_button(
            label=f"💾 Descargar {st.session_state['tipo_doc_generado']} en Word (.docx)",
            data=buffer_doc,
            file_name=st.session_state['fname_clean'],
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True
        )
        st.info("💡 Nota: Word generado en A4 con márgenes 2.0 cm / 1.0 cm / 1.5 cm, fuente Aptos 11 pt, subtítulos en púrpura (#6A1B9A), encabezados pastel modernos, recuadros laterales para ilustraciones y Lista de Cotejo en página independiente con columnas SÍ / NO.")
