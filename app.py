import io
import os
import re
import time
from PIL import Image
import docx
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from google import genai
from google.genai import types
import openpyxl
import pypdf
import streamlit as st

# ==============================================================================
# IMPORTACIÓN DESDE TU BASE DE DATOS EXTERNA (cneb_datos.py)
# ==============================================================================
from cneb_datos import CNEB_PRIMARIA, obtener_ciclo_primaria

# DICCIONARIO DE CAPACIDADES OFICIALES DEL CNEB - EDUCACIÓN FÍSICA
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

def normalizar_grado_cneb(grado_str: str) -> str:
    """Mapea la opción seleccionada al formato de llave exacta en cneb_datos.py"""
    if "1" in grado_str: return "1° de Primaria"
    if "2" in grado_str: return "2° de Primaria"
    if "3" in grado_str: return "3° de Primaria"
    if "4" in grado_str: return "4° de Primaria"
    if "5" in grado_str: return "5° de Primaria"
    if "6" in grado_str: return "6° de Primaria"
    return "2° de Primaria"

# ==============================================================================
# FUNCIONES DE LECTURA PARA COHERENCIA, BIBLIOTECA EF Y NÓMINA EXCEL
# ==============================================================================
def extraer_texto_docx(archivo_subido) -> str:
    """Extrae párrafos y tablas de una Unidad o Proyecto en Word (.docx)."""
    doc = docx.Document(archivo_subido)
    contenido = []
    for p in doc.paragraphs:
        if p.text.strip():
            contenido.append(p.text.strip())
    for tabla in doc.tables:
        for fila in tabla.rows:
            celdas = [c.text.strip().replace("\n", " ") for c in fila.cells]
            contenido.append(" | ".join(celdas))
    return "\n".join(contenido)

def extraer_texto_pdf(archivo_subido, max_paginas=25) -> str:
    """Extrae texto de archivos PDF (Unidad previa o libros de Educación Física)."""
    reader = pypdf.PdfReader(archivo_subido)
    texto = []
    for page in reader.pages[:max_paginas]:
        t = page.extract_text()
        if t:
            texto.append(t)
    return "\n".join(texto)

def leer_biblioteca_local(carpeta="biblioteca_ef", max_paginas_por_libro=12) -> str:
    """Lee automáticamente libros PDF guardados en la carpeta 'biblioteca_ef' de GitHub."""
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
                        fragmentos.append(f"--- LIBRO DE BIBLIOTECA ({nombre}) ---\n{txt[:5000]}")
            except Exception:
                pass
    return "\n\n".join(fragmentos)

def extraer_nomina_excel(archivo_excel) -> str:
    """Extrae los nombres de estudiantes desde un archivo Excel (.xlsx)."""
    wb = openpyxl.load_workbook(archivo_excel, data_only=True)
    sheet = wb.active
    estudiantes = []
    idx = 1
    palabras_ignorar = ["APELLIDOS", "NOMBRES", "N°", "ORDEN", "GRADO", "LISTA", "SECCION", "SECCIÓN", "ESTUDIANTE"]
    for row in sheet.iter_rows(values_only=True):
        fila_txt = [str(c).strip() for c in row if c is not None and str(c).strip() != ""]
        if fila_txt:
            posibles_nombres = [x for x in fila_txt if not x.isdigit() and len(x) > 3]
            if posibles_nombres:
                nombre_completo = " ".join(posibles_nombres)
                if not any(k in nombre_completo.upper() for k in palabras_ignorar):
                    estudiantes.append(f"{idx}. {nombre_completo}")
                    idx += 1
    return "\n".join(estudiantes)

# ==============================================================================
# CONFIGURACIÓN DE PÁGINA Y CSS MEJORADO PARA ALTA VISIBILIDAD DE BOTONES
# ==============================================================================
st.set_page_config(
    page_title="PlanificaEF Primaria - Plataforma de Educación Física",
    page_icon="⚽",
    layout="wide"
)

st.markdown("""
<style>
    header, footer, [data-testid="stHeader"], [data-testid="stDecoration"], 
    [data-testid="stStatusWidget"], [data-testid="stViewerBadge"], 
    [data-testid="manage-app-button"], .stAppDeployButton, .viewerBadge_container__1613n {
        display: none !important;
        visibility: hidden !important;
        opacity: 0 !important;
    }
    
    html, body, [data-testid="stAppViewContainer"], .stApp {
        background-color: #F8FAFC !important;
        color: #0F172A !important;
    }
    
    .block-container {
        padding-top: 1.2rem !important;
        padding-bottom: 1rem !important;
    }
    
    .main-header {
        font-size: 2.2rem;
        color: #1E3A8A;
        text-align: center;
        font-weight: 800;
        margin-bottom: 0.2rem;
    }
    .sub-header {
        font-size: 1.05rem;
        color: #4B5563;
        text-align: center;
        margin-bottom: 1.5rem;
    }

    .stTextInput input, .stTextArea textarea, .stSelectbox [data-baseweb="select"] {
        background-color: #FFFFFF !important;
        color: #0F172A !important;
        border: 1px solid #94A3B8 !important;
        border-radius: 8px !important;
    }

    /* ESTILOS DE ALTO CONTRASTE Y LEGIBILIDAD PARA BOTONES DE HERRAMIENTAS */
    div.st-key-btn_unidad > button {
        background: linear-gradient(135deg, #7C3AED 0%, #5B21B6 100%) !important;
        background-color: #7C3AED !important;
        border: 2px solid #6D28D9 !important;
        border-radius: 12px !important;
        box-shadow: 0 4px 14px rgba(124, 58, 237, 0.4) !important;
        transition: all 0.3s ease !important;
    }
    div.st-key-btn_unidad > button:hover {
        transform: translateY(-2px) !important;
        box-shadow: 0 6px 18px rgba(124, 58, 237, 0.6) !important;
    }

    div.st-key-btn_proyecto > button {
        background: linear-gradient(135deg, #059669 0%, #047857 100%) !important;
        background-color: #059669 !important;
        border: 2px solid #047857 !important;
        border-radius: 12px !important;
        box-shadow: 0 4px 14px rgba(5, 150, 105, 0.4) !important;
        transition: all 0.3s ease !important;
    }
    div.st-key-btn_proyecto > button:hover {
        transform: translateY(-2px) !important;
        box-shadow: 0 6px 18px rgba(5, 150, 105, 0.6) !important;
    }

    div.st-key-btn_sesion > button {
        background: linear-gradient(135deg, #2563EB 0%, #1D4ED8 100%) !important;
        background-color: #2563EB !important;
        border: 2px solid #1D4ED8 !important;
        border-radius: 12px !important;
        box-shadow: 0 4px 14px rgba(37, 99, 235, 0.4) !important;
        transition: all 0.3s ease !important;
    }
    div.st-key-btn_sesion > button:hover {
        transform: translateY(-2px) !important;
        box-shadow: 0 6px 18px rgba(37, 99, 235, 0.6) !important;
    }

    div.stButton > button:not([key="btn_unidad"]):not([key="btn_proyecto"]):not([key="btn_sesion"]) {
        background: linear-gradient(135deg, #1E40AF 0%, #1E3A8A 100%) !important;
        background-color: #1E40AF !important;
        border: 2px solid #1D4ED8 !important;
        border-radius: 12px !important;
        padding: 0.75rem 1.5rem !important;
        box-shadow: 0 4px 16px rgba(30, 64, 175, 0.5) !important;
        transition: all 0.3s ease !important;
    }
    div.stButton > button:not([key="btn_unidad"]):not([key="btn_proyecto"]):not([key="btn_sesion"]):hover {
        background: linear-gradient(135deg, #2563EB 0%, #1E40AF 100%) !important;
        transform: translateY(-2px) !important;
        box-shadow: 0 6px 20px rgba(37, 99, 235, 0.7) !important;
    }

    div.stButton > button,
    div.stButton > button *,
    div.stButton > button p,
    div.stButton > button span,
    div.stButton > button div {
        color: #FFFFFF !important;
        font-weight: 800 !important;
        font-size: 1.05rem !important;
        text-shadow: 0px 1px 3px rgba(0, 0, 0, 0.6) !important;
    }
</style>
""", unsafe_allow_html=True)

st.markdown('<div class="main-header">⚽ PlanificaEF - Plataforma de Educación Física</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-header">Sistema de Planificación Curricular Especializado en Educación Física Primaria (CNEB - MINEDU)</div>', unsafe_allow_html=True)

# ==============================================================================
# CONTROL DE ACCESO
# ==============================================================================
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

MEMORIA PERSISTENTE (INCLUYE MEMORIA DE UNIDAD/PROYECTO GENERADO)

if 'resultado_md' not in st.session_state:
st.session_state['resultado_md'] = None
if 'tipo_doc_generado' not in st.session_state:
st.session_state['tipo_doc_generado'] = None
if 'fname_clean' not in st.session_state:
st.session_state['fname_clean'] = None
if 'tipo_documento' not in st.session_state:
st.session_state['tipo_documento'] = "Unidad de Aprendizaje"
if 'unidad_proyecto_memoria' not in st.session_state:
st.session_state['unidad_proyecto_memoria'] = ""

SIDEBAR CON MODELOS ESTABLES DE GOOGLE STUDIO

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

OPCIONES DE MODELOS OFICIALES Y ACTIVOS EN GOOGLE AI STUDIO

model_choice = st.sidebar.selectbox(
"Modelo de Gemini:",
[
"gemini-2.5-flash",
"gemini-2.0-flash",
"gemini-2.5-pro",
"gemini-2.0-flash-lite",
"gemini-3.5-flash-lite",
"gemini-3.7-flash"
]
)

==============================================================================


HERRAMIENTAS DE EDUCACIÓN FÍSICA


==============================================================================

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
"Unidad de Aprendizaje": "#7C3AED",
"Proyecto de Aprendizaje": "#059669",
"Sesión de Aprendizaje de Ed. Física": "#2563EB"
}
banner_color = COLOR_MAP.get(tipo_documento, "#7C3AED")
st.markdown(f"""

📍 Área Exclusiva: EDUCACIÓN FÍSICA | Herramienta: {tipo_documento.upper()}

""", unsafe_allow_html=True)

==============================================================================


CONVERTIDOR DE MARKDOWN A WORD TIPO AFICHE COLORIDO (APTOS 10.5 PT JUSTIFICADO)


==============================================================================

def format_run_aptos(run, font_size=Pt(10.5), color_rgb=None, bold=False):
"""Aplica fuente Aptos e idioma Español (Perú) mediante atributos y XML."""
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
# Establecer idioma Español (Perú)
lang = rPr.find(qn('w:lang'))
if lang is None:
lang = OxmlElement('w:lang')
rPr.append(lang)
lang.set(qn('w:val'), 'es-PE')
lang.set(qn('w:eastAsia'), 'es-PE')
lang.set(qn('w:bidi'), 'es-PE')
def limpiar_texto_asteriscos(text: str) -> str:
"""Elimina secuencias como '* ', asteriscos sueltos o residuales de la redacción."""
if not text:
return ""
text = re.sub(r'*\s+*', ' ', text)
text = text.replace('', '')
text = re.sub(r'(?<!*)*(?!*)', '', text)
text = re.sub(r'**\s***', '', text)
return text
COLOR_LLAMATIVO = RGBColor(29, 78, 216)  # Azul Real llamativo y enérgico
COLOR_SUBTITULOS = RGBColor(30, 64, 175)  # Color uniforme para subtítulos y sub-subtítulos
def add_formatted_text(paragraph, text, font_size=Pt(10.5), font_color=RGBColor(30, 41, 59), bold_color=COLOR_LLAMATIVO):
"""Añade texto procesando negritas (**), en fuente Aptos 10.5, justificado, sin espacio posterior y sin asteriscos."""
paragraph.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
paragraph.paragraph_format.space_after = Pt(0)
paragraph.paragraph_format.space_before = Pt(0)
text_limpio = limpiar_texto_asteriscos(text)
if text_limpio.count('') % 2 != 0:
text_limpio = text_limpio.replace('', '')
parts = re.split(r'(**.?**)', text_limpio)
for part in parts:
if not part:
continue
if part.startswith('') and part.endswith(''):
clean_part = part[2:-2].replace('', '').strip()
if clean_part:
run = paragraph.add_run(clean_part)
format_run_aptos(run, font_size=font_size, color_rgb=bold_color, bold=True)
else:
clean_part = part.replace('*', '')
if clean_part:
run = paragraph.add_run(clean_part)
format_run_aptos(run, font_size=font_size, color_rgb=font_color, bold=False)
def set_cell_background(cell, fill_hex):
"""Establece sombreado de color de fondo en una celda de tabla."""
tcPr = cell._tc.get_or_add_tcPr()
shd = tcPr.find(qn('w:shd'))
if shd is not None:
tcPr.remove(shd)
shading_elm = OxmlElement('w:shd')
shading_elm.set(qn('w:val'), 'clear')
shading_elm.set(qn('w:color'), 'auto')
shading_elm.set(qn('w:fill'), fill_hex)
tcPr.append(shading_elm)
def set_cell_margins(cell, top=100, bottom=100, left=140, right=140):
"""Configura márgenes internos de celda para estilo afiche compacto y limpio."""
tcPr = cell._tc.get_or_add_tcPr()
tcMar = OxmlElement('w:tcMar')
for m_name, val in [('w:top', top), ('w:bottom', bottom), ('w:left', left), ('w:right', right)]:
node = OxmlElement(m_name)
node.set(qn('w:w'), str(val))
node.set(qn('w:type'), 'dxa')
tcMar.append(node)
tcPr.append(tcMar)
def set_table_borders(table, color="93C5FD", sz="8", val="single"):
"""Bordes en 1 punto (sz='8' equivale a 1 pt en Word) para tablas tipo afiche."""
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
"""Añade fondo de color a un párrafo tipo banner de afiche."""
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
style.font.size = Pt(10.5)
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
AFICHE_THEMES = [
{"header": "1E40AF", "text": RGBColor(255, 255, 255), "alt": "F0F7FF", "border": "93C5FD"},
{"header": "059669", "text": RGBColor(255, 255, 255), "alt": "F0FDF4", "border": "86EFAC"},
{"header": "7C3AED", "text": RGBColor(255, 255, 255), "alt": "FAF5FF", "border": "C4B5FD"},
{"header": "D97706", "text": RGBColor(255, 255, 255), "alt": "FFFBEB", "border": "FCD34D"},
{"header": "0891B2", "text": RGBColor(255, 255, 255), "alt": "ECFEFF", "border": "67E8F9"},
{"header": "DC2626", "text": RGBColor(255, 255, 255), "alt": "FEF2F2", "border": "FCA5A5"}
]
table_count = 0
for section in doc.sections:
section.top_margin = Inches(0.6)
section.bottom_margin = Inches(0.6)
section.left_margin = Inches(0.6)
section.right_margin = Inches(0.6)
if es_horizontal:
section.orientation = WD_ORIENT.LANDSCAPE
section.page_width = Inches(11.69)
section.page_height = Inches(8.27)
else:
section.orientation = WD_ORIENT.PORTRAIT
section.page_width = Inches(8.27)
section.page_height = Inches(11.69)
lines = md_text.split('\n')
in_table = False
table_data = []
def render_table(t_data, theme):
rows = len(t_data)
cols = max(len(r) for r in t_data) if rows > 0 else 0
if rows > 0 and cols > 0:
t = doc.add_table(rows=rows, cols=cols)
t.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(t, color=theme["border"], sz="8", val="single")
for r_idx, row_cells in enumerate(t_data):
is_header = (r_idx == 0)
row_bg = theme["header"] if is_header else (theme["alt"] if r_idx % 2 == 1 else "FFFFFF")
for c_idx, cell_value in enumerate(row_cells):
if c_idx < cols:
cell = t.cell(r_idx, c_idx)
set_cell_background(cell, row_bg)
set_cell_margins(cell, top=90, bottom=90, left=130, right=130)
p_cell = cell.paragraphs[0]
p_cell.text = ""
p_cell.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
p_cell.paragraph_format.space_after = Pt(0)
p_cell.paragraph_format.space_before = Pt(0)
cell_clean = limpiar_texto_asteriscos(cell_value)
if is_header:
add_formatted_text(p_cell, cell_clean, font_size=Pt(10.0), font_color=theme["text"], bold_color=theme["text"])
for r in p_cell.runs:
r.font.bold = True
else:
add_formatted_text(p_cell, cell_clean, font_size=Pt(10.0), font_color=RGBColor(30, 41, 59), bold_color=COLOR_LLAMATIVO)
for line in lines:
line_str = line.strip()
line_str = re.sub(r'<br\s*/?>', ' ', line_str)
line_str = limpiar_texto_asteriscos(line_str)
if line_str.startswith('|') and line_str.endswith('|'):
in_table = True
if re.match(r'^|[\s:-|]+|$', line_str):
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
is_inicio = bool(re.search(r'\bINICIO\b', line_upper) and any(k in line_upper for k in ['APROX', 'MIN', 'MOMENTO', '1.', 'I.', ':']) or line_upper.startswith(('# INICIO', '## INICIO', '### INICIO', '- INICIO', 'INICIO')))
is_desarrollo = bool(re.search(r'\bDESARROLLO\b', line_upper) and any(k in line_upper for k in ['APROX', 'MIN', 'MOMENTO', '2.', 'II.', ':']) or line_upper.startswith(('# DESARROLLO', '## DESARROLLO', '### DESARROLLO', '- DESARROLLO', 'DESARROLLO')))
is_cierre = bool(re.search(r'\bCIERRE\b', line_upper) and any(k in line_upper for k in ['APROX', 'MIN', 'MOMENTO', '3.', 'III.', ':']) or line_upper.startswith(('# CIERRE', '## CIERRE', '### CIERRE', '- CIERRE', 'CIERRE')))
if is_inicio:
p = doc.add_paragraph()
set_paragraph_shading(p, "DBEAFE")
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
p.paragraph_format.space_after = Pt(0)
p.paragraph_format.space_before = Pt(3)
clean_t = re.sub(r'^[#-•\s]+', '', line_str).replace('*', '').strip()
run = p.add_run(f" 🚀  {clean_t} ")
format_run_aptos(run, font_size=Pt(11.5), color_rgb=RGBColor(30, 64, 175), bold=True)
continue
if is_desarrollo:
p = doc.add_paragraph()
set_paragraph_shading(p, "DCFCE7")
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
p.paragraph_format.space_after = Pt(0)
p.paragraph_format.space_before = Pt(3)
clean_t = re.sub(r'^[#-•\s]+', '', line_str).replace('*', '').strip()
run = p.add_run(f" ⚡  {clean_t} ")
format_run_aptos(run, font_size=Pt(11.5), color_rgb=RGBColor(5, 150, 105), bold=True)
continue
if is_cierre:
p = doc.add_paragraph()
set_paragraph_shading(p, "FCE7F3")
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
p.paragraph_format.space_after = Pt(0)
p.paragraph_format.space_before = Pt(3)
clean_t = re.sub(r'^[#-•\s]+', '', line_str).replace('*', '').strip()
run = p.add_run(f" 🏁  {clean_t} ")
format_run_aptos(run, font_size=Pt(11.5), color_rgb=RGBColor(157, 23, 77), bold=True)
continue
heading_match = re.match(r'^(#{1,6})\s*(.)$', line_str)
if heading_match:
hashes = heading_match.group(1)
title_text = heading_match.group(2).strip().replace('', '')
level = len(hashes)
p = doc.add_paragraph()
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
p.paragraph_format.space_after = Pt(0)
p.paragraph_format.space_before = Pt(2)
if level == 1:
set_paragraph_shading(p, "1E3A8A")
run = p.add_run(f" ⚽  {title_text}  ")
format_run_aptos(run, font_size=Pt(13.0), color_rgb=RGBColor(255, 255, 255), bold=True)
elif level == 2:
run = p.add_run(f"📌 {title_text}")
format_run_aptos(run, font_size=Pt(12.0), color_rgb=COLOR_SUBTITULOS, bold=True)
elif level in [3, 4]:
run = p.add_run(f"➤ {title_text}")
format_run_aptos(run, font_size=Pt(11.0), color_rgb=COLOR_SUBTITULOS, bold=True)
else:
run = p.add_run(f"• {title_text}")
format_run_aptos(run, font_size=Pt(10.5), color_rgb=COLOR_SUBTITULOS, bold=True)
continue
if line_str.startswith('>'):
clean_quote = re.sub(r'^>\s*', '', line_str).replace('*', '')
p = doc.add_paragraph()
set_paragraph_shading(p, "F1F5F9")
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
p.paragraph_format.space_after = Pt(0)
p.paragraph_format.space_before = Pt(0)
add_formatted_text(p, clean_quote, font_size=Pt(10.5), font_color=RGBColor(15, 23, 42), bold_color=COLOR_LLAMATIVO)
continue
if line_str.startswith('• ') or line_str.startswith('- '):
p = doc.add_paragraph()
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
p.paragraph_format.space_after = Pt(0)
p.paragraph_format.space_before = Pt(0)
bullet_run = p.add_run("▸ ")
format_run_aptos(bullet_run, font_size=Pt(10.5), color_rgb=RGBColor(37, 99, 235), bold=True)
clean_bullet = line_str[2:].strip()
add_formatted_text(p, clean_bullet, font_size=Pt(10.5), bold_color=COLOR_LLAMATIVO)
elif line_str != "":
p = doc.add_paragraph()
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
p.paragraph_format.space_after = Pt(0)
p.paragraph_format.space_before = Pt(0)
add_formatted_text(p, line_str, font_size=Pt(10.5), bold_color=COLOR_LLAMATIVO)
if in_table and table_data:
table_count += 1
theme_sel = AFICHE_THEMES[(table_count - 1) % len(AFICHE_THEMES)]
render_table(table_data, theme_sel)
in_table = False
table_data = []
buffer = io.BytesIO()
doc.save(buffer)
buffer.seek(0)
return buffer

==============================================================================


FORMULARIO DE DATOS


==============================================================================

st.subheader(f"📝 Configuración de Datos para Educación Física: {tipo_documento}")
c1, c2, c3 = st.columns(3)
with c1:
dre_ugel = st.text_input("DRE / UGEL:", "Ica / Ica")
ie_nombre = st.text_input("Institución Educativa:", "N.° 22314 'Vicenta Aquije de Huamán'")
with c2:
director = st.text_input("Directora:", "Prof. Luisa Ruth Aronés Herrera")
docente = st.text_input("Docente de Educación Física:", "Mario A. García Torres")
with c3:
if tipo_documento == "Unidad de Aprendizaje":
ciclo_seleccionado_str = st.selectbox(
"Ciclo CNEB:",
["III Ciclo (1° y 2° Grado)", "IV Ciclo (3° y 4° Grado)", "V Ciclo (5° y 6° Grado)"],
index=0
)
ciclo_actual = ciclo_seleccionado_str.split(" (")[0]
if "III" in ciclo_actual:
grado_1_ciclo_str = "1er Grado"
grado_2_ciclo_str = "2do Grado"
grado_1_cneb = "1° de Primaria"
grado_2_cneb = "2° de Primaria"
elif "IV" in ciclo_actual:
grado_1_ciclo_str = "3er Grado"
grado_2_ciclo_str = "4to Grado"
grado_1_cneb = "3° de Primaria"
grado_2_cneb = "4° de Primaria"
else:
grado_1_ciclo_str = "5to Grado"
grado_2_ciclo_str = "6to Grado"
grado_1_cneb = "5° de Primaria"
grado_2_cneb = "6° de Primaria"
grado_seccion = f"{grado_1_ciclo_str} y {grado_2_ciclo_str}"
st.info(f"Ciclo Seleccionado: {ciclo_actual}")
grado_normalizado_cneb = None
else:
grado_seccion = st.selectbox("Grado y Sección:", ["1er Grado A", "2do Grado A", "3er Grado A", "4to Grado A", "5to Grado A", "6to Grado A"], index=1)
grado_normalizado_cneb = normalizar_grado_cneb(grado_seccion)
ciclo_actual = obtener_ciclo_primaria(grado_normalizado_cneb)
st.info(f"Ciclo CNEB Detectado: {ciclo_actual} | Grado CNEB: {grado_normalizado_cneb}")

VARIABLES GLOBALES DE CONTEXTO PARA COHERENCIA E INNOVACIÓN

contexto_unidad_extraido = ""
contexto_libros_extraido = ""
lista_estudiantes_extraida = ""
usar_busqueda_red = True

VARIABLES ESPECÍFICAS PARA CADA HERRAMIENTA

if tipo_documento == "Sesión de Aprendizaje de Ed. Física":
# ==========================================================================
# NUEVO MÓDULO: VENTANA DE COHERENCIA SECUENCIAL + BIBLIOTECA + NÓMINA
# ==========================================================================
with st.expander("🔗 1. VENTANA DE COHERENCIA: Cargar Unidad o Proyecto Previo (Recomendado)", expanded=True):
archivo_unidad_previa = st.file_uploader(
"Sube el archivo Word (.docx) o PDF (.pdf) de tu Unidad o Proyecto para extraer la secuencia exacta de esta sesión:",
type=["docx", "pdf"],
help="La plataforma leerá las sesiones anteriores y posteriores de tu Unidad/Proyecto para continuar la secuencia exacta."
)
if archivo_unidad_previa is not None:
if archivo_unidad_previa.name.lower().endswith(".docx"):
contexto_unidad_extraido = extraer_texto_docx(archivo_unidad_previa)
else:
contexto_unidad_previa_txt = extraer_texto_pdf(archivo_unidad_previa, max_paginas=30)
contexto_unidad_extraido = contexto_unidad_previa_txt
st.success(f"✅ Unidad/Proyecto cargado: {archivo_unidad_previa.name} ({len(contexto_unidad_extraido)} caracteres analizados para coherencia).")
elif st.session_state.get("unidad_proyecto_memoria"):
usar_memoria = st.checkbox(
"♻️ Usar automáticamente la última Unidad/Proyecto generada en esta sesión",
value=True
)
if usar_memoria:
contexto_unidad_extraido = st.session_state["unidad_proyecto_memoria"]
st.info("📌 Conectado con la última Unidad/Proyecto generada arriba.")
col_lib, col_est = st.columns(2)
with col_lib:
with st.expander("📚 2. BIBLIOTECA DE INNOVACIÓN (Libros EF + Red)", expanded=True):
libros_subidos = st.file_uploader(
"Sube libros o manuales de Educación Física, juegos motores o deportes (.pdf):",
type=["pdf"],
accept_multiple_files=True,
help="La IA extraerá juegos modernos y metodologías lúdicas de estos libros."
)
texto_libros_local = leer_biblioteca_local("biblioteca_ef")
fragmentos_subidos = []
if libros_subidos:
for libro in libros_subidos:
txt_l = extraer_texto_pdf(libro, max_paginas=15)
fragmentos_subidos.append(f"--- LIBRO: {libro.name} ---\n{txt_l[:6000]}")
contexto_libros_extraido = "\n\n".join(
[x for x in [texto_libros_local, "\n\n".join(fragmentos_subidos)] if x.strip()]
)
if contexto_libros_extraido:
st.success("📖 Libros de Educación Física cargados y listos para innovar tus actividades.")
usar_busqueda_red = st.checkbox(
"🌐 Innovar también buscando juegos modernos y dinámicas en la red (Google)",
value=True
)
with col_est:
with st.expander("📋 3. PADRÓN DE ESTUDIANTES (Opcional)", expanded=True):
archivo_excel = st.file_uploader(
"Sube tu lista de estudiantes (.xlsx) para llenar la Lista de Cotejo con nombres reales:",
type=["xlsx"]
)
if archivo_excel is not None:
lista_estudiantes_extraida = extraer_nomina_excel(archivo_excel)
total_alum = len(lista_estudiantes_extraida.splitlines())
st.success(f"👩‍🎓 Nómina cargada: {total_alum} estudiantes detectados.")
st.markdown("---")
f1, f2, f3 = st.columns(3)
with f1:
num_doc = st.text_input("N.° de Sesión (Según tu Unidad/Proyecto):", "01")
with f2:
fecha_sugerida = st.text_input("Fecha:", "22 de junio de 2026")
with f3:
duracion_sesion = st.selectbox("Duración de la Clase:", ["45 minutos", "90 minutos", "135 minutos"], index=1)
st.markdown("##### 📌 Configuración Pedagógica de la Sesión")
titulo_sesion_input = st.text_input(
"Título de la Actividad / Sesión de Clase (Si subiste Unidad, déjalo en blanco para que lo tome exactamente de ella):",
value="",
placeholder="Dejar en blanco si subiste una Unidad/Proyecto, o escribe un título..."
)
col_s1, col_s2 = st.columns(2)
with col_s1:
comps_seleccionadas = st.multiselect(
"Competencia(s) a Trabajar:",
list(CAPACIDADES_CNEB.keys()),
default=["Se desenvuelve de manera autónoma a través de su motricidad"]
)
capacidades_disponibles = []
for comp in comps_seleccionadas:
for cap in CAPACIDADES_CNEB.get(comp, []):
capacidades_disponibles.append(f"{comp}: {cap}")
capacidades_seleccionadas = st.multiselect(
"Capacidad(es) a Utilizar (Se actualizan según la competencia):",
options=capacidades_disponibles,
default=capacidades_disponibles,
help="Selecciona las capacidades que se trabajarán en esta sesión."
)
estandar_custom = st.text_area(
"Estándar de la Competencia (Opcional - En blanco toma de Unidad o cneb_datos.py):",
value="",
height=65,
placeholder=f"En blanco para usar el estándar de tu Unidad o del {ciclo_actual}..."
)
desempeno_custom = st.text_area(
"Desempeño Precisado del Grado (Opcional - En blanco toma de Unidad o cneb_datos.py):",
value="",
height=65,
placeholder=f"En blanco para usar el desempeño precisado de tu Unidad o de {grado_normalizado_cneb}..."
)
with col_s2:
tipo_motivacion = st.selectbox(
"Tipo de Motivación para el Inicio de la Clase:",
["A través de una actividad física", "A través de una imagen", "A través de una historia"],
index=0
)
criterios_custom = st.text_area(
"Criterios de Evaluación (Opcional - En blanco toma de Unidad o automático):",
value="",
height=65,
placeholder="En blanco para extraer los 3 criterios exactos de tu Unidad..."
)
evidencia_custom = st.text_input(
"Evidencia de Aprendizaje (Opcional - En blanco toma de Unidad o automático):",
value="",
placeholder="En blanco para extraer la evidencia de tu Unidad..."
)
st.markdown("##### 🎒 Cuadro de Recursos y Materiales a Utilizar en la Sesión:")
col_mat1, col_mat2 = st.columns(2)
with col_mat1:
materiales_patio = st.text_area(
"⚽ Materiales Deportivos y del Patio:",
value="Conos, aros, balones, silbato, tiza para delimitar el patio, colchonetas.",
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
problema_contexto = f"Sesión N.° {num_doc} extraída de la Unidad/Proyecto cargado por el docente"
else:
problema_contexto = "Desarrollo de nociones espaciales, coordinación motriz y convivencia en juegos de Educación Física."
else:  # Unidad o Proyecto EF
desempeno_custom = ""
with st.expander("📚 BIBLIOTECA DE INNOVACIÓN PARA LA UNIDAD / PROYECTO (Opcional)", expanded=False):
libros_subidos_up = st.file_uploader(
"Sube libros o manuales de Educación Física (.pdf) para inspirar los títulos y secuencia de juegos:",
type=["pdf"],
accept_multiple_files=True
)
texto_libros_local = leer_biblioteca_local("biblioteca_ef")
fragmentos_up = []
if libros_subidos_up:
for libro in libros_subidos_up:
txt_l = extraer_texto_pdf(libro, max_paginas=12)
fragmentos_up.append(f"--- LIBRO: {libro.name} ---\n{txt_l[:5000]}")
contexto_libros_extraido = "\n\n".join(
[x for x in [texto_libros_local, "\n\n".join(fragmentos_up)] if x.strip()]
)
usar_busqueda_red = st.checkbox(
"🌐 Permitir consulta de tendencias lúdicas y predeportivas en la red",
value=True
)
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

==============================================================================


PROMPTS ESPECIALIZADOS QUE LEEN DE cneb_datos.py + COHERENCIA + LIBROS EF


==============================================================================

def generar_prompt_unidad_ef_10_secciones():
cneb_datos_text = ""
for comp_nombre, comp_info in CNEB_PRIMARIA.items():
est_txt = comp_info["estandares"].get(ciclo_actual, "")
des_list_g1 = comp_info["desempenos"].get(grado_1_cneb, [])
des_list_g2 = comp_info["desempenos"].get(grado_2_cneb, [])
cneb_datos_text += f"\n\nCOMPETENCIA: {comp_nombre}\nESTÁNDAR OFICIAL ({ciclo_actual}):\n{est_txt}"
cneb_datos_text += f"\nDESEMPEÑOS OFICIALES ({grado_1_ciclo_str}):\n" + "\n".join(des_list_g1)
cneb_datos_text += f"\nDESEMPEÑOS OFICIALES ({grado_2_ciclo_str}):\n" + "\n".join(des_list_g2)
total_sesiones_unidad = duracion_semanas * sesiones_por_semana
bloque_libros = ""
if contexto_libros_extraido.strip():
bloque_libros = f"""
📚 BIBLIOTECA DE EDUCACIÓN FÍSICA DEL DOCENTE (Úsala para proponer sesiones lúdicas, deportivas y progresivas):
"""
{contexto_libros_extraido}
"""
"""
return f"""
Actúa como un especialista en currículo educativo peruano y docente experto en el área de Educación Física para Educación Básica Regular (CNEB).
Tu tarea es elaborar una UNIDAD DE APRENDIZAJE completa para el CICLO COMPLETO, con una MATRIZ DE PLANIFICACIÓN y una SECUENCIA DE SESIONES diferenciada para cada grado, asegurando una progresión lógica de actividades donde el juego y el deporte sean el medio principal para aprender.
{bloque_libros}
🚨 REGLAS CRÍTICAS DE COMPLETITUD Y ESTRUCTURA POR CICLO (OBLIGATORIO LLEGAR HASTA LA SECCIÓN X):
1. FINALIZA EL DOCUMENTO OBLIGATORIAMENTE HASTA LA SECCIÓN X (RECURSOS Y FIRMAS).
2. EN LA SECCIÓN VIII (MATRIZ DE PLANIFICACIÓN), genera DOS PLANIFICACIONES COMPLETAS: una para {grado_1_ciclo_str} y otra para {grado_2_ciclo_str}. Dentro de cada una, agrupa las sesiones por competencia (C1, C2, C3), encabezando cada grupo con su estándar resaltando con negrita lo evaluado.
3. EN LA SECCIÓN IX (SECUENCIA DE SESIONES), genera DOS SECUENCIAS COMPLETAS: una tabla para {grado_1_ciclo_str} y otra para {grado_2_ciclo_str}. En la columna "Propósito de la actividad", detalla claramente la secuencia de juegos/actividades centrales que se trabajarán en esa sesión para que luego sirva de guía exacta al generar cada sesión individual.
4. Usa los DESEMPEÑOS ESPECÍFICOS del grado correspondiente para cada matriz.
5. REGLA OBLIGATORIA DE CRITERIOS: Para cada sesión individual de la matriz, debes formular OBLIGATORIAMENTE EXACTAMENTE 3 CRITERIOS DE EVALUACIÓN claros, observables y medibles. Cada criterio debe estar redactado de forma fluida e integrada (Acción + Contenido + Condición) pero SIN ESCRIBIR NI MOSTRAR VISIBLEMENTE las palabras/etiquetas 'Acción:', 'Contenido:' ni 'Condición:' (debe ser una sola oración continua por criterio).
6. Usa la fórmula para la formulación de títulos de las sesiones: "¡Verbo en plural + acción directa + reto físico!", Sin metáforas, sin fantasía. El lenguaje debe ser sencillo, claro y de fácil lectura (evita tecnicismos abstractos como "patrones de locomoción" o "segmentos corporales" en el título).
DATOS OFICIALES EXTRAÍDOS DE cneb_datos.py PARA ESTA UNIDAD ({ciclo_actual}):
{cneb_datos_text}
DATOS PARA LA GENERACIÓN:
• N° de Unidad: Unidad N° {num_doc}
• Ciclo / Grados: {ciclo_actual} - ({grado_1_ciclo_str} y {grado_2_ciclo_str})
• Nombre de la IE: {ie_nombre}
• Nombre del Docente: {docente}
• Nombre del Director(a): {director}
• Duración / Fechas: {duracion_semanas} semanas ({total_sesiones_unidad} sesiones en total) - ({fechas_duracion})
• Tema central / Problemática a abordar: {problema_contexto}
• Producto de la Unidad: {producto_unidad}
ESTRUCTURA OBLIGATORIA DE LA UNIDAD DE APRENDIZAJE:
(Desarrolla las Secciones I a VII de manera general para el ciclo)
1. TÍTULO DE LA UNIDAD
2. II. DATOS INFORMATIVOS
3. III. SITUACIÓN SIGNIFICATIVA
• Contextualizar la realidad motriz y de salud de los estudiantes relacionada con la problemática: {problema_contexto}.
• Plantear 3 preguntas retadoras/desafiantes asociadas a la solución motriz.
• Proponer la estrategia pedagógica para resolver el reto (circuitos, festivales lúdico-motores, juegos predeportivos, etc.).
4. IV. PRODUCTO DE LA UNIDAD
• Describir un desempeño práctico o un producto tangible/demostrable claro: {producto_unidad}.
5. V. ENFOQUES TRANSVERSALES
• Seleccionar 2 enfoques transversales del CNEB.
• Especificar en tabla 3 columnas Enfoque Transversal, Valor(es) y Acciones o Actitudes Observables adaptadas a Educación Física.
6. VI. COMPETENCIAS TRANSVERSALES
• Incluir en tabla 3 columnas "Gestiona su aprendizaje de manera autónoma" y "Se desenvuelve en entornos virtuales generados por las TIC" con sus respectivas Capacidades y Desempeños aplicados al área.
7. VII. ESTÁNDARES, COMPETENCIAS Y CAPACIDADES DEL ÁREA DE EDUCACIÓN FÍSICA
• Transcribir las 3 competencias oficiales del área con sus capacidades y estándares completos del ciclo correspondiente ({ciclo_actual}):
	• Competencia 1: Se desenvuelve de manera autónoma a través de su motricidad.
	• Competencia 2: Asume una vida saludable.
	• Competencia 3: Interactúa a través de sus habilidades sociomotrices.
8. VIII. MATRIZ DE PLANIFICACIÓN POR CICLO (ORGANIZADA POR GRADO Y COMPETENCIA)
A continuación, desarrolla las DOS planificaciones completas.

MATRIZ DE PLANIFICACIÓN PARA {grado_1_ciclo_str.upper()}

(Usa los desempeños de {grado_1_cneb})
COMPETENCIA 1: Se desenvuelve de manera autónoma a través de su motricidad
ESTÁNDAR CNEB COMPLETO ({ciclo_actual}): [Transcribe aquí el estándar COMPLETO de la Competencia 1]
| Sesiones de C1 | Competencia / Capacidad | Desempeño precisado completo (con negrita la parte movilizada) (de {grado_1_cneb}) | Criterios de Evaluación | Evidencia | Instrumento |
COMPETENCIA 2: Asume una vida saludable
ESTÁNDAR CNEB COMPLETO ({ciclo_actual}): [Transcribe aquí el estándar COMPLETO de la Competencia 2]
| Sesiones de C2 | Competencia / Capacidad | Desempeño precisado completo (con negrita la parte movilizada) (de {grado_1_cneb}) | Criterios de Evaluación | Evidencia | Instrumento |
COMPETENCIA 3: Interactúa a través de sus habilidades sociomotrices
ESTÁNDAR CNEB COMPLETO ({ciclo_actual}): [Transcribe aquí el estándar COMPLETO de la Competencia 3]
| Sesiones de C3 | Competencia / Capacidad | Desempeño precisado completo (con negrita la parte movilizada) (de {grado_1_cneb}) | Criterios de Evaluación | Evidencia | Instrumento |

MATRIZ DE PLANIFICACIÓN PARA {grado_2_ciclo_str.upper()}

(Usa los desempeños de {grado_2_cneb})
COMPETENCIA 1: Se desenvuelve de manera autónoma a través de su motricidad
ESTÁNDAR CNEB COMPLETO ({ciclo_actual}): [Transcribe aquí el estándar COMPLETO de la Competencia 1]
| Sesiones de C1 | Competencia / Capacidad | Desempeño precisado completo (con negrita la parte movilizada) (de {grado_2_cneb}) | Criterios de Evaluación | Evidencia | Instrumento |
COMPETENCIA 2: Asume una vida saludable
ESTÁNDAR CNEB COMPLETO ({ciclo_actual}): [Transcribe aquí el estándar COMPLETO de la Competencia 2]
| Sesiones de C2 | Competencia / Capacidad | Desempeño precisado completo (con negrita la parte movilizada) (de {grado_2_cneb}) | Criterios de Evaluación | Evidencia | Instrumento |
COMPETENCIA 3: Interactúa a través de sus habilidades sociomotrices
ESTÁNDAR CNEB COMPLETO ({ciclo_actual}): [Transcribe aquí el estándar COMPLETO de la Competencia 3]
| Sesiones de C3 | Competencia / Capacidad | Desempeño precisado completo (con negrita la parte movilizada) (de {grado_2_cneb}) | Criterios de Evaluación | Evidencia | Instrumento |
9. IX. SECUENCIA DE SESIONES (Diferenciada por Grado)
Genera DOS TABLAS DE SECUENCIA DE SESIONES completas e independientes, una para cada grado del ciclo.

SECUENCIA DE SESIONES PARA {grado_1_ciclo_str.upper()}

(Tabla completa con las {total_sesiones_unidad} sesiones para el primer grado del ciclo)
| N° | Título de la actividad | Propósito y secuencia de juegos clave | Representación gráfica |

SECUENCIA DE SESIONES PARA {grado_2_ciclo_str.upper()}

(Tabla completa con las {total_sesiones_unidad} sesiones, adaptando los títulos y propósitos para el segundo grado del ciclo para reflejar mayor complejidad)

| N° | Título de la actividad (adaptado) | Propósito y secuencia de juegos clave (adaptado) | Representación gráfica |

10. X. RECURSOS
• Recursos para el Docente, Recursos para el Estudiante.
• Fecha y espacio para firmas.
"""
def generar_prompt_proyecto_ef():
cneb_datos_text = ""
for comp_nombre, comp_info in CNEB_PRIMARIA.items():
est_txt = comp_info["estandares"].get(ciclo_actual, "")
des_list = comp_info["desempenos"].get(grado_normalizado_cneb, [])
cneb_datos_text += f"\n\nCOMPETENCIA: {comp_nombre}\nESTÁNDAR OFICIAL ({ciclo_actual}):\n{est_txt}\nDESEMPEÑOS OFICIALES ({grado_normalizado_cneb}):\n" + "\n".join(des_list)
total_sesiones_proyecto = duracion_semanas * sesiones_por_semana
bloque_libros = ""
if contexto_libros_extraido.strip():
bloque_libros = f"""
📚 BIBLIOTECA DE EDUCACIÓN FÍSICA DEL DOCENTE:
"""
{contexto_libros_extraido}
"""
"""
return f"""
Actúa como un Especialista Pedagógico experto en Educación Física del Ministerio de Educación de Perú (MINEDU). Tu tarea es diseñar un Proyecto de Aprendizaje completo bajo el enfoque por competencias del Currículo Nacional de la Educación Básica (CNEB), manteniendo de manera estricta y detallada una estructura formal sin cortar el documento al final.
{bloque_libros}
🚨 REGLAS CRÍTICAS DE COMPLETITUD Y SÍNTESIS EN TABLAS (OBLIGATORIO LLEGAR HASTA LA SECCIÓN IX):
1. DEBES DESARROLLAR EL PROYECTO COMPLETO LLEGANDO OBLIGATORIAMENTE HASTA LA SECCIÓN IX (RECURSOS Y MATERIALES Y FIRMAS DE DIRECTORA Y DOCENTE). QUEDA STRICTAMENTE PROHIBIDO CORTAR EL DOCUMENTO.
2. MANTÉN LAS RESPUESTAS Y TEXTOS DENTRO DE LAS CELDAS DE LAS TABLAS DE FORMA SINTÉTICA Y CONCISA (1 A 2 LÍNEAS POR CELDA) PARA GARANTIZAR QUE EL DOCUMENTO SE GENERE COMPLETO.
3. EN LA SECCIÓN VII (CUADRO CRONOLÓGICO DE SESIONES), DESARROLLA LAS {total_sesiones_proyecto} SESIONES ({duracion_semanas} semanas, {sesiones_por_semana} sesión(es) por semana) UNA POR UNA EN LA TABLA DE 3 COLUMNAS. ESTÁ PROHIBIDO USAR PUNTOS SUSPENSIVOS (...) O OMITIR SESIONES.
4. EN LA SECCIÓN VI (MATRIZ DE PROPÓSITOS), ORGANIZA LA MATRIZ COMPETENCIA POR COMPETENCIA (C1, C2, C3). Para cada competencia, coloca arriba su Estándar COMPLETO con negrita en lo utilizado, y en la tabla transcribe el Desempeño COMPLETO con negrita en lo movilizado y precisado, incluyendo OBLIGATORIAMENTE EXACTAMENTE 3 CRITERIOS DE EVALUACIÓN por cada sesión.
5. REGLA OBLIGATORIA DE CRITERIOS: Cada criterio debe estar redactado de forma fluida e integrada (Acción + Contenido + Condición) pero SIN ESCRIBIR NI MOSTRAR VISIBLEMENTE las palabras/etiquetas 'Acción:', 'Contenido:' ni 'Condición:' (debe ser una sola oración continua por criterio).
DATOS OFICIALES EXTRAÍDOS DE cneb_datos.py PARA ESTE PROYECTO ({grado_seccion} - {ciclo_actual}):
{cneb_datos_text}
DATOS PARA LA GENERACIÓN:
• N° de Proyecto: Proyecto N° {num_doc}
• DRE / UGEL: {dre_ugel}
• Institución Educativa: {ie_nombre}
• Nivel: Educación Primaria
• Ciclo: {ciclo_actual}
• Grado y Sección: {grado_seccion}
• Área Curricular: Educación Física
• Duración y Frecuencia: {duracion_semanas} semanas, {sesiones_por_semana} sesiones por semana = {total_sesiones_proyecto} sesiones en total ({fechas_duracion})
• Tema o Problemática Central: {problema_contexto}
• Producto Final: {producto_unidad}
ESTRUCTURA OBLIGATORIA DEL PROYECTO DE APRENDIZAJE DE EDUCACIÓN FÍSICA:
I. TÍTULO DEL PROYECTO
• Debe ser motivador, creativo, retador y entre comillas (Ejemplo: "¡CELEBRAMOS NUESTRA PERUANIDAD EN EL GRAN FESTIVAL LÚDICO-MOTOR!").
II. DATOS INFORMATIVOS
• DRE/UGEL, IE, Nivel, Ciclo, Grado y Sección, Área (Educación Física), Duración, N° de sesiones, Docente, Director(a).
III. SITUACIÓN SIGNIFICATIVA
Redacta una situación basada en un contexto real de la escuela en 4 bloques sintéticos:
• Contexto, Problema o necesidad ({problema_contexto}), Reto (2 a 3 preguntas) y Propósito.
IV. CUADRO DE ENFOQUES TRANSVERSALES
Elabora una tabla con 1 o 2 enfoques transversales más pertinentes (Enfoque, Valores, Actitudes observables).
V. CUADRO DE NEGOCIACIÓN Y PLANIFICACIÓN CON LOS ESTUDIANTES
Tabla sintética de 4 columnas (¿Qué queremos hacer?, ¿Cómo lo haremos?, ¿Qué necesitamos?, ¿Cómo nos daremos cuenta de que lo logramos?) con respuestas realistas de asamblea.
VI. CUADRO DE PROPÓSITOS DE APRENDIZAJE Y EVALUACIÓN MATRIZADA (ORGANIZADO COMPETENCIA POR COMPETENCIA)
Desarrolla 3 bloques independientes, UNO POR CADA COMPETENCIA DE EDUCACIÓN FÍSICA:
1. COMPETENCIA 1: Se desenvuelve de manera autónoma a través de su motricidadESTÁNDAR CNEB COMPLETO ({ciclo_actual}): [Texto íntegro del estándar del ciclo transcrito literalmente sin recortar, con negrita en la parte movilizada]
Tabla de la Competencia 1 (con las sesiones asociadas a esta competencia):| Sesión / Actividad | Desempeño CNEB Completo (con negrita) | EXACTAMENTE 3 Criterios de Evaluación por Sesión (Integrados sin etiquetas) | Evidencia de Aprendizaje | Instrumento de Evaluación |
2. COMPETENCIA 2: Asume una vida saludableESTÁNDAR CNEB COMPLETO ({ciclo_actual}): [Texto íntegro del estándar del ciclo transcrito literalmente sin recortar, con negrita en la parte movilizada]
Tabla de la Competencia 2 (con las sesiones asociadas a esta competencia):| Sesión / Actividad | Desempeño CNEB Completo (con negrita) | EXACTAMENTE 3 Criterios de Evaluación por Sesión (Integrados sin etiquetas) | Evidencia de Aprendizaje | Instrumento de Evaluación |
3. COMPETENCIA 3: Interactúa a través de sus habilidades sociomotricesESTÁNDAR CNEB COMPLETO ({ciclo_actual}): [Texto íntegro del estándar del ciclo transcrito literalmente sin recortar, con negrita en la parte movilizada]
Tabla de la Competencia 3 (con las sesiones asociadas a esta competencia):| Sesión / Actividad | Desempeño CNEB Completo (con negrita) | EXACTAMENTE 3 Criterios de Evaluación por Sesión (Integrados sin etiquetas) | Evidencia de Aprendizaje | Instrumento de Evaluación |
REGLA DEL DESEMPEÑO EN CADA TABLA: Copia el desempeño oficial completo del CNEB para {grado_seccion}, RESALTANDO EN NEGRITA lo utilizado y la precisión/contexto agregado.
VII. PLANIFICACIÓN CRONOLÓGICA DETALLADA DE LAS SESIONES
Desglosa secuencialmente las {total_sesiones_proyecto} sesiones. Tabla obligatoria de 3 COLUMNAS:
| Denominación de la sesión | Propósito detallado y secuencia de juegos clave | Representación gráfica |
• Denominación: Número y título motivador entre comillas.
• Propósito detallado: Síntesis clara que incluya calentamiento, juego práctico e higiene personal.
• Representación gráfica: Descripción breve de la imagen o esquema del patio.
VIII. PRODUCTOS DEL PROYECTO
• Producto Intangible / Práctico (Festival, Mini olimpiadas, Gincana).
• Producto Tangible ({producto_unidad}).
IX. RECURSOS Y MATERIALES
• Material deportivo, material reciclado, materiales de higiene.
• Espacios educativos y espacio para firmas de la Directora y Docente de Educación Física.
"""
def generar_prompt_sesion_ef():
comps_str = ", ".join(comps_seleccionadas) if comps_seleccionadas else "Se desenvuelve de manera autónoma a través de su motricidad"
cneb_datos_sesion_txt = ""
for comp in comps_seleccionadas:
if comp in CNEB_PRIMARIA:
est_oficial = CNEB_PRIMARIA[comp]["estandares"].get(ciclo_actual, "")
des_oficiales = CNEB_PRIMARIA[comp]["desempenos"].get(grado_normalizado_cneb, [])
cneb_datos_sesion_txt += f"\n\n--- COMPETENCIA: {comp} ---"
cneb_datos_sesion_txt += f"\nESTÁNDAR OFICIAL PARA {ciclo_actual}:\n{est_oficial}"
cneb_datos_sesion_txt += f"\nDESEMPEÑOS OFICIALES PARA {grado_normalizado_cneb}:\n" + "\n".join(des_oficiales)
if capacidades_seleccionadas:
cap_str = "\n".join([f"- {c}" for c in capacidades_seleccionadas])
else:
cap_str = "Generar automáticamente según la(s) competencia(s) elegida(s)"
est_str = estandar_custom.strip() if estandar_custom.strip() else f"Si se cargó una Unidad/Proyecto, extraer el Estándar de la Sesión N.° {num_doc}; de lo contrario, tomar literalmente el Estándar Oficial del {ciclo_actual} desde cneb_datos.py (resaltando en negrita la parte movilizada)."
desemp_str = desempeno_custom.strip() if desempeno_custom.strip() else f"Si se cargó una Unidad/Proyecto, extraer el Desempeño Precisado exacto de la Sesión N.° {num_doc}; de lo contrario, precisar el Desempeño Oficial de {grado_normalizado_cneb} desde cneb_datos.py."
crit_str = criterios_custom.strip() if criterios_custom.strip() else f"Si se cargó una Unidad/Proyecto, extraer los 3 Criterios exactos de la Sesión N.° {num_doc}; de lo contrario, formular mínimo 3 criterios claros integrando Acción + Contenido + Condición sin etiquetas."
evid_str = evidencia_custom.strip() if evidencia_custom.strip() else f"Si se cargó una Unidad/Proyecto, extraer la Evidencia de la Sesión N.° {num_doc}; de lo contrario, generar la evidencia motriz adecuada."
mat_patio_str = materiales_patio.strip() if materiales_patio.strip() else "Conos, aros, balones, silbato, colchonetas."
mat_est_str = materiales_estudiante.strip() if materiales_estudiante.strip() else "Botella de agua personal, toalla pequeña, jabón, polo de cambio."
# BLOQUE DE COHERENCIA CON LA UNIDAD O PROYECTO SUBIDO
bloque_coherencia_unidad = ""
if contexto_unidad_extraido.strip():
bloque_coherencia_unidad = f"""
🚨 OBLIGACIÓN DE COHERENCIA SECUENCIAL CON LA UNIDAD / PROYECTO DEL DOCENTE:
El docente ha cargado su Unidad o Proyecto de Aprendizaje. DEBES analizar este documento, ubicar la Sesión N.° {num_doc} (para {grado_seccion}), y respetar ESTRICTAMENTE:
1. El título exacto asignado a la Sesión N.° {num_doc} en la Unidad/Proyecto (a menos que el docente haya escrito otro título explícito: "{titulo_sesion_input.strip()}").
2. La competencia, capacidad, desempeño precisado, los 3 criterios de evaluación y la evidencia establecidos para la Sesión N.° {num_doc}.
3. CONTINUIDAD Y PROGRESIÓN DE ACTIVIDADES: Revisa qué actividades y juegos se plantearon en las sesiones anteriores (ej. Sesión 1, 2...) y qué sigue después, de modo que esta Sesión N.° {num_doc} siga la secuencia didáctica exacta y no repita actividades ya hechas, sino que las haga progresar hacia el producto de la unidad.
CONTENIDO DE LA UNIDAD / PROYECTO CARGADO POR EL DOCENTE:
"""
{contexto_unidad_extraido[:18000]}
"""
"""
# BLOQUE DE INNOVACIÓN CON LIBROS DE EDUCACIÓN FÍSICA
bloque_innovacion_libros = ""
if contexto_libros_extraido.strip():
bloque_innovacion_libros = f"""
📚 BIBLIOTECA ESPECIALIZADA DE EDUCACIÓN FÍSICA (FUENTE DE INNOVACIÓN LÚDICA Y DEPORTIVA):
Utiliza los juegos motores, dinámicas predeportivas, retos cooperativos y metodologías modernas de estos libros de Educación Física para diseñar actividades altamente motivadoras que capturen el interés de los niños mediante el juego y el deporte:
"""
{contexto_libros_extraido[:15000]}
"""
"""
# BLOQUE DE NÓMINA DE ESTUDIANTES
if lista_estudiantes_extraida.strip():
instruccion_lista_cotejo = f"""
8. VI: LISTA DE COTEJO DE EDUCACIÓN FÍSICA:
Incluye una tabla limpia con los 3 criterios de evaluación de la sesión y usa EXACTAMENTE la siguiente nómina oficial de estudiantes cargada por el docente:
{lista_estudiantes_extraida}
"""
else:
instruccion_lista_cotejo = """
8. VI: LISTA DE COTEJO DE EDUCACIÓN FÍSICA (Genera una tabla limpia con los criterios de evaluación e incluye 8 a 10 estudiantes ficticios representativos para optimizar espacio y garantizar la completitud del documento).
"""
titulo_final_prompt = titulo_sesion_input.strip().upper() if titulo_sesion_input.strip() else f"[TÍTULO EXACTO DE LA SESIÓN N.° {num_doc} EXTRAÍDO DE LA UNIDAD O GENERADO SEGÚN PROPÓSITO]"
return f"""
Actúa como Docente Experto en Educación Física para Primaria bajo el enfoque oficial del CNEB del MINEDU Perú.
Elabora una SESIÓN DE CLASE PRÁCTICA DE EDUCACIÓN FÍSICA completa, moderna, lúdica y motivadora para {grado_seccion} ({ciclo_actual} - {grado_normalizado_cneb}), donde el juego y el deporte sean el medio principal para que el niño aprenda disfrutando.
{bloque_coherencia_unidad}
{bloque_innovacion_libros}
DATOS OFICIALES EXTRAÍDOS DE cneb_datos.py PARA ESTA SESIÓN:
{cneb_datos_sesion_txt}
DATOS INGRESADOS PARA LA SESIÓN:
• N.° de Sesión: {num_doc}
• Título de la actividad: {titulo_final_prompt}
• IE: {ie_nombre} | Docente: {docente} | Fecha: {fecha_sugerida} | Duración: {duracion_sesion}
• Grado y Ciclo: {grado_seccion} - {ciclo_actual} ({grado_normalizado_cneb})
• Tipo de Motivación elegida: {tipo_motivacion}
• Competencia(s) solicitada(s): {comps_str}
• Capacidades solicitadas:
{cap_str}
• Estándar a aplicar: {est_str}
• Desempeño a aplicar / precisado: {desemp_str}
• Criterios solicitados: {crit_str}
• Evidencia solicitada: {evid_str}
• Materiales Deportivos y del Patio: {mat_patio_str}
• Recursos de Higiene y del Estudiante: {mat_est_str}
REGLAS DE FORMATO Y ESTRUCTURA OBLIGATORIA DE LA SESIÓN (DESARROLLAR COMPLETA DE PRINCIPIO A FIN):
1. ENCABEZADO Y TÍTULO DE LA SESIÓN:
Muestra EXACTAMENTE la siguiente estructura en la parte superior:

SESIÓN DE APRENDIZAJE DE EDUCACIÓN FÍSICA N.º {num_doc}


"{titulo_final_prompt}"

(QUEDA STRICTAMENTE PROHIBIDO COLOCAR CUALQUIER OTRO DATO, FECHA O SUBTÍTULO DEBAJO DEL TÍTULO DE LA SESIÓN).
2. I: DATOS INFORMATIVOS
| DATOS INFORMATIVOS | DETALLE |
| Institución Educativa | {ie_nombre} |
| Docente de Educación Física | {docente} |
| Grado y Sección | {grado_seccion} ({ciclo_actual}) |
| Fecha | {fecha_sugerida} |
| Duración | {duracion_sesion} |
3. II: PROPÓSITOS DE APRENDIZAJE Y EVIDENCIAS
ESTÁNDAR CNEB COMPLETO ({ciclo_actual}): [Texto íntegro del estándar del ciclo con negrita en la parte aplicada]
| ÁREA | COMPETENCIA Y CAPACIDADES | DESEMPEÑO PRECISADO COMPLETO (con negrita) | EXACTAMENTE 3 CRITERIOS DE EVALUACIÓN (Integrados sin etiquetas) | PROPÓSITO DE LA CLASE | EVIDENCIA | INSTRUMENTO |
• Desempeño: Si subiste una Unidad/Proyecto, respeta el desempeño precisado de la Sesión N.° {num_doc}; de lo contrario, extrae y precisa el desempeño oficial de {grado_normalizado_cneb}, resaltando en negrita lo movilizado.
• Capacidades a incluir: Incluye textualmente las capacidades indicadas o las de la sesión correspondiente en la Unidad.
• Criterios de Evaluación: Redacta OBLIGATORIAMENTE EXACTAMENTE 3 CRITERIOS DE EVALUACIÓN claros, observables y medibles que integren de forma fluida e implícita los tres elementos pedagógicos (Acción + Contenido + Condición), pero QUEDA STRICTAMENTE PROHIBIDO escribir o visualizar las palabras/etiquetas 'Acción:', 'Contenido:' o 'Condición:' en el texto (debe ser una sola oración continua y natural por criterio).
4. III: ENFOQUE TRANSVERSAL (ÚNICO Y ESPECÍFICO)
| ENFOQUE TRANSVERSAL PRIORIZADO | VALOR(ES) | ACTITUDES OBSERVABLES |
5. IV: COMPETENCIAS TRANSVERSALES
| COMPETENCIA TRANSVERSAL | CAPACIDADES | DESEMPEÑOS PRECISADOS |
6. V: PREPARACIÓN DE LA CLASE Y MATERIALES A UTILIZAR
Elabora un cuadro detallado considerando los siguientes materiales indicados:
| ¿Qué necesitamos hacer antes de la sesión de Ed. Física? | ¿Qué recursos y materiales se utilizarán? |
• En la columna de materiales, incluye de forma organizada:
	• Materiales deportivos y del patio: {mat_patio_str}
	• Materiales de higiene y del estudiante: {mat_est_str}
7. MOMENTOS DE LA CLASE DE EDUCACIÓN FÍSICA:
• INICIO (Aprox. ... min):
Redactado en PRIMERA PERSONA DEL PLURAL Y TIEMPO PRESENTE. Debe considerar ESTRICTAMENTE el siguiente orden:
	1. Motivación ({tipo_motivacion}): [Desarrollar la motivación lúdica y atractiva para el niño según el tipo elegido: {tipo_motivacion}].
	2. Saberes previos: [Preguntas abiertas sobre el tema/movimientos].
	3. Problematización / Conflicto cognitivo: [Reto motriz o pregunta desafiante].
	4. Propósito de la clase: [Comunicar qué aprenderán hoy jugando].
	5. Criterios de evaluación: [Explicar en lenguaje sencillo cómo serán evaluados].
	6. Acuerdos de convivencia: [2 a 3 normas de seguridad y juego limpio en el patio].
• DESARROLLO (Aprox. ... min) - ALTO DETALLE DIDÁCTICO, JUEGOS MODERNOS Y RIGOR METODOLÓGICO:
Redactado en PRIMERA PERSONA DEL PLURAL Y TIEMPO PRESENTE. Incorpora juegos innovadores, dinámicos y predeportivos (inspirados en la bibliografía de Educación Física y tendencias modernas) donde todos los niños participen activamente sin largas filas de espera. Para CADA actividad describe obligatoriamente:
Nombre creativo del juego entre comillas, Organización y materiales en el patio, Descripción paso a paso y consigna pedagógica docente, Reglas claras / Sistema de juego y Variante de progresión o reto.
	1. Activación Fisiológica (Calentamiento dinámico y lúdico):
		• Juego de Activación y Movilidad Articular: [Describir un juego rápido y divertido de desplazamiento por todo el patio con cambios de ritmo y movilidad articular progresiva cefalocaudal].
		• Estiramientos activos y coordinación: [Describir ejercicios dinámicos de activación muscular y toma de pulso inicial].
	2. Actividad Básica (Familiarización y Exploración Motriz a través del Juego - 2 Actividades detalladas):
		• Actividad A (Exploración lúdica individual / en parejas): [Nombre del juego]. Detalla la organización en el patio, el uso del material, la consigna técnica paso a paso (postura, apoyos, orientación) y cómo el docente orienta la exploración.
		• Actividad B (Juego cooperativo en pequeños grupos): [Nombre del juego]. Detalla la formación de grupos, delimitación del espacio con conos/tiza, reglas iniciales de cooperación o pases, y el objetivo lúdico a cumplir.
	3. Actividad Avanzada (Progresión Pedagógica y Retos Predeportivos - 2 Actividades detalladas):
		• Actividad A (Encadenamiento motriz en formato reto/estaciones): [Nombre del juego]. Detalla cómo se combinan 2 o más habilidades motrices (ej. desplazarse con cambio de dirección + salvar obstáculos + precisión en lanzamiento/conducción), exigiendo mayor coordinación, ritmo y fluidez.
		• Actividad B (Variabilidad, táctica básica y oposición lúdica): [Nombre del juego]. Detalla la modificación de condiciones (reducción de tiempo, límite de toques, roles de defensores/atacantes) para fomentar la toma rápida de decisiones motrices.
	4. Actividad de Aplicación (Transferencia y Consolidación en Gran Juego Predeportivo/Modificado - 1 Juego Principal):
		• Nombre del Juego de Aplicación: [Nombre del gran juego modificado/predeportivo].
		• Organización y espacio del patio: [Distribución de zonas, arcos/metas, delimitaciones y distribución de los equipos].
		• Reglas completas y sistema de puntuación: [Explicar detalladamente cómo se anota punto, qué acciones están prohibidas por seguridad, cómo rotan los roles y cómo se fomenta la estrategia grupal e inclusión de todos].
		• Pausa breve de hidratación consciente: [Indicación para rehidratarse con agua antes del cierre].
• CIERRE (Aprox. ... min) - OBLIGATORIO Y COMPLETO:
	1. Actividad de Recuperación (Vuelta a la calma): Ejercicios de respiración guiada (inhalación/exhalación profunda) y estiramientos suaves con dinámica relajante.
	2. Metacognición motriz: Redacta de 3 a 4 preguntas reflexivas explícitas (¿Qué aprendimos hoy jugando? ¿Qué estrategias usamos en equipo para superar los retos? ¿Para qué nos sirve lo practicado hoy en nuestra vida diaria?).
	3. Rutina Obligatoria de Higiene Personal: Describe en detalle la práctica autónoma de aseo personal, lavado de manos con jabón, secado con toalla y cambio de polo deportivo.
{instruccion_lista_cotejo}
"""

==============================================================================


EJECUCIÓN CON AUTODETECCIÓN Y BLINDAJE DE MODELOS


==============================================================================

st.markdown("---")
if st.button(f"✨ Generar {tipo_documento}"):
if not api_key:
st.error("⚠️ Ingresa tu API Key de Google AI Studio en la barra lateral izquierda.")
elif not problema_contexto:
st.warning("⚠️ Completa el campo del Tema o Problemática de Educación Física.")
else:
try:
client = genai.Client(api_key=api_key)
if tipo_documento == "Unidad de Aprendizaje":
prompt_maestro = generar_prompt_unidad_ef_10_secciones()
elif tipo_documento == "Proyecto de Aprendizaje":
prompt_maestro = generar_prompt_proyecto_ef()
else:
prompt_maestro = generar_prompt_sesion_ef()
sys_inst = """Eres un Especialista Curricular del MINEDU Perú dedicado exclusivamente al área de Educación Física. Generas documentos pedagógicos completos en Markdown alineados estrictamente al CNEB.
REGLA DE COHERENCIA E INNOVACIÓN: Cuando el docente adjunte una Unidad o Proyecto previo, respeta al 100% la secuencia de actividades, títulos, desempeños y criterios de la sesión solicitada. Además, diseña juegos modernos, activos y motivadores basados en la bibliografía de Educación Física y en el juego/deporte como medio de aprendizaje.
REGLA ABSOLUTA DE FORMATO DE VIÑETAS: Para viñetas utiliza únicamente el guion ("- ") seguido del texto en negrita con doble asterisco ("Título: detalle"). Queda terminantemente PROHIBIDO usar asteriscos duplicados como "* *" o dejar asteriscos flotantes.
REGLA ABSOLUTA DE COMPLETITUD: Queda STRICTAMENTE PROHIBIDO recortar, abreviar o dejar incompletos los documentos al final.
Para evitar que el documento se corte al final, debes ser SINTÉTICO, CONCISO Y DIRECTO dentro de las celdas de las tablas, garantizando que el documento se redacte ENTERO de principio a fin, concluyendo obligatoriamente en la última sección con el espacio para firmas correspondientes."""
