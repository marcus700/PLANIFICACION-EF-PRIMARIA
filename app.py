import io
import os
import re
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

from cneb_datos import CNEB_PRIMARIA, obtener_ciclo_primaria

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


def extraer_texto_docx(archivo_subido) -> str:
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


def extraer_texto_pdf(archivo_subido, max_paginas=20) -> str:
    reader = pypdf.PdfReader(archivo_subido)
    texto = []
    for page in reader.pages[:max_paginas]:
        t = page.extract_text()
        if t:
            texto.append(t)
    return "\n".join(texto)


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
                        fragmentos.append(f"--- LIBRO DE BIBLIOTECA ({nombre}) ---\n{txt[:5000]}")
            except Exception:
                pass
    return "\n\n".join(fragmentos)


def extraer_nomina_excel(archivo_excel) -> str:
    wb = openpyxl.load_workbook(archivo_excel, data_only=True)
    sheet = wb.active
    estudiantes = []
    idx = 1
    palabras_ignorar = [
        "APELLIDOS", "NOMBRES", "N°", "ORDEN", "GRADO",
        "LISTA", "SECCION", "SECCIÓN", "ESTUDIANTE"
    ]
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


st.set_page_config(
    page_title="PlanificaEF Primaria - Plataforma de Educación Física",
    page_icon="⚽",
    layout="wide"
)

st.markdown('''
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
    div.st-key-btn_unidad > button {
        background: linear-gradient(135deg, #7C3AED 0%, #5B21B6 100%) !important;
        background-color: #7C3AED !important;
        border: 2px solid #6D28D9 !important;
        border-radius: 12px !important;
        box-shadow: 0 4px 14px rgba(124, 58, 237, 0.4) !important;
        transition: all 0.3s ease !important;
    }
    div.st-key-btn_proyecto > button {
        background: linear-gradient(135deg, #059669 0%, #047857 100%) !important;
        background-color: #059669 !important;
        border: 2px solid #047857 !important;
        border-radius: 12px !important;
        box-shadow: 0 4px 14px rgba(5, 150, 105, 0.4) !important;
        transition: all 0.3s ease !important;
    }
    div.st-key-btn_sesion > button {
        background: linear-gradient(135deg, #2563EB 0%, #1D4ED8 100%) !important;
        background-color: #2563EB !important;
        border: 2px solid #1D4ED8 !important;
        border-radius: 12px !important;
        box-shadow: 0 4px 14px rgba(37, 99, 235, 0.4) !important;
        transition: all 0.3s ease !important;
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
''', unsafe_allow_html=True)

st.markdown('<div class="main-header">⚽ PlanificaEF - Plataforma de Educación Física</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-header">Sistema de Planificación Curricular Especializado en Educación Física Primaria (CNEB - MINEDU)</div>', unsafe_allow_html=True)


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
        "gemini-2.5-flash",
        "gemini-2.0-flash",
        "gemini-2.5-pro",
        "gemini-2.0-flash-lite",
        "gemini-3.5-flash-lite",
        "gemini-3.7-flash"
    ]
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
    "Unidad de Aprendizaje": "#7C3AED",
    "Proyecto de Aprendizaje": "#059669",
    "Sesión de Aprendizaje de Ed. Física": "#2563EB"
}
banner_color = COLOR_MAP.get(tipo_documento, "#7C3AED")
st.markdown(
    f'''
    <div style="background-color: {banner_color}; color: #FFFFFF; padding: 10px 16px; border-radius: 10px; text-align: center; font-weight: 700; margin: 0.75rem 0 1.25rem 0;">
        📍 Área Exclusiva: EDUCACIÓN FÍSICA | Herramienta: {tipo_documento.upper()}
    </div>
    ''',
    unsafe_allow_html=True
)


def format_run_aptos(run, font_size=Pt(10.5), color_rgb=None, bold=False):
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
    text = text.replace('***', '')
    text = re.sub(r'(?<!\*)\*(?!\*)', '', text)
    text = re.sub(r'\*\*\s*\*\*', '', text)
    return text


COLOR_LLAMATIVO = RGBColor(29, 78, 216)
COLOR_SUBTITULOS = RGBColor(30, 64, 175)


def add_formatted_text(paragraph, text, font_size=Pt(10.5), font_color=RGBColor(30, 41, 59), bold_color=COLOR_LLAMATIVO):
    paragraph.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.space_before = Pt(0)
    text_limpio = limpiar_texto_asteriscos(text)
    if text_limpio.count('**') % 2 != 0:
        text_limpio = text_limpio.replace('**', '')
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


def set_cell_margins(cell, top=100, bottom=100, left=140, right=140):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m_name, val in [('w:top', top), ('w:bottom', bottom), ('w:left', left), ('w:right', right)]:
        node = OxmlElement(m_name)
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="93C5FD", sz="8", val="single"):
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
                            add_formatted_text(
                                p_cell, cell_clean, font_size=Pt(10.0),
                                font_color=theme["text"], bold_color=theme["text"]
                            )
                            for r in p_cell.runs:
                                r.font.bold = True
                        else:
                            if "ESPACIO PARA ILUSTRACIÓN" in cell_clean.upper() or "ILUSTRACIÓN" in cell_clean.upper():
                                set_cell_background(cell, "FEF9E7")
                            add_formatted_text(
                                p_cell, cell_clean, font_size=Pt(10.0),
                                font_color=RGBColor(30, 41, 59), bold_color=COLOR_LLAMATIVO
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
        is_inicio = bool(
            (re.search(r'\bINICIO\b', line_upper) and any(k in line_upper for k in ['APROX', 'MIN', 'MOMENTO', '1.', 'I.', ':']))
            or line_upper.startswith(('# INICIO', '## INICIO', '### INICIO', '- INICIO', 'INICIO'))
        )
        is_desarrollo = bool(
            (re.search(r'\bDESARROLLO\b', line_upper) and any(k in line_upper for k in ['APROX', 'MIN', 'MOMENTO', '2.', 'II.', ':']))
            or line_upper.startswith(('# DESARROLLO', '## DESARROLLO', '### DESARROLLO', '- DESARROLLO', 'DESARROLLO'))
        )
        is_cierre = bool(
            (re.search(r'\bCIERRE\b', line_upper) and any(k in line_upper for k in ['APROX', 'MIN', 'MOMENTO', '3.', 'III.', ':']))
            or line_upper.startswith(('# CIERRE', '## CIERRE', '### CIERRE', '- CIERRE', 'CIERRE'))
        )

        if is_inicio:
            p = doc.add_paragraph()
            set_paragraph_shading(p, "DBEAFE")
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.space_before = Pt(3)
            clean_t = re.sub(r'^[#\-•\s]+', '', line_str).replace('*', '').strip()
            run = p.add_run(f" 🚀  {clean_t} ")
            format_run_aptos(run, font_size=Pt(11.5), color_rgb=RGBColor(30, 64, 175), bold=True)
            continue

        if is_desarrollo:
            p = doc.add_paragraph()
            set_paragraph_shading(p, "DCFCE7")
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.space_before = Pt(3)
            clean_t = re.sub(r'^[#\-•\s]+', '', line_str).replace('*', '').strip()
            run = p.add_run(f" ⚡  {clean_t} ")
            format_run_aptos(run, font_size=Pt(11.5), color_rgb=RGBColor(5, 150, 105), bold=True)
            continue

        if is_cierre:
            p = doc.add_paragraph()
            set_paragraph_shading(p, "FCE7F3")
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.space_before = Pt(3)
            clean_t = re.sub(r'^[#\-•\s]+', '', line_str).replace('*', '').strip()
            run = p.add_run(f" 🏁  {clean_t} ")
            format_run_aptos(run, font_size=Pt(11.5), color_rgb=RGBColor(157, 23, 77), bold=True)
            continue

        heading_match = re.match(r'^(#{1,6})\s*(.+)$', line_str)
        if heading_match:
            hashes = heading_match.group(1)
            title_text = heading_match.group(2).strip().replace('**', '')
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
            elif level == 3:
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
            add_formatted_text(
                p, clean_quote, font_size=Pt(10.5),
                font_color=RGBColor(15, 23, 42), bold_color=COLOR_LLAMATIVO
            )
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
        grado_seccion = st.selectbox(
            "Grado y Sección:",
            ["1er Grado A", "2do Grado A", "3er Grado A", "4to Grado A", "5to Grado A", "6to Grado A"],
            index=1
        )
        grado_normalizado_cneb = normalizar_grado_cneb(grado_seccion)
        ciclo_actual = obtener_ciclo_primaria(grado_normalizado_cneb)
        st.info(f"Ciclo CNEB Detectado: {ciclo_actual} | Grado CNEB: {grado_normalizado_cneb}")

contexto_unidad_extraido = ""
contexto_libros_extraido = ""
lista_estudiantes_extraida = ""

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
                contexto_unidad_extraido = extraer_texto_pdf(archivo_unidad_previa, max_paginas=25)
            st.success(
                f"✅ Unidad/Proyecto vinculado: {archivo_unidad_previa.name} "
                f"({len(contexto_unidad_extraido)} caracteres analizados para mantener secuencia)."
            )

    col_lib, col_est = st.columns(2)
    with col_lib:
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
                    fragmentos_subidos.append(f"--- LIBRO SUBIDO ({libro.name}) ---\n{txt_l[:5500]}")
            contexto_libros_extraido = "\n\n".join(
                [x for x in [texto_libros_local, "\n\n".join(fragmentos_subidos)] if x.strip()]
            )
            if contexto_libros_extraido:
                st.success("📖 Fuentes bibliográficas de Educación Física listas para innovar la clase.")

    with col_est:
        with st.expander("📋 3. PADRÓN DE ESTUDIANTES (Excel para Lista de Cotejo)", expanded=True):
            archivo_excel = st.file_uploader(
                "Sube tu lista de estudiantes (.xlsx) para llenar automáticamente la Lista de Cotejo:",
                type=["xlsx"]
            )
            if archivo_excel is not None:
                lista_estudiantes_extraida = extraer_nomina_excel(archivo_excel)
                total_alum = len(lista_estudiantes_extraida.splitlines())
                st.success(f"👩‍🎓 Nómina cargada: {total_alum} estudiantes detectados.")

    st.markdown("---")
    f1, f2, f3 = st.columns(3)
    with f1:
        num_doc = st.text_input("N.° de Sesión:", "01")
    with f2:
        fecha_sugerida = st.text_input("Fecha:", "22 de junio de 2026")
    with f3:
        duracion_sesion = st.selectbox("Duración de la Clase:", ["45 minutos", "90 minutos", "135 minutos"], index=1)

    st.markdown("##### 📌 Configuración Pedagógica de la Sesión")
    titulo_sesion_input = st.text_input(
        "Título de la Actividad / Sesión de Clase (Si subiste Unidad, déjalo vacío para usar el título exacto de la Unidad):",
        value="",
        placeholder="Ej. Leemos señales para desplazarnos y reconocer direcciones en el patio"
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
            ["A través de una actividad física", "A través de una imagen", "A través de una historia"],
            index=0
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
                fragmentos_subidos_up.append(f"--- LIBRO SUBIDO ({libro.name}) ---\n{txt_l[:4500]}")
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


# ==============================================================================
# PROMPTS ESPECIALIZADOS
# ==============================================================================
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
        bloque_libros = f'''
📚 BIBLIOTECA DE REFERENCIA EN EDUCACIÓN FÍSICA (USA ESTOS ENFOQUES Y JUEGOS MODERNOS):
{contexto_libros_extraido}
'''

    return f'''
Actúa como un especialista en currículo educativo peruano y docente experto en el área de Educación Física para Educación Básica Regular (CNEB).
Tu tarea es elaborar una UNIDAD DE APRENDIZAJE completa para el CICLO COMPLETO, con una MATRIZ DE PLANIFICACIÓN y una SECUENCIA DE SESIONES diferenciada para cada grado.

🚨 REGLAS CRÍTICAS DE COMPLETITUD Y ESTRUCTURA POR CICLO (OBLIGATORIO LLEGAR HASTA LA SECCIÓN X):
1. FINALIZA EL DOCUMENTO OBLIGATORIAMENTE HASTA LA SECCIÓN X (RECURSOS Y FIRMAS).
2. EN LA SECCIÓN VIII (MATRIZ DE PLANIFICACIÓN), genera DOS PLANIFICACIONES COMPLETAS: una para {grado_1_ciclo_str} y otra para {grado_2_ciclo_str}. Dentro de cada una, agrupa las sesiones por competencia (C1, C2, C3), encabezando cada grupo con su estándar resaltando con negrita lo evaluado.
3. EN LA SECCIÓN IX (SECUENCIA DE SESIONES), genera DOS SECUENCIAS COMPLETAS: una tabla para {grado_1_ciclo_str} y otra para {grado_2_ciclo_str}.
4. Usa los DESEMPEÑOS ESPECÍFICOS del grado correspondiente para cada matriz.
5. REGLA OBLIGATORIA DE CRITERIOS: Para cada sesión individual de la matriz, debes formular OBLIGATORIAMENTE EXACTAMENTE 3 CRITERIOS DE EVALUACIÓN claros, observables y medibles (Acción + Contenido + Condición) sin escribir las palabras 'Acción:', 'Contenido:' ni 'Condición:'.
6. Usa la fórmula para títulos de sesiones: "¡Verbo en plural + acción directa + reto físico!", con lenguaje sencillo y claro.
{bloque_libros}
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
# I. TÍTULO DE LA UNIDAD
# II. DATOS INFORMATIVOS
# III. SITUACIÓN SIGNIFICATIVA (Contexto, 3 preguntas retadoras y estrategia pedagógica)
# IV. PRODUCTO DE LA UNIDAD ({producto_unidad})
# V. ENFOQUES TRANSVERSALES (Tabla de 3 columnas con 2 enfoques)
# VI. COMPETENCIAS TRANSVERSALES (Tabla de 3 columnas)
# VII. ESTÁNDARES, COMPETENCIAS Y CAPACIDADES DEL ÁREA DE EDUCACIÓN FÍSICA ({ciclo_actual})
# VIII. MATRIZ DE PLANIFICACIÓN POR CICLO (ORGANIZADA POR GRADO Y COMPETENCIA)

## MATRIZ DE PLANIFICACIÓN PARA {grado_1_ciclo_str.upper()} (Desempeños de {grado_1_cneb})
### COMPETENCIA 1: Se desenvuelve de manera autónoma a través de su motricidad
ESTÁNDAR CNEB COMPLETO ({ciclo_actual}): [Estándar completo de C1]
| Sesiones de C1 | Competencia / Capacidad | Desempeño precisado completo (con negrita la parte movilizada) | Criterios de Evaluación (3 criterios) | Evidencia | Instrumento |

### COMPETENCIA 2: Asume una vida saludable
ESTÁNDAR CNEB COMPLETO ({ciclo_actual}): [Estándar completo de C2]
| Sesiones de C2 | Competencia / Capacidad | Desempeño precisado completo (con negrita la parte movilizada) | Criterios de Evaluación (3 criterios) | Evidencia | Instrumento |

### COMPETENCIA 3: Interactúa a través de sus habilidades sociomotrices
ESTÁNDAR CNEB COMPLETO ({ciclo_actual}): [Estándar completo de C3]
| Sesiones de C3 | Competencia / Capacidad | Desempeño precisado completo (con negrita la parte movilizada) | Criterios de Evaluación (3 criterios) | Evidencia | Instrumento |

## MATRIZ DE PLANIFICACIÓN PARA {grado_2_ciclo_str.upper()} (Desempeños de {grado_2_cneb})
### COMPETENCIA 1: Se desenvuelve de manera autónoma a través de su motricidad
ESTÁNDAR CNEB COMPLETO ({ciclo_actual}): [Estándar completo de C1]
| Sesiones de C1 | Competencia / Capacidad | Desempeño precisado completo (con negrita la parte movilizada) | Criterios de Evaluación (3 criterios) | Evidencia | Instrumento |

### COMPETENCIA 2: Asume una vida saludable
ESTÁNDAR CNEB COMPLETO ({ciclo_actual}): [Estándar completo de C2]
| Sesiones de C2 | Competencia / Capacidad | Desempeño precisado completo (con negrita la parte movilizada) | Criterios de Evaluación (3 criterios) | Evidencia | Instrumento |

### COMPETENCIA 3: Interactúa a través de sus habilidades sociomotrices
ESTÁNDAR CNEB COMPLETO ({ciclo_actual}): [Estándar completo de C3]
| Sesiones de C3 | Competencia / Capacidad | Desempeño precisado completo (con negrita la parte movilizada) | Criterios de Evaluación (3 criterios) | Evidencia | Instrumento |

# IX. SECUENCIA DE SESIONES (Diferenciada por Grado)
## SECUENCIA DE SESIONES PARA {grado_1_ciclo_str.upper()} ({total_sesiones_unidad} sesiones)
| N° | Título de la actividad | Propósito de la actividad | Representación gráfica |

## SECUENCIA DE SESIONES PARA {grado_2_ciclo_str.upper()} ({total_sesiones_unidad} sesiones)
| N° | Título de la actividad (adaptado) | Propósito de la actividad (adaptado) | Representación gráfica |

# X. RECURSOS Y FIRMAS (Docente: {docente} | Directora: {director})
'''


def generar_prompt_proyecto_ef():
    cneb_datos_text = ""
    for comp_nombre, comp_info in CNEB_PRIMARIA.items():
        est_txt = comp_info["estandares"].get(ciclo_actual, "")
        des_list = comp_info["desempenos"].get(grado_normalizado_cneb, [])
        cneb_datos_text += (
            f"\n\nCOMPETENCIA: {comp_nombre}\nESTÁNDAR OFICIAL ({ciclo_actual}):\n{est_txt}"
            f"\nDESEMPEÑOS OFICIALES ({grado_normalizado_cneb}):\n" + "\n".join(des_list)
        )

    total_sesiones_proyecto = duracion_semanas * sesiones_por_semana
    bloque_libros = ""
    if contexto_libros_extraido.strip():
        bloque_libros = f'''
📚 BIBLIOTECA DE REFERENCIA EN EDUCACIÓN FÍSICA:
{contexto_libros_extraido}
'''

    return f'''
Actúa como un Especialista Pedagógico experto en Educación Física del MINEDU Perú. Diseña un Proyecto de Aprendizaje completo bajo el enfoque por competencias del CNEB, llegando obligatoriamente hasta la Sección IX.
{bloque_libros}
DATOS OFICIALES EXTRAÍDOS DE cneb_datos.py PARA ESTE PROYECTO ({grado_seccion} - {ciclo_actual}):
{cneb_datos_text}

DATOS PARA LA GENERACIÓN:
• N° de Proyecto: Proyecto N° {num_doc} | DRE / UGEL: {dre_ugel} | IE: {ie_nombre}
• Ciclo / Grado y Sección: {ciclo_actual} - {grado_seccion}
• Duración: {duracion_semanas} semanas, {sesiones_por_semana} sesiones por semana = {total_sesiones_proyecto} sesiones ({fechas_duracion})
• Tema Central: {problema_contexto} | Producto Final: {producto_unidad}

ESTRUCTURA OBLIGATORIA:
# I. TÍTULO DEL PROYECTO
# II. DATOS INFORMATIVOS
# III. SITUACIÓN SIGNIFICATIVA (Contexto, Problema, Reto con 3 preguntas y Propósito)
# IV. CUADRO DE ENFOQUES TRANSVERSALES
# V. CUADRO DE NEGOCIACIÓN Y PLANIFICACIÓN CON LOS ESTUDIANTES
# VI. CUADRO DE PROPÓSITOS DE APRENDIZAJE Y EVALUACIÓN MATRIZADA (Por Competencia C1, C2, C3, con Estándar completo arriba y tabla con 3 Criterios por sesión)
# VII. PLANIFICACIÓN CRONOLÓGICA DETALLADA DE LAS {total_sesiones_proyecto} SESIONES
| Denominación de la sesión | Propósito detallado de la sesión | Representación gráfica |
# VIII. PRODUCTOS DEL PROYECTO (Práctico y Tangible: {producto_unidad})
# IX. RECURSOS, MATERIALES Y FIRMAS (Docente: {docente} | Directora: {director})
'''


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

    est_str = (
        estandar_custom.strip()
        if estandar_custom.strip()
        else f"Tomar literalmente el Estándar Oficial de la Unidad subida o del {ciclo_actual} en cneb_datos.py (resaltando en negrita la parte movilizada)."
    )
    desemp_str = (
        desempeno_custom.strip()
        if desempeno_custom.strip()
        else f"Tomar exactamente el Desempeño Precisado de la Sesión N.° {num_doc} en la Unidad subida (o precisar el desempeño de {grado_normalizado_cneb} desde cneb_datos.py)."
    )
    crit_str = (
        criterios_custom.strip()
        if criterios_custom.strip()
        else f"Tomar los 3 Criterios de Evaluación de la Sesión N.° {num_doc} de la Unidad subida (o formular 3 criterios claros integrados Acción + Contenido + Condición sin etiquetas)."
    )
    evid_str = (
        evidencia_custom.strip()
        if evidencia_custom.strip()
        else f"Tomar la Evidencia de la Sesión N.° {num_doc} de la Unidad subida (o generar la demostración práctica adecuada)."
    )
    mat_patio_str = materiales_patio.strip() if materiales_patio.strip() else "Conos, aros, balones, silbato, colchonetas."
    mat_est_str = materiales_estudiante.strip() if materiales_estudiante.strip() else "Botella de agua personal, toalla pequeña, jabón, polo de cambio."

    bloque_coherencia = ""
    if contexto_unidad_extraido.strip():
        bloque_coherencia = f'''
🚨 CONTEXTO OBLIGATORIO DE COHERENCIA SECUENCIAL (UNIDAD / PROYECTO SUBIDO POR EL DOCENTE):
El docente ha subido su planificación previa. DEBES buscar la Sesión N.° {num_doc} (correspondiente a {grado_normalizado_cneb}) dentro de este documento y respetar ESTRICTAMENTE:
1. Su Título exacto (a menos que el docente haya escrito otro título manualmente).
2. Su Competencia, Capacidad, Desempeño precisado, los 3 Criterios de evaluación y Evidencia.
3. LA PROGRESIÓN DIDÁCTICA: Revisa qué se trabajó en las sesiones anteriores (1, 2...) y qué viene después para que las actividades del Desarrollo sigan una secuencia lógica, gradual y coherente.
{contexto_unidad_extraido}
'''

    bloque_bibliografia = ""
    if contexto_libros_extraido.strip():
        bloque_bibliografia = f'''
📚 BIBLIOTECA DE INNOVACIÓN EN EDUCACIÓN FÍSICA (LIBROS Y MANUALES DEL DOCENTE):
Inspírate en los juegos motores, dinámicas predeportivas, estrategias lúdicas y metodologías modernas de estos textos para diseñar las actividades del Desarrollo, logrando clases dinámicas, divertidas y altamente motivadoras para niños de primaria:
{contexto_libros_extraido}
'''

    if lista_estudiantes_extraida.strip():
        instruccion_lista = f"Incluye EXACTAMENTE la siguiente nómina real de estudiantes cargada desde el Excel del docente:\n{lista_estudiantes_extraida}"
    else:
        instruccion_lista = "Incluye una tabla limpia con los 3 criterios de evaluación y 10 estudiantes representativos numerados."

    return f'''
Actúa como Docente Experto en Educación Física para Primaria bajo el enfoque oficial del CNEB del MINEDU Perú.
Elabora una SESIÓN DE CLASE PRÁCTICA DE EDUCACIÓN FÍSICA completa para {grado_seccion} ({ciclo_actual} - {grado_normalizado_cneb}).
{bloque_coherencia}
{bloque_bibliografia}
DATOS OFICIALES EXTRAÍDOS DE cneb_datos.py PARA ESTA SESIÓN:
{cneb_datos_sesion_txt}

DATOS INGRESADOS PARA LA SESIÓN:
• N.° de Sesión: {num_doc}
• Título de la actividad: "{problema_contexto}"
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

REGLAS DE FORMATO Y ESTRUCTURA OBLIGATORIA DE LA SESIÓN:
# SESIÓN DE APRENDIZAJE DE EDUCACIÓN FÍSICA N.º {num_doc}
## "[TÍTULO DE LA SESIÓN EN MAYÚSCULAS]"

## I. DATOS INFORMATIVOS
| DATOS INFORMATIVOS | DETALLE |
|---|---|
| Institución Educativa | {ie_nombre} |
| Docente de Educación Física | {docente} |
| Grado y Sección | {grado_seccion} ({ciclo_actual}) |
| Fecha | {fecha_sugerida} |
| Duración | {duracion_sesion} |

## II. PROPÓSITOS DE APRENDIZAJE Y EVIDENCIAS
ESTÁNDAR CNEB COMPLETO ({ciclo_actual}): [Texto íntegro del estándar del ciclo con negrita en la parte aplicada]
| ÁREA | COMPETENCIA Y CAPACIDADES | DESEMPEÑO PRECISADO COMPLETO (con negrita) | EXACTAMENTE 3 CRITERIOS DE EVALUACIÓN (Integrados sin etiquetas) | PROPÓSITO DE LA CLASE | EVIDENCIA | INSTRUMENTO |

## III. ENFOQUE TRANSVERSAL
| ENFOQUE TRANSVERSAL PRIORIZADO | VALOR(ES) | ACTITUDES OBSERVABLES |

## IV. COMPETENCIAS TRANSVERSALES
| COMPETENCIA TRANSVERSAL | CAPACIDADES | DESEMPEÑOS PRECISADOS |

## V. PREPARACIÓN DE LA CLASE Y MATERIALES A UTILIZAR
| ¿Qué necesitamos hacer antes de la sesión de Ed. Física? | ¿Qué recursos y materiales se utilizarán? ({mat_patio_str} / {mat_est_str}) |

## VI. MOMENTOS DE LA CLASE DE EDUCACIÓN FÍSICA

### INICIO (Aprox. 20 min)
Redactado en PRIMERA PERSONA DEL PLURAL Y TIEMPO PRESENTE:
1. Motivación ({tipo_motivacion}): [Desarrollar la motivación según el tipo elegido].
2. Saberes previos: [Preguntas abiertas sobre el tema/movimientos].
3. Problematización / Conflicto cognitivo: [Reto motriz o pregunta desafiante].
4. Propósito de la clase: [Comunicar qué aprenderán hoy].
5. Criterios de evaluación: [Explicar cómo serán evaluados].
6. Acuerdos de convivencia: [2 a 3 normas de seguridad en el patio].

### DESARROLLO (Aprox. 55 min) - ENFOQUE LÚDICO, DEPORTIVO Y MOTIVADOR
Redactado en PRIMERA PERSONA DEL PLURAL Y TIEMPO PRESENTE, detallando Nombre entre comillas, Organización y materiales, Descripción paso a paso, Reglas claras y Variante de progresión:
1. Activación Fisiológica (Calentamiento dinámico y preventivo):
- **Movilidad Articular y Trote Lúdico:** [Detalle]
- **Estiramientos activos y coordinación:** [Detalle]
2. Actividad Básica (Familiarización y Exploración Motriz - 2 Actividades detalladas):
- **Actividad A (Exploración individual / en parejas):** [Detalle]
- **Actividad B (Interacción socio-motriz en pequeños grupos):** [Detalle]
3. Actividad Avanzada (Progresión Pedagógica y Complejización - 2 Actividades detalladas):
- **Actividad A (Complejización motriz y encadenamiento):** [Detalle]
- **Actividad B (Variabilidad, reto y oposición suave):** [Detalle]
4. Actividad de Aplicación (Transferencia y Consolidación en Juego Modificado / Predeportivo - 1 Gran Juego Principal):
- **Nombre del Juego de Aplicación:** [Detalle]
- **Organización y espacio del patio:** [Detalle]
- **Reglas completas y sistema de puntuación:** [Detalle]
- **Pausa breve de hidratación consciente:** [Detalle]

### CIERRE (Aprox. 15 min)
1. Actividad de Recuperación (Vuelta a la calma): Respiración guiada y estiramientos suaves.
2. Metacognición motriz: 3 a 4 preguntas reflexivas explícitas.
3. Rutina Obligatoria de Higiene Personal: Lavado de manos con jabón, secado con toalla y cambio de polo deportivo.

## VII. LISTA DE COTEJO DE EDUCACIÓN FÍSICA
{instruccion_lista}
Al final, incluye espacio para firma del Docente de Educación Física ({docente}) y V.° B.° de la Directora ({director}).
'''


# ==============================================================================
# EJECUCIÓN CON AUTODETECCIÓN Y BLINDAJE DE MODELOS
# ==============================================================================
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

            sys_inst = '''Eres un Especialista Curricular del MINEDU Perú dedicado exclusivamente al área de Educación Física. Generas documentos pedagógicos completos en Markdown alineados estrictamente al CNEB.
REGLA ABSOLUTA DE FORMATO DE VIÑETAS: Para viñetas utiliza únicamente el guion ("- ") seguido del texto en negrita con doble asterisco ("**Título:** detalle"). Queda terminantemente PROHIBIDO usar asteriscos duplicados como "* *" o dejar asteriscos flotantes.
REGLA ABSOLUTA DE COMPLETITUD: Queda ESTRICTAMENTE PROHIBIDO recortar, abreviar o dejar incompletos los documentos al final.
Para evitar que el documento se corte al final, debes ser SINTÉTICO, CONCISO Y DIRECTO dentro de las celdas de las tablas, garantizando que el documento se redacte ENTERO de principio a fin, concluyendo obligatoriamente en la última sección con el espacio para firmas correspondientes.'''

            with st.spinner(f"⚽ Google Gemini está redactando tu {tipo_documento} para {grado_seccion}..."):
                config = types.GenerateContentConfig(
                    system_instruction=sys_inst,
                    temperature=0.15,
                    max_output_tokens=16384
                )
                modelos_activos_cuenta = []
                try:
                    for m in client.models.list():
                        nombre_limpio = m.name.replace("models/", "")
                        modelos_activos_cuenta.append(nombre_limpio)
                except Exception:
                    pass

                candidatos = [
                    model_choice,
                    "gemini-2.5-flash",
                    "gemini-2.0-flash",
                    "gemini-2.5-pro",
                    "gemini-2.0-flash-lite",
                    "gemini-3.5-flash-lite",
                    "gemini-3.7-flash"
                ]
                if modelos_activos_cuenta:
                    modelos_a_probar = [m for m in candidatos if m in modelos_activos_cuenta]
                    if not modelos_a_probar:
                        modelos_a_probar = [m for m in modelos_activos_cuenta if "flash" in m or "pro" in m]
                else:
                    modelos_a_probar = list(dict.fromkeys(candidatos))

                response = None
                ultimo_err = None
                for mod in modelos_a_probar:
                    try:
                        response = client.models.generate_content(
                            model=mod,
                            contents=prompt_maestro,
                            config=config
                        )
                        if response and response.text:
                            break
                    except Exception as err:
                        err_msg = str(err)
                        if "429" in err_msg or "RESOURCE_EXHAUSTED" in err_msg:
                            raise err
                        ultimo_err = err
                        continue

                if not response or not response.text:
                    raise ultimo_err

                st.session_state['resultado_md'] = response.text
                st.session_state['tipo_doc_generado'] = tipo_documento
                st.session_state['fname_clean'] = f"{tipo_documento.replace(' ', '')}EF{ciclo_actual.replace(' ', '')}.docx"
                st.success(f"✅ ¡{tipo_documento} de Educación Física generado con éxito!")
        except Exception as e:
            err_str = str(e)
            if "429" in err_str or "RESOURCE_EXHAUSTED" in err_str:
                st.warning("⏳ Límite de velocidad / cuota alcanzado. Por favor, espera 60 segundos y vuelve a intentarlo.")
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
        st.info("💡 Nota: El archivo Word incluye sombreado en Inicio, Desarrollo y Cierre, actividades en negrita con letras de color llamativo, sin asteriscos ('* *'), tipografía Aptos (10.5 pt), justificado y bordes en 1 pt.")
