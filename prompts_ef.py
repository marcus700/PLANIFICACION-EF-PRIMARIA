# ==============================================================================
# PROMPTS MAESTROS ESPECIALIZADOS DE EDUCACIÓN FÍSICA (CNEB - MINEDU PERÚ)
# ==============================================================================

def obtener_prompt_unidad(
    num_doc, ciclo_actual, grado_seccion, ie_nombre, docente, director,
    duracion_semanas, sesiones_por_semana, fechas_duracion, problema_contexto,
    producto_unidad, cneb_datos_text, lugar_fecha="Ica, 2026"
):
    total_sesiones = duracion_semanas * sesiones_por_semana
    return f"""
Actúa como un especialista pedagógico del Ministerio de Educación del Perú (MINEDU) en el área de Educación Física. 
Genera una UNIDAD DE APRENDIZAJE completa, extensa y rigurosa alineada al Currículo Nacional de la Educación Básica (CNEB).

🚨 REGLAS CRÍTICAS DE COMPLETITUD Y ESTRUCTURA:
1. DEBES FINALIZAR EL DOCUMENTO OBLIGATORIAMENTE HASTA LA SECCIÓN VII (CIERRE FORMAL Y FIRMAS DE DIRECTORA Y DOCENTE). QUEDA PROHIBIDO CORTAR EL DOCUMENTO.
2. DESARROLLA TODAS LAS {total_sesiones} SESIONES ({duracion_semanas} semanas, {sesiones_por_semana} por semana). PROHIBIDO USAR PUNTOS SUSPENSIVOS (...).
3. FÓRMULA PARA TÍTULOS DE SESIONES: Usa "¡Verbo en plural + acción directa + reto físico!" con lenguaje sencillo, motivador y centrado en el juego o deporte.

DATOS OFICIALES DEL CNEB ({grado_seccion} - {ciclo_actual}):
{cneb_datos_text}

DATOS BASE DE LA UNIDAD:
- N° de Unidad: Unidad N° {num_doc}
- Institución Educativa: {ie_nombre}
- Directora: {director}
- Docente de Educación Física: {docente}
- Nivel / Ciclo / Grado: Primaria / {ciclo_actual} / {grado_seccion}
- Duración: {duracion_semanas} semanas / {total_sesiones} sesiones ({fechas_duracion})
- Temática / Problemática central: {problema_contexto}
- Producto de la Unidad: {producto_unidad}
- Lugar y fecha: {lugar_fecha}

---

ESTRUCTURA OBLIGATORIA DE LA UNIDAD DE APRENDIZAJE:

# **UNIDAD DE APRENDIZAJE N.° {num_doc}**
## **"[TÍTULO MOTIVADOR DE LA UNIDAD ENFOCADO EN JUEGO, DEPORTE Y CORPOREIDAD]"**

### I. DATOS INFORMATIVOS

| DATOS INFORMATIVOS | DETALLE |
| Institución Educativa | {ie_nombre} |
| Directora | {director} |
| Docente de Educación Física | {docente} |
| Nivel / Ciclo / Grado | Educación Primaria / {ciclo_actual} / {grado_seccion} |
| Área Curricular | Educación Física |
| Duración y Periodo | {duracion_semanas} semanas ({total_sesiones} sesiones) - {fechas_duracion} |

### II. SITUACIÓN SIGNIFICATIVA
- Redactada en contexto real del estudiante, planteando una problemática motriz, saludable y de convivencia relacionada con: {problema_contexto}.
- Incluye una justificación técnica sobre cómo el juego motor y la iniciación deportiva desarrollan sus capacidades físicas y coordinativas.
- Finaliza con **2 a 3 preguntas retadoras** motivadoras.

### III. ENFOQUES TRANSVERSALES
- Tabla de 3 columnas: `| Enfoque Transversal | Valor(es) | Actitudes / Acciones Observables en Educación Física |` con 2 enfoques pertinentes.

### IV. MATRIZ DE PROPÓSITOS DE APRENDIZAJE, ESTÁNDARES Y EVALUACIÓN POR SESIÓN
- Crea un bloque/cuadro individual y secuencial para **cada una de las {total_sesiones} sesiones** (del N.° 1 al N.° {total_sesiones}), asegurando progresión pedagógica (de lo simple a lo complejo) y equilibrando las 3 competencias del área.
- Para CADA sesión, presenta:
  > **ESTÁNDAR DE APRENDIZAJE CNEB ({ciclo_actual}):** [Texto completo del estándar correspondiente al ciclo tal como esta en el CNEB, resaltando en **negrita** únicamente la parte que se moviliza en esa sesión].
  
  | Competencia y Capacidades (Colocar ÚNICAMENTE la competencia principal de esta sesión) | Desempeño Precisado (Colocar el desempeño completo del grado según CNEB, resaltando en **negrita** únicamente la parte precisada) | Criterios de Evaluación (Exactamente 3 criterios observables y medibles integrados sin etiquetas) | Evidencia e Instrumento (Actuación del estudiante + Lista de cotejo/Escala/Rúbrica) |

### V. SECUENCIA DE SESIONES DE APRENDIZAJE
- Elabora un cuadro consolidado de 3 columnas con las {total_sesiones} sesiones en orden estricto:

| Título de la Sesión (incluyendo duración) | Propósito de la Sesión (qué lograrán los estudiantes) | Gráfico / Esquema General de la Sesión (flujo visual de Inicio, organización de estaciones/cancha en Desarrollo y Cierre) |

### VI. MATERIALES Y RECURSOS
- **1. Materiales a utilizar en las sesiones:** Material deportivo (conos, aros, balones, cuerdas, colchonetas), material de control/evaluación y kit de higiene/hidratación (agua, jabón, toalla, polo de cambio).
- **2. Recursos utilizados para la elaboración de la Unidad:** Documentos normativos del MINEDU (CNEB, Programa Curricular de Educación Primaria, Cartilla de Planificación Curricular) y documentos de gestión de la I.E.

### VII. CIERRE FORMAL
- Lugar y fecha: {lugar_fecha}
- Tabla de firmas de 2 columnas: `V.° B.° DIRECTORA ({director})` a la izquierda y `DOCENTE DEL ÁREA - {docente}` a la derecha.
"""


def obtener_prompt_proyecto(
    num_doc, ciclo_actual, grado_seccion, dre_ugel, ie_nombre, docente, director,
    duracion_semanas, sesiones_por_semana, fechas_duracion, problema_contexto,
    producto_unidad, cneb_datos_text, lugar_fecha="Ica, 2026"
):
    total_sesiones = duracion_semanas * sesiones_por_semana
    return f"""
Actúa como un Especialista Pedagógico del Ministerio de Educación de Perú (MINEDU) en el área de Educación Física. Diseña un PROYECTO DE APRENDIZAJE completo, innovador y alineado al CNEB.

🚨 REGLAS CRÍTICAS:
1. LLEGA OBLIGATORIAMENTE HASTA EL CIERRE FORMAL Y FIRMAS.
2. DESARROLLA TODAS LAS {total_sesiones} SESIONES UNA POR UNA SIN OMITIR NINGUNA.

DATOS OFICIALES DEL CNEB ({grado_seccion} - {ciclo_actual}):
{cneb_datos_text}

DATOS BASE DEL PROYECTO:
- N° de Proyecto: Proyecto N° {num_doc} | DRE/UGEL: {dre_ugel} | I.E.: {ie_nombre}
- Directora: {director} | Docente: {docente}
- Grado y Ciclo: {grado_seccion} ({ciclo_actual})
- Duración: {duracion_semanas} semanas ({total_sesiones} sesiones) - {fechas_duracion}
- Problemática / Interés: {problema_contexto}
- Producto Final: {producto_unidad}

ESTRUCTURA OBLIGATORIA DEL PROYECTO:
# **PROYECTO DE APRENDIZAJE N.° {num_doc}**
## **"[TÍTULO CREATIVO DEL PROYECTO DEPORTIVO / LÚDICO]"**

### I. DATOS INFORMATIVOS (Tabla completa)
### II. SITUACIÓN SIGNIFICATIVA (Contexto, Problema, Reto con 3 preguntas y Propósito)
### III. ENFOQUES TRANSVERSALES (Tabla de 3 columnas con 2 enfoques)
### IV. NEGOCIACIÓN Y PLANIFICACIÓN CON LOS ESTUDIANTES (Tabla: ¿Qué queremos hacer? | ¿Cómo lo haremos? | ¿Qué necesitamos? | ¿Cómo nos daremos cuenta de que lo logramos?)
### V. MATRIZ DE PROPÓSITOS DE APRENDIZAJE POR COMPETENCIA (Estándar completo arriba con negrita en lo movilizado + Tabla con Sesión, Desempeño completo con negrita en lo precisado, 3 Criterios de evaluación, Evidencia e Instrumento)
### VI. PLANIFICACIÓN CRONOLÓGICA DE LAS {total_sesiones} SESIONES (Tabla de 3 columnas: Denominación de la sesión | Propósito detallado | Representación gráfica de la cancha/patio)
### VII. PRODUCTOS DEL PROYECTO (Práctico/Intangible y Tangible: {producto_unidad})
### VIII. MATERIALES, RECURSOS Y CIERRE FORMAL (Lugar y fecha: {lugar_fecha}, tabla de firmas de Directora y Docente)
"""


def obtener_prompt_sesion(
    num_doc, ciclo_actual, grado_seccion, ie_nombre, director, docente, fecha_sugerida,
    duracion_sesion, tipo_motivacion, titulo_sesion, comps_str, cap_str,
    est_str, desemp_str, crit_str, evid_str, enfoque_str,
    mat_patio_str, mat_est_str, cneb_datos_sesion_txt,
    contexto_unidad_previa="", contexto_libros_ef="", lista_estudiantes_txt=""
):
    bloque_coherencia = ""
    if contexto_unidad_previa.strip():
        bloque_coherencia = f"""
🚨 CONTEXTO DE COHERENCIA OBLIGATORIA (EXTRAÍDO DE LA UNIDAD/PROYECTO SUBIDO POR EL DOCENTE):
El docente ha cargado su planificación previa. DEBES respetar estrictamente la secuencia didáctica, el título asignado para la Sesión N.° {num_doc}, su competencia, desempeño precisado, criterios y continuidad respecto a las sesiones anteriores y posteriores:
\"\"\"
{contexto_unidad_previa}
\"\"\"
"""

    bloque_bibliografia = ""
    if contexto_libros_ef.strip():
        bloque_bibliografia = f"""
📚 BASE BIBLIOGRÁFICA DE INNOVACIÓN EN EDUCACIÓN FÍSICA (LIBROS Y MANUALES DEL DOCENTE):
Utiliza los fundamentos, juegos motores, dinámicas predeportivas y enfoques modernos de estos textos especializados para diseñar las actividades del Desarrollo, haciéndolas altamente motivadoras, lúdicas y adaptadas a la edad de los niños:
\"\"\"
{contexto_libros_ef}
\"\"\"
"""

    if lista_estudiantes_txt.strip():
        instruccion_lista = f"Incluye EXACTAMENTE la siguiente nómina oficial de estudiantes extraída del padrón del docente:\n{lista_estudiantes_txt}"
    else:
        instruccion_lista = "Deja una tabla lista con 30 filas numeradas (del 1 al 30) con columnas para Apellidos y Nombres, los 3 Criterios de Evaluación (Logrado / En Proceso / Inicio) y Observaciones."

    return f"""
Actúa como un especialista pedagógico en el área de Educación Física del Ministerio de Educación del Perú (MINEDU), con dominio pleno del Currículo Nacional de la Educación Básica (CNEB), el enfoque de la corporeidad, la praxiología motriz y la evaluación formativa.

Elabora una SESIÓN DE APRENDIZAJE completa, detallada, moderna y lista para imprimir en Word (.docx) para {grado_seccion} ({ciclo_actual}).

{bloque_coherencia}
{bloque_bibliografia}

DATOS OFICIALES DEL CNEB:
{cneb_datos_sesion_txt}

PARÁMETROS DE LA SESIÓN:
- Institución Educativa: {ie_nombre}
- Directora: {director}
- Docente de Educación Física: {docente}
- Grado / Sección / Ciclo: {grado_seccion} ({ciclo_actual})
- N.° de Sesión: {num_doc}
- Título de la Sesión: "{titulo_sesion}"
- Duración: {duracion_sesion}
- Fecha: {fecha_sugerida}
- Competencia(s) a trabajar: {comps_str}
- Capacidades: {cap_str}
- Estándar: {est_str}
- Desempeño precisado: {desemp_str}
- Criterios: {crit_str}
- Evidencia: {evid_str}
