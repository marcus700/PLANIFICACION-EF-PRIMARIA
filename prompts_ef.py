# ==============================================================================
# PROMPTS MAESTROS ESPECIALIZADOS DE EDUCACIÓN FÍSICA (CNEB - MINEDU PERÚ)
# ==============================================================================


def obtener_prompt_unidad(
    num_doc, ciclo_actual, grado_seccion, ie_nombre, docente, director,
    duracion_semanas, sesiones_por_semana, fechas_duracion, problema_contexto,
    producto_unidad, cneb_datos_text, lugar_fecha="Ica, 2026",
    contexto_libros_ef=""
):
    total_sesiones = duracion_semanas * sesiones_por_semana
    bloque_libros = ""
    if contexto_libros_ef.strip():
        bloque_libros = f"""
📚 BIBLIOTECA DE REFERENCIA EN EDUCACIÓN FÍSICA (USA ESTOS ENFOQUES, JUEGOS Y DINÁMICAS):
---
{contexto_libros_ef[:9000]}
---
"""

    return f"""
Actúa como un especialista pedagógico del Ministerio de Educación del Perú (MINEDU) en el área de Educación Física.
Genera una UNIDAD DE APRENDIZAJE completa y rigurosa alineada al Currículo Nacional de la Educación Básica (CNEB).

🚨 REGLAS CRÍTICAS DE COMPLETITUD, VELOCIDAD Y ESTÁNDARES:
1. DEBES FINALIZAR EL DOCUMENTO OBLIGATORIAMENTE HASTA LA SECCIÓN VII (CIERRE FORMAL Y FIRMAS DE DIRECTORA Y DOCENTE). QUEDA PROHIBIDO CORTAR EL DOCUMENTO.
2. DESARROLLA TODAS LAS {total_sesiones} SESIONES ({duracion_semanas} semanas, {sesiones_por_semana} por semana). PROHIBIDO USAR PUNTOS SUSPENSIVOS (...).
3. FÓRMULA PARA TÍTULOS DE SESIONES: Usa "¡Verbo en plural + acción directa + reto físico!" con lenguaje sencillo, motivador y centrado en el juego o deporte.
4. REGLA ESTRICTA DE ESTÁNDAR Y DESEMPEÑO COMPLETOS:
   - En cada sesión de la Sección IV, el ESTÁNDAR DE APRENDIZAJE DEL {ciclo_actual} DEBE TRANSCRIBIRSE 100% COMPLETO PALABRA POR PALABRA (tal como figura en los datos oficiales del CNEB abajo), PROHIBIDO resumirlo o cortarlo, resaltando ÚNICAMENTE en **negrita** la parte exacta que se moviliza en esa sesión (nunca pongas todo el estándar en negrita).
   - De igual forma, el DESEMPEÑO del grado debe transcribirse completo según el CNEB, resaltando ÚNICAMENTE en **negrita** la parte precisada para la sesión.
5. CRITERIOS DE EVALUACIÓN Y SÍNTESIS: Redacta exactamente **3 criterios de evaluación** observables, medibles y concisos (1 línea directa por criterio, sin escribir 'Acción:', 'Contenido:' ni 'Condición:'). Mantén la Situación Significativa en 2 párrafos concretos y los esquemas de la Sección V directos y breves para agilizar la lectura.
{bloque_libros}
DATOS OFICIALES DEL CNEB ({grado_seccion} - {ciclo_actual}):
{cneb_datos_text}

DATOS BASE DE LA UNIDAD:
- N° de Unidad: Unidad N° {num_doc}
- Institución Educativa: {ie_nombre}
- Directora: {director}
- Docente de Educación Física: {docente}
- Nivel / Ciclo / Grado: Educación Primaria / {ciclo_actual} / {grado_seccion}
- Duración: {duracion_semanas} semanas / {total_sesiones} sesiones ({fechas_duracion})
- Temática / Problemática central: {problema_contexto}
- Producto de la Unidad: {producto_unidad}
- Lugar y fecha: {lugar_fecha}

---

ESTRUCTURA OBLIGATORIA DE LA UNIDAD DE APRENDIZAJE:

# UNIDAD DE APRENDIZAJE N.° {num_doc}
## "[TÍTULO MOTIVADOR DE LA UNIDAD ENFOCADO EN JUEGO, DEPORTE Y CORPOREIDAD]"

### I. DATOS INFORMATIVOS

| DATOS INFORMATIVOS | DETALLE |
|---|---|
| Institución Educativa | {ie_nombre} |
| Directora | {director} |
| Docente de Educación Física | {docente} |
| Nivel / Ciclo / Grado | Educación Primaria / {ciclo_actual} / {grado_seccion} |
| Área Curricular | Educación Física |
| Duración y Periodo | {duracion_semanas} semanas ({total_sesiones} sesiones) - {fechas_duracion} |
| Producto de la Unidad | {producto_unidad} |

### II. SITUACIÓN SIGNIFICATIVA
- Redactada en 2 párrafos concisos en contexto real del estudiante sobre: {problema_contexto}, justificando el rol del juego motor e iniciación deportiva.
- Finaliza con **2 preguntas retadoras** motivadoras.

### III. ENFOQUES TRANSVERSALES

| Enfoque Transversal | Valor(es) | Actitudes / Acciones Observables en Educación Física |
|---|---|---|
(Incluye 2 enfoques transversales pertinentes)

### IV. MATRIZ DE PROPÓSITOS DE APRENDIZAJE, ESTÁNDARES Y EVALUACIÓN POR SESIÓN
- Crea un bloque/cuadro individual para **cada una de las {total_sesiones} sesiones** (Sesión N.° 1 hasta Sesión N.° {total_sesiones}), asegurando progresión pedagógica y equilibrando las 3 competencias del área.
- Para CADA sesión, presenta exactamente este formato:

#### SESIÓN N.° [X]: "[Título de la sesión]"
> **ESTÁNDAR DE APRENDIZAJE CNEB ({ciclo_actual}):** [Texto 100% completo del estándar correspondiente al ciclo según el CNEB sin recortes ni "...", resaltando ÚNICAMENTE en **negrita** la parte que se moviliza en esta sesión].

| Competencia y Capacidades | Desempeño Precisado | Criterios de Evaluación | Evidencia e Instrumento |
|---|---|---|---|
| (Únicamente la competencia principal de esta sesión y sus capacidades, o articuladas en la sesión final) | (Desempeño completo del grado según CNEB, resaltando en **negrita** únicamente la parte precisada) | (Exactamente 3 criterios observables y concisos de 1 línea) | (Actuación concreta + Lista de cotejo / Escala / Rúbrica) |

### V. SECUENCIA DE SESIONES DE APRENDIZAJE
Elabora un cuadro consolidado con las {total_sesiones} sesiones en orden estricto (1 al {total_sesiones}), manteniendo los mismos títulos de la Sección IV:

| N.° | Título de la Sesión (incluyendo duración) | Propósito de la Sesión (qué lograrán los estudiantes) | Gráfico / Esquema General de la Sesión (breve: Inicio / Estaciones en Desarrollo / Cierre) |
|---|---|---|---|

### VI. MATERIALES Y RECURSOS
- **1. Materiales a utilizar en las sesiones:** Material deportivo (conos, aros, balones, cuerdas, colchonetas), material de control/evaluación y kit de higiene/hidratación (agua, jabón, toalla, polo de cambio).
- **2. Recursos utilizados para la elaboración de la Unidad:** Documentos normativos del MINEDU (CNEB, Programa Curricular de Educación Primaria, Cartilla de Planificación Curricular) y documentos de gestión de la I.E.

### VII. CIERRE FORMAL
- Lugar y fecha: {lugar_fecha}

| V.° B.° DIRECTORA | DOCENTE DEL ÁREA |
|---|---|
| ______________________________<br>**{director}**<br>Directora de la I.E. | ______________________________<br>**{docente}**<br>Profesor(a) de Educación Física |
"""


def obtener_prompt_proyecto(
    num_doc, ciclo_actual, grado_seccion, dre_ugel, ie_nombre, docente, director,
    duracion_semanas, sesiones_por_semana, fechas_duracion, problema_contexto,
    producto_unidad, cneb_datos_text, lugar_fecha="Ica, 2026",
    contexto_libros_ef=""
):
    total_sesiones = duracion_semanas * sesiones_por_semana
    bloque_libros = ""
    if contexto_libros_ef.strip():
        bloque_libros = f"""
📚 BIBLIOTECA DE REFERENCIA EN EDUCACIÓN FÍSICA:
---
{contexto_libros_ef[:9000]}
---
"""

    return f"""
Actúa como un Especialista Pedagógico del Ministerio de Educación de Perú (MINEDU) en el área de Educación Física. Diseña un PROYECTO DE APRENDIZAJE completo, innovador y alineado al CNEB.

🚨 REGLAS CRÍTICAS:
1. LLEGA OBLIGATORIAMENTE HASTA EL CIERRE FORMAL Y FIRMAS (SECCIÓN VIII).
2. DESARROLLA TODAS LAS {total_sesiones} SESIONES UNA POR UNA SIN OMITIR NINGUNA NI USAR "...".
3. ESTÁNDARES Y DESEMPEÑOS COMPLETOS: Transcribe cada estándar y desempeño 100% íntegro según el CNEB, resaltando ÚNICAMENTE en **negrita** la parte movilizada/precisada.
4. CRITERIOS: Exactamente 3 criterios observables y medibles por sesión (Acción + Contenido + Condición sin etiquetas).
{bloque_libros}
DATOS OFICIALES DEL CNEB ({grado_seccion} - {ciclo_actual}):
{cneb_datos_text}

DATOS BASE DEL PROYECTO:
- N° de Proyecto: Proyecto N° {num_doc} | DRE/UGEL: {dre_ugel} | I.E.: {ie_nombre}
- Directora: {director} | Docente: {docente}
- Grado y Ciclo: {grado_seccion} ({ciclo_actual})
- Duración: {duracion_semanas} semanas ({total_sesiones} sesiones) - {fechas_duracion}
- Problemática / Interés: {problema_contexto}
- Producto Final: {producto_unidad}
- Lugar y fecha: {lugar_fecha}

ESTRUCTURA OBLIGATORIA DEL PROYECTO:
# PROYECTO DE APRENDIZAJE N.° {num_doc}
## "[TÍTULO CREATIVO DEL PROYECTO DEPORTIVO / LÚDICO]"

### I. DATOS INFORMATIVOS

| DATOS INFORMATIVOS | DETALLE |
|---|---|
| DRE / UGEL | {dre_ugel} |
| Institución Educativa | {ie_nombre} |
| Directora | {director} |
| Docente de Educación Física | {docente} |
| Nivel / Ciclo / Grado | Educación Primaria / {ciclo_actual} / {grado_seccion} |
| Duración y Periodo | {duracion_semanas} semanas ({total_sesiones} sesiones) - {fechas_duracion} |
| Producto del Proyecto | {producto_unidad} |

### II. SITUACIÓN SIGNIFICATIVA
(Contexto real, Problema motriz/saludable, Reto con 3 preguntas y Propósito del proyecto)

### III. ENFOQUES TRANSVERSALES

| Enfoque Transversal | Valor(es) | Actitudes / Acciones Observables en Educación Física |
|---|---|---|
(Incluye 2 enfoques transversales pertinentes)

### IV. NEGOCIACIÓN Y PLANIFICACIÓN CON LOS ESTUDIANTES

| ¿Qué queremos hacer? | ¿Cómo lo haremos? | ¿Qué necesitamos? | ¿Cómo nos daremos cuenta de que lo logramos? |
|---|---|---|---|

### V. MATRIZ DE PROPÓSITOS DE APRENDIZAJE POR COMPETENCIA
(Organiza para C1, C2 y C3. Encima de cada competencia coloca su Estándar CNEB 100% completo resaltando en **negrita** solo lo movilizado, y debajo su tabla):
> **ESTÁNDAR DE APRENDIZAJE CNEB ({ciclo_actual}):** [Texto íntegro del estándar con **negrita** en lo movilizado]

| Sesión y Título | Competencia / Capacidades | Desempeño Precisado (completo con **negrita** en lo precisado) | Criterios de Evaluación (3 criterios) | Evidencia e Instrumento |
|---|---|---|---|---|

### VI. PLANIFICACIÓN CRONOLÓGICA DE LAS {total_sesiones} SESIONES

| N.° | Denominación de la sesión | Propósito detallado de la sesión | Representación gráfica de la cancha/patio |
|---|---|---|---|

### VII. PRODUCTOS DEL PROYECTO
- **Producto Práctico / Intangible:** [Descripción]
- **Producto Tangible:** {producto_unidad}

### VIII. MATERIALES, RECURSOS Y CIERRE FORMAL
- Materiales deportivos, kit de higiene y documentos normativos del MINEDU.
- Lugar y fecha: {lugar_fecha}

| V.° B.° DIRECTORA | DOCENTE DEL ÁREA |
|---|---|
| ______________________________<br>**{director}**<br>Directora de la I.E. | ______________________________<br>**{docente}**<br>Profesor(a) de Educación Física |
"""


def obtener_prompt_sesion(
    num_doc, ciclo_actual, grado_seccion, ie_nombre, director, docente, fecha_sugerida,
    duracion_sesion, tipo_motivacion, titulo_sesion, comps_str, cap_str,
    est_str, desemp_str, crit_str, evid_str, enfoque_str,
    mat_patio_str, mat_est_str, cantidad_estudiantes, cneb_datos_sesion_txt,
    contexto_unidad_previa="", contexto_libros_ef="", lista_estudiantes_txt="",
    extracto_sesion_exacta="", tomar_de_unidad=True, detalle_motivacion=""
):
    bloque_coherencia = ""
    if contexto_unidad_previa.strip():
        bloque_extracto = ""
        if extracto_sesion_exacta.strip():
            bloque_extracto = f"""
🎯 BLOQUE EXACTO ENCONTRADO PARA LA SESIÓN N.° {num_doc} EN LA UNIDAD/PROYECTO SUBIDO (USA ESTA SESIÓN Y NO OTRA):
---
{extracto_sesion_exacta}
---
"""
        regla_prioridad = (
            "Si los parámetros generales indican una competencia por defecto distinta a la de la Sesión N.° "
            f"{num_doc} en la Unidad subida, PREVALECE OBLIGATORIAMENTE la Competencia, Capacidad, Estándar, Desempeño Precisado, Criterios, Evidencia y Título de la Sesión N.° {num_doc} de la Unidad."
            if tomar_de_unidad
            else "Usa la Unidad subida como contexto de progresión didáctica respetando los ajustes manuales del docente."
        )
        bloque_coherencia = f"""
🚨 CONTEXTO DE COHERENCIA OBLIGATORIA (PRIORIDAD ABSOLUTA #1):
El docente ha cargado su Unidad/Proyecto previo y solicitó generar ESPECÍFICAMENTE la **SESIÓN N.° {num_doc}** (correspondiente a {grado_seccion}).
1. QUEDA TERMINANTEMENTE PROHIBIDO tomar la Sesión 1, Sesión 3 u otra sesión distinta a la **Sesión N.° {num_doc}**.
2. {regla_prioridad}
3. Respeta la continuidad respecto a las sesiones anteriores y posteriores de esa Unidad.
{bloque_extracto}
TEXTO COMPLETO DE REFERENCIA DE LA UNIDAD/PROYECTO SUBIDO:
---
{contexto_unidad_previa[:24000]}
---
"""

    bloque_bibliografia = ""
    if contexto_libros_ef.strip():
        bloque_bibliografia = f"""
📚 BASE BIBLIOGRÁFICA DE INNOVACIÓN EN EDUCACIÓN FÍSICA (LIBROS Y MANUALES DEL DOCENTE):
Utiliza los fundamentos, juegos motores, dinámicas predeportivas y enfoques modernos de estos textos especializados para diseñar las actividades del Desarrollo, haciéndolas altamente motivadoras, lúdicas y adaptadas a la edad de los niños:
---
{contexto_libros_ef[:9000]}
---
"""

    nota_motivacion = f" (Tema/Idea solicitada por el docente: {detalle_motivacion.strip()})" if detalle_motivacion.strip() else ""

    if lista_estudiantes_txt.strip():
        instruccion_lista = (
            f"Incluye EXACTAMENTE la siguiente nómina completa de estudiantes extraída del padrón del docente, "
            f"en una tabla con columnas SÍ / NO por cada criterio:\n\n"
            f"| N.° | Apellidos y Nombres | C1: SÍ | C1: NO | C2: SÍ | C2: NO | C3: SÍ | C3: NO |\n"
            f"|---|---|---|---|---|---|---|---|\n\n"
            f"NÓMINA OFICIAL DEL GRADO/SECCIÓN:\n{lista_estudiantes_txt}"
        )
    else:
        instruccion_lista = (
            "Genera una tabla completa con **30 filas numeradas obligatoriamente (del 1 al 30)** listas para completar, "
            "con columnas SÍ / NO por cada criterio:\n\n"
            "| N.° | Apellidos y Nombres | C1: SÍ | C1: NO | C2: SÍ | C2: NO | C3: SÍ | C3: NO |\n"
            "|---|---|---|---|---|---|---|---|"
        )

    return f"""
Actúa como un especialista pedagógico en el área de Educación Física del Ministerio de Educación del Perú (MINEDU), con dominio pleno del Currículo Nacional de la Educación Básica (CNEB), el enfoque de la corporeidad y la evaluación formativa.

Elabora una Sesión de Aprendizaje completa, detallada y lista para imprimir en formato Word (.docx) editable, con los siguientes parámetros:
• I.E.: {ie_nombre}
• Directora: {director}
• Docente: Prof. {docente} (docente varón)
• Nivel y Grado / Sección: Primaria - {grado_seccion} ({ciclo_actual})
• N.° de Sesión y Título: Sesión N.° {num_doc}: "{titulo_sesion}"
• Duración de la sesión: {duracion_sesion}
• Fecha: {fecha_sugerida}
• Cantidad de estudiantes: {cantidad_estudiantes}
• Competencia(s) a trabajar: {comps_str}
• Capacidades:
{cap_str}
• Estándar: {est_str}
• Desempeño precisado: {desemp_str}
• Criterios: {crit_str}
• Evidencia: {evid_str}
• Enfoque(s) transversal(es): {enfoque_str}
• Tipo de Motivación elegida: {tipo_motivacion}{nota_motivacion}
• Materiales exactos disponibles (con cantidades reales): {mat_patio_str} (y kit personal del estudiante: {mat_est_str})

{bloque_coherencia}
{bloque_bibliografia}

DATOS OFICIALES DEL CNEB PARA EL GRADO Y CICLO:
{cneb_datos_sesion_txt}

---

ESTRUCTURA Y FORMATO OBLIGATORIO DEL DOCUMENTO WORD (.DOCX):

# SESIÓN DE APRENDIZAJE DE EDUCACIÓN FÍSICA N.° {num_doc}
## "[TÍTULO EXACTO DE LA SESIÓN N.° {num_doc} EN MAYÚSCULAS]"

### I. DATOS INFORMATIVOS

| DATOS INFORMATIVOS | DETALLE |
|---|---|
| Institución Educativa | {ie_nombre} |
| Directora | {director} |
| Docente | Prof. {docente} |
| Área | Educación Física |
| Nivel / Ciclo / Grado y Sección | Educación Primaria / {ciclo_actual} / {grado_seccion} |
| Cantidad de Estudiantes | {cantidad_estudiantes} |
| Tipo de Motivación | {tipo_motivacion} |
| Duración | {duracion_sesion} |
| Fecha | {fecha_sugerida} |

### II. PROPÓSITOS DE APRENDIZAJE
> **ESTÁNDAR DE APRENDIZAJE CNEB ({ciclo_actual}):** [Coloca el texto 100% COMPLETO del estándar del ciclo correspondiente según el CNEB sin recortes ni "...", resaltando en **negrita** exclusivamente la parte que se moviliza en la sesión].

| Competencia y Capacidades | Desempeño Precisado | Criterios de Evaluación | Evidencia | Instrumento |
|---|---|---|---|---|
| (Competencia y capacidades exactas de la Sesión N.° {num_doc}) | (Desempeño completo del grado según CNEB, resaltando en **negrita** únicamente la parte precisada) | (Exactamente 3 criterios observables y medibles integrados sin etiquetas) | (Evidencia de aprendizaje) | Lista de cotejo |

- **Propósito de la sesión:** [Redactado debajo de la tabla en lenguaje sencillo y motivador para los estudiantes, coherente con la Sesión N.° {num_doc}].

### III. ENFOQUES TRANSVERSALES

| Enfoque Transversal | Valor(es) | Actitudes o acciones observables |
|---|---|---|
(Basado en: {enfoque_str})

### IV. PREPARACIÓN DE LA SESIÓN

| ¿Qué necesitamos hacer antes de la sesión? | ¿Qué recursos o materiales se utilizarán con cantidades exactas? |
|---|---|
| (Acciones previas del docente, demarcación del patio y organización para {cantidad_estudiantes}) | ({mat_patio_str} / {mat_est_str}) |

### V. SECUENCIA DIDÁCTICA (MOMENTOS DE LA SESIÓN)

#### INICIO (20 min)
Redactado en **PRIMERA PERSONA DEL PLURAL Y TIEMPO PRESENTE**:
- **Saludo:** [Saludo cálido y verificación de uniforme/salud en el patio].

**CUADRO DE MOTIVACIÓN ({tipo_motivacion.upper()}):**

| Motivación ({tipo_motivacion}) | Recuadro para Ilustración / Afiche |
|---|---|
| **Desarrollo de la motivación ({tipo_motivacion}):** [Si eligió afiche/imagen educativa: describe el afiche educativo y cómo lo observamos con los niños; si eligió dinámica física inicial: detalla la dinámica rompehielo dosificada a {cantidad_estudiantes}; si eligió historia: narra el relato breve motivador]{nota_motivacion}. | **[ESPACIO PARA ILUSTRACIÓN TIPO AFICHE]:** [Descripción visual bien delimitada para insertar la imagen del afiche educativo con docente varón de Educación Física y niños/as con uniforme deportivo escolar peruano] |

- **Saberes Previos:** [Formulamos preguntas directas a partir de lo que los estudiantes observan en el afiche o dinámica de motivación].
- **Conflicto Cognitivo:** [Pregunta desafiante o reto motriz inicial].
- **Propósito:** [Comunicamos el propósito y los 3 criterios de evaluación de forma clara].
- **Acuerdos de Convivencia:** [2 a 3 acuerdos de respeto, cuidado del material y seguridad].
- **Activación Fisiológica:** [Calentamiento dinámico, movilidad articular y juegos breves dosificados exactamente a la cantidad real de {cantidad_estudiantes} y de materiales ({mat_patio_str})].

#### DESARROLLO (55 min)
Debe contener obligatoriamente **4 ACTIVIDADES PROGRESIVAS**, lúdicas e inclusivas, estrictamente dosificadas para la cantidad exacta de **{cantidad_estudiantes}** y los materiales reales (**{mat_patio_str}**).
🚨 **REGLA OBLIGATORIA:** Incluye **A UN LADO de cada actividad** (en columna derecha de tabla de 2 columnas, NO debajo) un recuadro bien delimitado con la descripción visual para insertar su ilustración tipo afiche/caricatura (con docente varón y niños/as con uniforme deportivo escolar peruano):

| Actividad Progresiva N.° 1 (Exploración / Básica) | Recuadro para Ilustración (Tipo Afiche / Caricatura) |
|---|---|
| **Nombre de la Actividad 1:** "..." <br> **Organización y dosificación ({cantidad_estudiantes} y materiales exactos):** ... <br> **Descripción paso a paso y reglas:** ... <br> **Variante inclusiva:** ... | **[ESPACIO PARA ILUSTRACIÓN TIPO AFICHE/CARICATURA]:** [Descripción visual detallada: docente varón de Educación Física y niños/as con uniforme deportivo escolar peruano ejecutando exactamente esta Actividad 1 con los materiales indicados] |

| Actividad Progresiva N.° 2 (Coordinación / Parejas o Pequeños Grupos) | Recuadro para Ilustración (Tipo Afiche / Caricatura) |
|---|---|
| **Nombre de la Actividad 2:** "..." <br> **Organización y dosificación ({cantidad_estudiantes} y materiales exactos):** ... <br> **Descripción paso a paso y reglas:** ... <br> **Variante inclusiva:** ... | **[ESPACIO PARA ILUSTRACIÓN TIPO AFICHE/CARICATURA]:** [Descripción visual detallada: docente varón de Educación Física y niños/as con uniforme deportivo escolar peruano ejecutando exactamente esta Actividad 2 con los materiales indicados] |

| Actividad Progresiva N.° 3 (Complejización / Reto y Estrategia) | Recuadro para Ilustración (Tipo Afiche / Caricatura) |
|---|---|
| **Nombre de la Actividad 3:** "..." <br> **Organización y dosificación ({cantidad_estudiantes} y materiales exactos):** ... <br> **Descripción paso a paso y reglas:** ... <br> **Variante inclusiva:** ... | **[ESPACIO PARA ILUSTRACIÓN TIPO AFICHE/CARICATURA]:** [Descripción visual detallada: docente varón de Educación Física y niños/as con uniforme deportivo escolar peruano ejecutando exactamente esta Actividad 3 con los materiales indicados] |

| Actividad Progresiva N.° 4 (Juego de Aplicación / Consolidación) | Recuadro para Ilustración (Tipo Afiche / Caricatura) |
|---|---|
| **Nombre de la Actividad 4:** "..." <br> **Organización y dosificación ({cantidad_estudiantes} y materiales exactos):** ... <br> **Descripción paso a paso, reglas y puntuación:** ... <br> **Variante inclusiva:** ... | **[ESPACIO PARA ILUSTRACIÓN TIPO AFICHE/CARICATURA]:** [Descripción visual detallada: docente varón de Educación Física y niños/as con uniforme deportivo escolar peruano ejecutando exactamente este juego final con los materiales indicados] |

#### CIERRE (15 min)
- **Vuelta a la calma:** [Ejercicios de respiración profunda y estiramientos suaves].
- **Metacognición:** [3 a 4 preguntas reflexivas explícitas sobre lo aprendido y cómo lo lograron].
- **Higiene e hidratación:** [Hidratación consciente, lavado de manos con agua y jabón, secado con toalla y cambio de polo].

### VI. INSTRUMENTO DE EVALUACIÓN: LISTA DE COTEJO
- **Grado y Sección:** {grado_seccion} | **Fecha:** {fecha_sugerida} | **Competencia:** (Competencia exacta trabajada en la Sesión N.° {num_doc})
- **Criterios evaluados:** **C1:** [...] | **C2:** [...] | **C3:** [...]
- **Leyenda:** **✓ = Logrado** / **X = En proceso**

{instruccion_lista}

---

| V.° B.° DIRECTORA | DOCENTE DEL ÁREA |
|---|---|
| ______________________________<br>**{director}**<br>Directora de la I.E. | ______________________________<br>**Prof. {docente}**<br>Profesor de Educación Física |
"""
