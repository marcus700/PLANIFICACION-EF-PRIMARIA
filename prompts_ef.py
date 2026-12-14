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
{contexto_libros_ef}
---
"""

    return f"""
Actúa como un especialista pedagógico del Ministerio de Educación del Perú (MINEDU) en el área de Educación Física.
Genera una UNIDAD DE APRENDIZAJE completa, extensa y rigurosa alineada al Currículo Nacional de la Educación Básica (CNEB).

🚨 REGLAS CRÍTICAS DE COMPLETITUD, ESTÁNDARES Y ESTRUCTURA:
1. DEBES FINALIZAR EL DOCUMENTO OBLIGATORIAMENTE HASTA LA SECCIÓN VII (CIERRE FORMAL Y FIRMAS DE DIRECTORA Y DOCENTE). QUEDA PROHIBIDO CORTAR EL DOCUMENTO.
2. DESARROLLA TODAS LAS {total_sesiones} SESIONES ({duracion_semanas} semanas, {sesiones_por_semana} por semana). PROHIBIDO USAR PUNTOS SUSPENSIVOS (...).
3. FÓRMULA PARA TÍTULOS DE SESIONES: Usa "¡Verbo en plural + acción directa + reto físico!" con lenguaje sencillo, motivador y centrado en el juego o deporte.
4. REGLA ESTRICTA DE ESTÁNDAR Y DESEMPEÑO COMPLETOS:
   - En cada sesión de la Sección IV, el ESTÁNDAR DE APRENDIZAJE DEL {ciclo_actual} DEBE TRANSCRIBIRSE 100% COMPLETO PALABRA POR PALABRA (tal como figura en los datos oficiales del CNEB abajo), PROHIBIDO resumirlo o cortarlo, resaltando ÚNICAMENTE en **negrita** la parte exacta que se moviliza en esa sesión (nunca pongas todo el estándar en negrita).
   - De igual forma, el DESEMPEÑO del grado debe transcribirse completo según el CNEB, resaltando ÚNICAMENTE en **negrita** la parte precisada para la sesión.
5. CRITERIOS DE EVALUACIÓN: Redacta exactamente **3 criterios de evaluación** observables y medibles por sesión (Acción + Contenido + Condición, integrados sin escribir esas etiquetas).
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
- Redactada en contexto real del estudiante, planteando una problemática motriz, saludable y de convivencia relacionada con: {problema_contexto}.
- Incluye una justificación técnica sobre cómo el juego motor y la iniciación deportiva desarrollan sus capacidades físicas y coordinativas.
- Finaliza con **2 a 3 preguntas retadoras** motivadoras.

### III. ENFOQUES TRANSVERSALES

| Enfoque Transversal | Valor(es) | Actitudes / Acciones Observables en Educación Física |
|---|---|---|
(Incluye 2 enfoques transversales pertinentes)

### IV. MATRIZ DE PROPÓSITOS DE APRENDIZAJE, ESTÁNDARES Y EVALUACIÓN POR SESIÓN
- Crea un bloque/cuadro individual y separado para **cada una de las {total_sesiones} sesiones** (Sesión N.° 1 hasta Sesión N.° {total_sesiones}), asegurando progresión pedagógica (de lo simple a lo complejo) y equilibrando las 3 competencias del área (articulándolas en la sesión final).
- Para CADA sesión, presenta exactamente este formato:

#### SESIÓN N.° [X]: "[Título de la sesión]"
> **ESTÁNDAR DE APRENDIZAJE CNEB ({ciclo_actual}):** [Texto 100% completo del estándar correspondiente al ciclo según el CNEB sin recortes ni "...", resaltando ÚNICAMENTE en **negrita** la parte que se moviliza en esta sesión].

| Competencia y Capacidades | Desempeño Precisado | Criterios de Evaluación | Evidencia e Instrumento |
|---|---|---|---|
| (Únicamente la competencia principal de esta sesión y sus capacidades, o articuladas en la sesión final) | (Desempeño completo del grado según CNEB, resaltando en **negrita** únicamente la parte precisada) | (Exactamente 3 criterios observables y medibles integrados sin etiquetas) | (Actuación/producto del estudiante + Lista de cotejo / Escala de valoración / Rúbrica) |

### V. SECUENCIA DE SESIONES DE APRENDIZAJE
Elabora un cuadro consolidado con las {total_sesiones} sesiones en orden estricto (1 al {total_sesiones}), manteniendo los mismos títulos de la Sección IV:

| N.° | Título de la Sesión (incluyendo duración) | Propósito de la Sesión (qué lograrán los estudiantes) | Gráfico / Esquema General de la Sesión (flujo visual de Inicio, organización de espacio/estaciones/cancha en Desarrollo y Cierre) |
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
{contexto_libros_ef}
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
El docente ha cargado su Unidad/Proyecto previo y solicitó generar ESPECÍFICAMENTE la **SESIÓN N.° {num_doc}** (correspondiente al grado/sección {grado_seccion}).
1. QUEDA TERMINANTEMENTE PROHIBIDO tomar la Sesión 1, Sesión 3 u otra sesión distinta a la **Sesión N.° {num_doc}**.
2. {regla_prioridad}
3. Respeta la continuidad respecto a las sesiones anteriores y posteriores de esa Unidad.
{bloque_extracto}
TEXTO COMPLETO DE REFERENCIA DE LA UNIDAD/PROYECTO SUBIDO:
---
{contexto_unidad_previa[:28000]}
---
"""

    bloque_bibliografia = ""
    if contexto_libros_ef.strip():
        bloque_bibliografia = f"""
📚 BASE BIBLIOGRÁFICA DE INNOVACIÓN EN EDUCACIÓN FÍSICA (LIBROS Y MANUALES DEL DOCENTE):
Utiliza los fundamentos, juegos motores, dinámicas predeportivas y enfoques modernos de estos textos especializados para diseñar las actividades del Desarrollo, haciéndolas altamente motivadoras, lúdicas y adaptadas a la edad de los niños:
---
{contexto_libros_ef}
---
"""

    nota_motivacion = f" (Tema/Idea solicitada por el docente: {detalle_motivacion.strip()})" if detalle_motivacion.strip() else ""

    if lista_estudiantes_txt.strip():
        instruccion_lista = (
            f"Incluye EXACTAMENTE la siguiente nómina oficial de estudiantes extraída del padrón del docente, "
            f"en una tabla con columnas: `| N.° | Apellidos y Nombres | Criterio 1 (L / EP / I) | Criterio 2 (L / EP / I) | Criterio 3 (L / EP / I) | Observaciones |`:\n\n"
            f"{lista_estudiantes_txt}"
        )
    else:
        instruccion_lista = (
            "Genera una tabla completa con **30 filas numeradas obligatoriamente (del 1 al 30)** listas para completar, "
            "con columnas: `| N.° | Apellidos y Nombres | Criterio 1 (L / EP / I) | Criterio 2 (L / EP / I) | Criterio 3 (L / EP / I) | Observaciones |`."
        )

    return f"""
Actúa como un especialista pedagógico en el área de Educación Física del Ministerio de Educación del Perú (MINEDU), con dominio pleno del Currículo Nacional de la Educación Básica (CNEB), el enfoque de la corporeidad, la praxiología motriz y la evaluación formativa.

Elabora una SESIÓN DE APRENDIZAJE completa, detallada, moderna y lista para imprimir en Word (.docx) editable para {grado_seccion} ({ciclo_actual}).

{bloque_coherencia}
{bloque_bibliografia}

DATOS OFICIALES DEL CNEB:
{cneb_datos_sesion_txt}

PARÁMETROS DE LA SESIÓN:
- Institución Educativa: {ie_nombre}
- Directora: {director}
- Docente de Educación Física: {docente}
- Grado / Sección / Ciclo: {grado_seccion} ({ciclo_actual})
- Cantidad exacta de estudiantes: {cantidad_estudiantes}
- N.° de Sesión solicitado: {num_doc}
- Título de la Sesión: "{titulo_sesion}"
- Duración: {duracion_sesion}
- Fecha: {fecha_sugerida}
- Tipo de Motivación elegida: {tipo_motivacion}{nota_motivacion}
- Competencia(s) a trabajar: {comps_str}
- Capacidades:
{cap_str}
- Estándar: {est_str}
- Desempeño precisado: {desemp_str}
- Criterios: {crit_str}
- Evidencia: {evid_str}
- Enfoque(s) transversal(es): {enfoque_str}
- Materiales deportivos y del patio (con cantidades reales): {mat_patio_str}
- Recursos de higiene y del estudiante: {mat_est_str}

---

ESTRUCTURA Y FORMATO OBLIGATORIO DEL DOCUMENTO WORD (.DOCX):

# SESIÓN DE APRENDIZAJE DE EDUCACIÓN FÍSICA N.° {num_doc}
## "[TÍTULO EXACTO DE LA SESIÓN N.° {num_doc} EN MAYÚSCULAS]"

### I. DATOS INFORMATIVOS

| DATOS INFORMATIVOS | DETALLE |
|---|---|
| Institución Educativa | {ie_nombre} |
| Directora | {director} |
| Docente de Educación Física | {docente} |
| Área Curricular | Educación Física |
| Nivel / Ciclo / Grado y Sección | Educación Primaria / {ciclo_actual} / {grado_seccion} |
| Cantidad de Estudiantes | {cantidad_estudiantes} |
| Tipo de Motivación | {tipo_motivacion} |
| Duración | {duracion_sesion} |
| Fecha | {fecha_sugerida} |

### II. PROPÓSITOS DE APRENDIZAJE Y EVIDENCIAS
> **ESTÁNDAR DE APRENDIZAJE CNEB ({ciclo_actual}):** [Coloca el texto 100% COMPLETO del estándar del ciclo correspondiente a la competencia de la Sesión N.° {num_doc} sin recortes ni "...", resaltando ÚNICAMENTE en **negrita** exclusivamente la parte que se moviliza en esta sesión].

| Competencia / Capacidades | Desempeño Precisado | Criterios de Evaluación | Evidencia | Instrumento |
|---|---|---|---|---|
| (Competencia y capacidades exactas de la Sesión N.° {num_doc}) | (Desempeño completo del grado, resaltando en **negrita** la parte precisada del desempeño) | (Exactamente 3 criterios observables y medibles integrados sin etiquetas) | (Evidencia de aprendizaje) | Lista de cotejo |

- **Propósito de la sesión:** [Redactado debajo de la tabla en lenguaje sencillo, cercano y motivador dirigido a los estudiantes, coherente con la Sesión N.° {num_doc}].

### III. ENFOQUES TRANSVERSALES

| Enfoque Transversal | Valor(es) | Actitudes o acciones observables |
|---|---|---|
(Basado en: {enfoque_str})

### IV. PREPARACIÓN DE LA SESIÓN

| ¿Qué necesitamos hacer antes de la sesión? | ¿Qué recursos o materiales se utilizarán? |
|---|---|
| (Acciones previas del docente, demarcación de cancha/patio y dosificación para {cantidad_estudiantes}) | ({mat_patio_str} / {mat_est_str}) |

### V. SECUENCIA DIDÁCTICA (MOMENTOS DE LA SESIÓN)

#### INICIO (Aprox. 20 min)
Redactado en **PRIMERA PERSONA DEL PLURAL Y TIEMPO PRESENTE**:
- **Saludo y bienvenida:** [Saludo cordial en el patio].

**CUADRO DE MOTIVACIÓN INICIAL (OBLIGATORIO MOSTRARLO EN TABLA):**

| Tipo de Motivación: {tipo_motivacion} | Recuadro para Ilustración / Afiche |
|---|---|
| **Estrategia aplicada ({tipo_motivacion}):** [Si eligió "afiche / imagen educativa": describe qué muestra la lámina/afiche y cómo la presentamos. Si eligió "dinámica física inicial": detalla el nombre de la dinámica rompehielo, organización para {cantidad_estudiantes}, reglas y ejecución paso a paso. Si eligió "historia": redacta el relato breve completo que narramos a los niños]{nota_motivacion} | **[ESPACIO PARA ILUSTRACIÓN TIPO AFICHE]:** [Descripción visual detallada para la imagen/afiche motivador con docente varón de Ed. Física y niños/as con uniforme escolar peruano acorde a esta motivación] |

- **Saberes previos:** [Formulamos preguntas directas a partir de lo que los estudiantes observan o vivencian en el cuadro de motivación].
- **Conflicto cognitivo:** [Pregunta desafiante o reto motriz inicial].
- **Propósito de la sesión y criterios:** [Comunicamos qué aprenderemos y cómo los evaluaremos].
- **Acuerdos de convivencia:** [2 a 3 acuerdos de respeto y seguridad].
- **Activación Fisiológica:** [Calentamiento lúdico y movilidad articular adaptada exactamente a la cantidad real de {cantidad_estudiantes} y al espacio del patio].

#### DESARROLLO (Aprox. 55 min)
Debe contener **OBLIGATORIAMENTE 4 ACTIVIDADES PROGRESIVAS** (de lo simple a lo complejo), lúdicas e inclusivas, estrictamente dosificadas para la cantidad exacta de **{cantidad_estudiantes}** y los materiales reales (**{mat_patio_str}**).
🚨 **REGLA VISUAL OBLIGATORIA:** Cada una de las 4 actividades DEBE presentarse en una **tabla de 2 columnas** para que el recuadro de ilustración quede **A UN LADO DE LA ACTIVIDAD, NO DEBAJO**:

| Actividad Progresiva N.° 1 (Exploración / Básica) | Recuadro para Ilustración |
|---|---|
| **Nombre de la Actividad 1:** "..." <br> **Organización y dosificación ({cantidad_estudiantes} y materiales):** ... <br> **Descripción paso a paso y reglas:** ... <br> **Variante inclusiva:** ... | **[ESPACIO PARA ILUSTRACIÓN TIPO AFICHE/CARICATURA]:** [Descripción visual detallada: docente varón de Educación Física guiando a niños y niñas con uniforme escolar peruano realizando exactamente esta actividad con los materiales indicados] |

| Actividad Progresiva N.° 2 (Coordinación / Parejas o Grupos) | Recuadro para Ilustración |
|---|---|
| **Nombre de la Actividad 2:** "..." <br> **Organización y dosificación ({cantidad_estudiantes} y materiales):** ... <br> **Descripción paso a paso y reglas:** ... <br> **Variante inclusiva:** ... | **[ESPACIO PARA ILUSTRACIÓN TIPO AFICHE/CARICATURA]:** [Descripción visual detallada: docente varón de Educación Física guiando a niños y niñas con uniforme escolar peruano realizando esta actividad] |

| Actividad Progresiva N.° 3 (Complejización / Estrategia) | Recuadro para Ilustración |
|---|---|
| **Nombre de la Actividad 3:** "..." <br> **Organización y dosificación ({cantidad_estudiantes} y materiales):** ... <br> **Descripción paso a paso y reglas:** ... <br> **Variante inclusiva:** ... | **[ESPACIO PARA ILUSTRACIÓN TIPO AFICHE/CARICATURA]:** [Descripción visual detallada: docente varón de Educación Física guiando a niños y niñas con uniforme escolar peruano realizando esta actividad] |

| Actividad Progresiva N.° 4 (Juego de Aplicación / Transferencia) | Recuadro para Ilustración |
|---|---|
| **Nombre de la Actividad 4:** "..." <br> **Organización y dosificación ({cantidad_estudiantes} y materiales):** ... <br> **Descripción paso a paso, reglas y puntuación:** ... <br> **Variante inclusiva:** ... | **[ESPACIO PARA ILUSTRACIÓN TIPO AFICHE/CARICATURA]:** [Descripción visual detallada: docente varón de Educación Física guiando a niños y niñas con uniforme escolar peruano realizando este juego final] |

#### CIERRE (Aprox. 15 min)
- **Vuelta a la calma:** [Ejercicios de respiración y estiramientos suaves].
- **Metacognición:** [3 a 4 preguntas reflexivas explícitas sobre lo aprendido y sentido].
- **Higiene e hidratación:** [Rutina guiada de hidratación consciente, lavado de manos con jabón, secado con toalla y cambio de polo].

### VI. INSTRUMENTO DE EVALUACIÓN: LISTA DE COTEJO
- **Grado y Sección:** {grado_seccion} | **Fecha:** {fecha_sugerida} | **Competencia:** (Competencia exacta de la Sesión N.° {num_doc})
- **Leyenda de Criterios:** Criterio 1: [...] | Criterio 2: [...] | Criterio 3: [...]

{instruccion_lista}

---

| V.° B.° DIRECTORA | DOCENTE DEL ÁREA |
|---|---|
| ______________________________<br>**{director}**<br>Directora de la I.E. | ______________________________<br>**{docente}**<br>Profesor(a) de Educación Física |
"""
