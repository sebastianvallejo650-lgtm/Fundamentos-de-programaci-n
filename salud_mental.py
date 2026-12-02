import html
import io
import math
import re
import textwrap
import unicodedata
from datetime import datetime
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

# Librerías para las descargas (Word y Excel). Si faltan, el dashboard
# sigue funcionando y solo avisa cómo instalarlas.
try:
    import xlsxwriter
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    from matplotlib.figure import Figure

    EXPORT_DISPONIBLE = True
    EXPORT_ERROR = ""
except ImportError as error_importacion:
    EXPORT_DISPONIBLE = False
    EXPORT_ERROR = str(error_importacion)

# -----------------------------------------
# 1. CONFIGURACIÓN Y TEMA OSCURO
# -----------------------------------------

st.set_page_config(
    page_title="Salud Mental en Adolescentes",
    page_icon="📊",
    layout="wide"
)

# Paleta de la pantalla: el color se usa para dar significado
FONDO = "#000000"
SUPERFICIE = "#0D1016"
BORDE = "#232A36"
TEXTO = "#E8ECF2"
APAGADO = "#8F99AB"
ACENTO = "#5AA9FF"       # información neutra
RIESGO_BAJO = "#34D3A0"  # verde: riesgo bajo
RIESGO_MEDIO = "#F6B94D" # ámbar: riesgo medio
RIESGO_ALTO = "#FF5C6C"  # rojo: riesgo alto

COLORES_RIESGO_OSCURO = {
    "Riesgo bajo": RIESGO_BAJO,
    "Riesgo medio": RIESGO_MEDIO,
    "Riesgo alto": RIESGO_ALTO,
}

# Paleta de los archivos descargables (fondo blanco)
COLORES_RIESGO_CLARO = {
    "Riesgo bajo": "#1FAF84",
    "Riesgo medio": "#E8A200",
    "Riesgo alto": "#E5384A",
}
AZUL_CLARO = "#2F7FD8"

CARPETA = Path(__file__).parent

CONFIG_TEMA = """[theme]
base = "dark"
primaryColor = "#5AA9FF"
backgroundColor = "#000000"
secondaryBackgroundColor = "#0D1016"
textColor = "#E8ECF2"
font = "sans serif"
"""


def asegurar_tema_oscuro():
    """Crea .streamlit/config.toml junto al script si no existe."""
    ruta_cfg = CARPETA / ".streamlit" / "config.toml"
    if ruta_cfg.exists():
        return False
    try:
        ruta_cfg.parent.mkdir(exist_ok=True)
        ruta_cfg.write_text(CONFIG_TEMA, encoding="utf-8")
        return True
    except OSError:
        return False


if asegurar_tema_oscuro():
    st.info(
        "Se creó la configuración del tema oscuro. Detén la app con Ctrl + C "
        "y vuelve a ejecutarla para aplicarla por completo."
    )

st.markdown(
    """
<style>
    @import url('https://fonts.googleapis.com/css2?family=Manrope:wght@400;500;600;700;800&display=swap');

    html, body, .stApp, button, input, textarea, select {
        font-family: 'Manrope', 'Segoe UI', Arial, sans-serif !important;
    }

    .stApp {
        background-color: #000000;
        color: #E8ECF2;
    }

    #MainMenu, footer { visibility: hidden; }
    header[data-testid="stHeader"] { background: transparent; }

    .block-container {
        padding-top: 2.2rem;
        max-width: 1400px;
    }

    .stApp h1, .stApp h2, .stApp h3, .stApp h4 {
        color: #E8ECF2;
        letter-spacing: -0.01em;
    }

    .stApp h2 {
        font-size: 22px;
        font-weight: 700;
        margin-top: 1.6rem;
        padding-bottom: 8px;
        border-bottom: 1px solid #232A36;
    }

    [data-testid="stCaptionContainer"] { color: #8F99AB; }

    /* ---------- Encabezado ---------- */
    .stApp .main-title {
        font-size: 36px;
        font-weight: 800;
        color: #FFFFFF;
        letter-spacing: -0.02em;
        margin: 0 0 6px 0;
    }

    .stApp .subtitle {
        color: #8F99AB;
        font-size: 15.5px;
        line-height: 1.5;
        max-width: 760px;
        margin: 0 0 24px 0;
    }

    /* ---------- Banner del Word (al inicio) ---------- */
    .stApp .word-banner {
        background: linear-gradient(90deg, #12263D 0%, #0D1016 100%);
        border: 1px solid #2C4A6E;
        border-left: 5px solid #5AA9FF;
        border-radius: 10px;
        padding: 18px 22px;
        margin: 0 0 12px 0;
    }

    .stApp .word-banner .word-titulo {
        color: #FFFFFF;
        font-size: 19px;
        font-weight: 800;
        margin: 0 0 4px 0;
    }

    .stApp .word-banner p {
        color: #AEB6C5;
        font-size: 14px;
        line-height: 1.5;
        margin: 0;
    }

    /* ---------- Hallazgos principales ---------- */
    .stApp .tarjetas {
        display: grid;
        grid-template-columns: repeat(4, 1fr);
        gap: 16px;
        margin: 8px 0 28px 0;
    }

    .stApp .tarjeta {
        background: #0D1016;
        border: 1px solid #232A36;
        border-left-width: 4px;
        border-radius: 10px;
        padding: 18px 18px 20px 18px;
    }

    .stApp .tarjeta h3 {
        color: #FFFFFF;
        font-size: 16px;
        font-weight: 700;
        margin: 0 0 8px 0;
    }

    .stApp .tarjeta p {
        color: #AEB6C5;
        font-size: 13.5px;
        line-height: 1.55;
        margin: 0;
    }

    .stApp .c1 { border-left-color: #5AA9FF; }
    .stApp .c2 { border-left-color: #FF5C6C; }
    .stApp .c3 { border-left-color: #F6B94D; }
    .stApp .c4 { border-left-color: #34D3A0; }

    @media (max-width: 1000px) {
        .stApp .tarjetas { grid-template-columns: repeat(2, 1fr); }
    }

    /* ---------- Indicadores ---------- */
    .stApp .metric-card {
        background: #0D1016;
        border: 1px solid #232A36;
        border-top: 3px solid #5AA9FF;
        border-radius: 10px;
        padding: 20px 22px;
    }

    .stApp .metric-label {
        color: #8F99AB;
        font-size: 14px;
        font-weight: 600;
    }

    .stApp .metric-value {
        color: #FFFFFF;
        font-size: 34px;
        font-weight: 800;
        letter-spacing: -0.02em;
        margin-top: 6px;
    }

    .stApp .metric-note {
        color: #8F99AB;
        font-size: 13px;
        margin-top: 2px;
    }

    div[data-testid="stMetric"] {
        background: #0D1016;
        border: 1px solid #232A36;
        border-radius: 10px;
        padding: 14px 18px;
    }

    div[data-testid="stMetricLabel"] p { color: #8F99AB; font-weight: 600; }
    div[data-testid="stMetricValue"] { color: #FFFFFF; font-weight: 800; }

    /* ---------- Bloque de teoría ---------- */
    .stApp .theory-card {
        background: #0D1016;
        border: 1px solid #232A36;
        border-left: 4px solid #5AA9FF;
        border-radius: 10px;
        padding: 20px 24px;
        margin: 12px 0 22px 0;
    }

    .stApp .theory-header {
        display: flex;
        align-items: center;
        justify-content: space-between;
        flex-wrap: wrap;
        gap: 10px;
        margin-bottom: 12px;
    }

    .stApp .theory-tag {
        background: #12263D;
        color: #8CC4FF;
        font-weight: 700;
        font-size: 12.5px;
        padding: 4px 12px;
        border-radius: 999px;
    }

    .stApp .theory-stat {
        background: #141922;
        color: #FFFFFF;
        font-weight: 700;
        font-size: 12.5px;
        padding: 4px 12px;
        border-radius: 999px;
        border: 1px solid #2C3544;
    }

    .stApp .theory-body {
        color: #C3CAD6;
        font-size: 14.5px;
        line-height: 1.7;
        margin: 0;
        max-width: 980px;
    }

    .stApp .theory-list {
        color: #C3CAD6;
        font-size: 14.5px;
        line-height: 1.7;
        margin: 0;
        padding-left: 20px;
    }

    .stApp .theory-list li { margin-bottom: 6px; }

    /* ---------- Selector superior (radio como botones) ---------- */
    div[data-testid="stRadio"] > div[role="radiogroup"] {
        display: flex;
        flex-wrap: wrap;
        gap: 10px;
    }

    div[data-testid="stRadio"] > div[role="radiogroup"] > label {
        background-color: #0D1016;
        border: 1px solid #232A36;
        border-radius: 10px;
        padding: 10px 20px;
        cursor: pointer;
        margin: 0;
    }

    div[data-testid="stRadio"] > div[role="radiogroup"] > label > div:first-child {
        display: none;
    }

    div[data-testid="stRadio"] > div[role="radiogroup"] > label p {
        color: #AEB6C5;
        font-weight: 600;
        font-size: 14.5px;
    }

    div[data-testid="stRadio"] > div[role="radiogroup"] > label:hover {
        border-color: #5AA9FF;
    }

    div[data-testid="stRadio"] > div[role="radiogroup"] > label:has(input:checked) {
        background-color: #12263D;
        border-color: #5AA9FF;
    }

    div[data-testid="stRadio"] > div[role="radiogroup"] > label:has(input:checked) p {
        color: #FFFFFF;
    }

    /* ---------- Subpestañas ---------- */
    button[data-baseweb="tab"] {
        background-color: transparent;
        color: #8F99AB;
        font-weight: 600;
        padding: 10px 16px;
    }

    button[data-baseweb="tab"]:hover { color: #FFFFFF; }

    button[data-baseweb="tab"][aria-selected="true"] { color: #FFFFFF; }

    div[data-baseweb="tab-highlight"] {
        background-color: #5AA9FF;
        height: 3px;
    }

    div[data-baseweb="tab-border"] { background-color: #232A36; }

    /* ---------- Gráficas ---------- */
    div[data-testid="stPlotlyChart"] {
        background: #0D1016;
        border: 1px solid #232A36;
        border-radius: 10px;
        padding: 8px;
    }

    /* ---------- Barra lateral ---------- */
    section[data-testid="stSidebar"] {
        background-color: #07090D;
        border-right: 1px solid #232A36;
    }

    div[data-baseweb="select"] > div {
        background-color: #0D1016;
        border-color: #232A36;
    }

    /* ---------- Botones ---------- */
    div.stButton > button {
        background-color: #0D1016;
        color: #E8ECF2;
        border: 1px solid #2C3544;
        border-radius: 8px;
        font-weight: 600;
    }

    div.stButton > button:hover {
        border-color: #5AA9FF;
        color: #FFFFFF;
    }

    .stDownloadButton button {
        background-color: #5AA9FF;
        color: #000000;
        border-radius: 8px;
        border: none;
        font-weight: 700;
    }

    .stDownloadButton button:hover {
        background-color: #8CC4FF;
        color: #000000;
    }

    /* ---------- Expander ---------- */
    div[data-testid="stExpander"] {
        background: #0D1016;
        border: 1px solid #232A36;
        border-radius: 10px;
    }
</style>
""",
    unsafe_allow_html=True,
)


# -----------------------------------------
# 2. CONSTANTES COMPARTIDAS
# -----------------------------------------

# Rangos usados para agrupar las variables numéricas
RANGOS = {
    "Horas diarias en redes sociales": {
        "bins": [0, 2, 4, 6, 8, 24],
        "labels": ["0–2 h", "2–4 h", "4–6 h", "6–8 h", "8+ h"],
    },
    "Horas de sueño": {
        "bins": [0, 5, 6, 7, 8, 24],
        "labels": ["< 5 h", "5–6 h", "6–7 h", "7–8 h", "8+ h"],
    },
    "Pantalla antes de dormir": {
        "bins": [0, 1, 2, 3, 24],
        "labels": ["0–1 h", "1–2 h", "2–3 h", "3+ h"],
    },
    "Rendimiento académico": {
        "bins": [0, 2.5, 3.0, 3.5, 4.0],
        "labels": ["Bajo (< 2.5)", "Medio (2.5–3.0)", "Bueno (3.0–3.5)", "Alto (3.5–4.0)"],
    },
    "Actividad física": {
        "bins": [-0.1, 0.5, 1.0, 1.5, 2.5],
        "labels": ["0–0.5 h/d", "0.5–1.0 h/d", "1.0–1.5 h/d", "1.5–2.0 h/d"],
    },
}

ORDEN_RIESGO = ["low", "medium", "high"]
ETIQUETAS_RIESGO = {"low": "Riesgo bajo", "medium": "Riesgo medio", "high": "Riesgo alto"}

# Variables que se comparan contra el riesgo de depresión y su unidad
UNIDADES = {
    "Horas diarias en redes sociales": "h/día",
    "Horas de sueño": "h",
    "Rendimiento académico": "pts",
    "Actividad física": "h/d",
    "Nivel de estrés": "/10",
    "Nivel de ansiedad": "/10",
}

NOMBRES_CORTOS = {
    "Horas diarias en redes sociales": "Horas en redes",
    "Horas de sueño": "Horas de sueño",
    "Rendimiento académico": "Rendimiento académico",
    "Actividad física": "Actividad física",
    "Nivel de estrés": "Estrés",
    "Nivel de ansiedad": "Ansiedad",
}

# Variables numéricas que se cruzan entre sí en el análisis integrado
NOMBRES_CORRELACION = {
    "Horas diarias en redes sociales": "Horas en redes",
    "Horas de sueño": "Horas de sueño",
    "Pantalla antes de dormir": "Pantalla antes de dormir",
    "Rendimiento académico": "Rendimiento",
    "Actividad física": "Actividad física",
    "Nivel de estrés": "Estrés",
    "Nivel de ansiedad": "Ansiedad",
}

# Nombres de las secciones del menú superior
OPCION_INICIAL = "Inicio"
OPCION_RESUMEN = "Resumen rápido del tema"
PESTANA_1 = "Contexto, perfil y entorno digital"
PESTANA_2 = "Sueño, rendimiento y hábitos de vida"
PESTANA_3 = "Condiciones emocionales y riesgo de depresión"

# Hoja de Excel de cada tema
HOJAS_TEMAS = {
    PESTANA_1: "1 Contexto digital",
    PESTANA_2: "2 Sueño y hábitos",
    PESTANA_3: "3 Estado emocional",
}

TEMA_INTRO = {
    PESTANA_1: "Cuánto tiempo pasan los jóvenes en redes y cómo se relaciona con el riesgo de depresión.",
    PESTANA_2: "Cómo cambian el sueño, el rendimiento académico y la actividad física a medida que el riesgo aumenta.",
    PESTANA_3: "Cómo aumentan el estrés y la ansiedad en cada grupo de riesgo de depresión.",
}

TEMA_NARRATIVA = {
    PESTANA_1: (
        "Este tema es el punto de partida del análisis. Primero se compara el tiempo que pasan los jóvenes "
        "en redes sociales entre los tres grupos de riesgo de depresión y después se revisa cómo es la "
        "muestra: su edad, su género, cuántas horas dedican a las redes y qué plataforma usan. Esta "
        "revisión permite comprobar que la muestra esté equilibrada y que las diferencias entre grupos de "
        "riesgo no se expliquen solo por quién es el joven o por la aplicación que utiliza."
    ),
    PESTANA_2: (
        "Este tema reúne los hábitos de vida que sostienen el bienestar diario: dormir lo suficiente, "
        "rendir en la escuela y mantenerse activo. Se comparan primero los promedios de cada hábito en los "
        "tres grupos de riesgo y luego se revisa cómo se distribuyen los jóvenes en cada variable y qué "
        "proporción de ellos tiene riesgo alto dentro de cada categoría."
    ),
    PESTANA_3: (
        "Este tema se centra en lo que sienten los jóvenes: el estrés, la ansiedad y el vínculo social, "
        "además del propio riesgo de depresión, que es el resultado con el que se comparan todas las "
        "demás variables. Se observa cuánto aumentan el estrés y la ansiedad al pasar de un grupo de "
        "riesgo al siguiente y cómo se reparten los jóvenes en cada nivel."
    ),
}

# Gráficas de cada tema, en el orden en que aparecen en el Excel y en el Word
ESTRUCTURA_TEMAS = [
    (PESTANA_1, [
        ("comparacion", "Horas diarias en redes sociales"),
        ("frecuencia", "Edad"),
        ("frecuencia", "Género"),
        ("frecuencia", "Horas diarias en redes sociales"),
        ("frecuencia", "Plataforma de uso"),
    ]),
    (PESTANA_2, [
        ("comparacion", "Horas de sueño"),
        ("comparacion", "Rendimiento académico"),
        ("comparacion", "Actividad física"),
        ("frecuencia", "Horas de sueño"),
        ("frecuencia", "Pantalla antes de dormir"),
        ("frecuencia", "Rendimiento académico"),
        ("frecuencia", "Actividad física"),
    ]),
    (PESTANA_3, [
        ("comparacion", "Nivel de estrés"),
        ("comparacion", "Nivel de ansiedad"),
        ("frecuencia", "Nivel de interacción social"),
        ("frecuencia", "Nivel de estrés"),
        ("frecuencia", "Nivel de ansiedad"),
        ("frecuencia", "Riesgo de depresión"),
    ]),
]

AGRUPACION = {
    "Edad": "Cada edad se muestra por separado (13 a 19 años).",
    "Horas diarias en redes sociales": "Se agrupó en rangos: 0–2 h, 2–4 h, 4–6 h, 6–8 h y 8+ h.",
    "Horas de sueño": "Se agrupó en rangos: < 5 h, 5–6 h, 6–7 h, 7–8 h y 8+ h.",
    "Pantalla antes de dormir": "Se agrupó en rangos: 0–1 h, 1–2 h, 2–3 h y 3+ h.",
    "Rendimiento académico": "Se agrupó en rangos: Bajo (< 2.5), Medio (2.5–3.0), Bueno (3.0–3.5) y Alto (3.5–4.0).",
    "Actividad física": "Se agrupó en rangos de horas por día: 0–0.5, 0.5–1.0, 1.0–1.5 y 1.5–2.0.",
    "Nivel de estrés": "Cada nivel de la escala de 1 a 10 se muestra por separado.",
    "Nivel de ansiedad": "Cada nivel de la escala de 1 a 10 se muestra por separado.",
}

POR_QUE = {
    "Edad": "Ubica la etapa del desarrollo de cada joven y permite comprobar que la muestra cubra todas las edades de 13 a 19 años.",
    "Género": "Permite conocer la composición de la muestra y si los resultados se mantienen entre grupos.",
    "Horas diarias en redes sociales": "El tiempo en redes compite con el descanso y el estudio, y se asocia con más estrés y ansiedad.",
    "Plataforma de uso": "Permite revisar si una aplicación en particular se relaciona más con el malestar que otra.",
    "Horas de sueño": "Dormir poco reduce la regulación emocional y la atención.",
    "Pantalla antes de dormir": "Las pantallas antes de acostarse retrasan el descanso y suelen acortar las horas efectivas de sueño.",
    "Rendimiento académico": "El bajo rendimiento se asocia con presión escolar, frustración y menor confianza en uno mismo.",
    "Actividad física": "Moverse ayuda a descargar tensión y favorece el bienestar general.",
    "Nivel de interacción social": "Los vínculos sociales pueden proteger, pero por sí solos no compensan otros factores.",
    "Nivel de estrés": "Es una señal de sobrecarga y puede llevar a ansiedad si se mantiene en el tiempo.",
    "Nivel de ansiedad": "Refleja la preocupación y la activación ante amenazas percibidas.",
    "Riesgo de depresión": "Resume la vulnerabilidad emocional cuando se acumulan varios factores desfavorables.",
}

PARA_QUE = {
    "Edad": "Verificar que la muestra esté equilibrada por edad y descartar que la edad sola explique el malestar.",
    "Género": "Comprobar que los patrones observados no representan a un solo grupo.",
    "Horas diarias en redes sociales": "Identificar desde qué cantidad de horas diarias aumenta el riesgo.",
    "Plataforma de uso": "Comprobar si importa más la plataforma o la cantidad de horas de uso.",
    "Horas de sueño": "Detectar si la falta de sueño acompaña a los niveles altos de riesgo.",
    "Pantalla antes de dormir": "Evaluar la rutina nocturna de los jóvenes.",
    "Rendimiento académico": "Ver si el desempeño escolar baja cuando el riesgo sube.",
    "Actividad física": "Medir si menos ejercicio acompaña a un mayor riesgo.",
    "Nivel de interacción social": "Revisar si la vida social cambia entre los grupos de riesgo.",
    "Nivel de estrés": "Medir cuánta tensión reportan los jóvenes y cómo crece con el riesgo.",
    "Nivel de ansiedad": "Ver cómo se relaciona con el estrés y con el riesgo de depresión.",
    "Riesgo de depresión": "Es el resultado con el que se comparan todas las demás variables.",
}

TIPOS_VARIABLE = {
    "Edad": ("Numérica discreta", "13 a 19 años"),
    "Género": ("Categórica nominal", "Categorías del archivo"),
    "Horas diarias en redes sociales": ("Numérica continua", "Horas por día"),
    "Plataforma de uso": ("Categórica nominal", "Instagram, TikTok, Both, Other"),
    "Horas de sueño": ("Numérica continua", "Horas de sueño"),
    "Pantalla antes de dormir": ("Numérica continua", "Horas de pantalla antes de dormir"),
    "Rendimiento académico": ("Numérica continua", "Escala de 2.0 a 4.0"),
    "Actividad física": ("Numérica continua", "Horas por día"),
    "Nivel de interacción social": ("Categórica ordinal", "low, medium, high"),
    "Nivel de estrés": ("Numérica ordinal", "Escala de 1 a 10"),
    "Nivel de ansiedad": ("Numérica ordinal", "Escala de 1 a 10"),
    "Riesgo de depresión": ("Categórica ordinal", "low, medium, high"),
}

CONCLUSIONES = [
    "En el conjunto completo de datos, a mayor riesgo de depresión se observa más tiempo en redes sociales, menos horas de sueño, menor rendimiento académico y menos actividad física.",
    "El estrés y la ansiedad aumentan de forma marcada con el riesgo y, cuando se sostienen en el tiempo, se refuerzan entre sí.",
    "Variables como la edad, la plataforma específica o el nivel de interacción social tienen un impacto mínimo cuando se miran por separado.",
    "Estos datos muestran asociaciones, no causas: que dos variables cambien juntas no demuestra que una provoque la otra.",
]

RECOMENDACIONES = [
    "Sueño: proteger un horario regular de descanso. Los jóvenes con más riesgo duermen menos, así que ordenar la rutina nocturna es una de las medidas más sencillas de acompañar.",
    "Pantallas por la noche: acordar con los jóvenes un momento del día para dejar el celular, de modo que el uso de pantallas antes de acostarse no recorte las horas de sueño.",
    "Redes sociales: conversar sobre el tiempo de uso y sobre qué se siente al usarlas, más que prohibir. El volumen diario pesa más que la aplicación concreta.",
    "Actividad física: facilitar espacios para moverse todos los días, sin exigir rendimiento deportivo. Su efecto es moderado, pero ayuda a descargar tensión.",
    "Vida escolar: detectar a tiempo la caída del rendimiento académico, porque puede ser una señal de sobrecarga o de malestar emocional y no solo de falta de esfuerzo.",
    "Estrés y ansiedad: abrir espacios de conversación en la familia y en la escuela. Cuando el estrés o la ansiedad se mantienen altos durante semanas, conviene consultar con un profesional de salud mental.",
]

LIMITACIONES = [
    "Los datos muestran asociaciones y no causas. No se puede afirmar que más horas en redes provoquen mayor riesgo de depresión; también es posible que los jóvenes con más malestar usen más las redes.",
    "Los promedios resumen a cada grupo, pero ocultan la variación individual: dentro de un mismo grupo de riesgo hay jóvenes con hábitos muy distintos.",
    "No se conoce cómo se recogió cada medida. Si se trata de respuestas dadas por los propios jóvenes, pueden incluir errores de memoria o diferencias al interpretar las escalas.",
    "El riesgo de depresión es un indicador de la base de datos y no un diagnóstico clínico. Solo un profesional de salud mental puede evaluar a una persona.",
    "No se incluyen otros factores que influyen en el bienestar, como el entorno familiar, económico o escolar.",
    "Las cifras de las explicaciones teóricas corresponden al conjunto completo de datos; las gráficas y tablas se calculan con la selección activa de filtros.",
]


# -----------------------------------------
# 3. ENCABEZADO Y HALLAZGOS PRINCIPALES
# -----------------------------------------

st.markdown(
    '<p class="main-title">Salud mental en adolescentes</p>',
    unsafe_allow_html=True
)

st.markdown(
    '<p class="subtitle">Hábitos digitales, sueño y bienestar emocional en jóvenes de 13 a 19 años. '
    'Elige un tema para ver su explicación y sus gráficas.</p>',
    unsafe_allow_html=True
)

# Aquí, al inicio de la página, se muestra la descarga del Word.
# Se rellena más abajo, cuando ya están calculados los datos filtrados.
zona_word_superior = st.container()

st.markdown(
    """
    <div class="tarjetas">
        <div class="tarjeta c1">
            <h3>Salud mental y rutina</h3>
            <p>Evalúa el bienestar psicológico de jóvenes de 13 a 19 años frente a su rutina diaria y hábitos digitales.</p>
        </div>
        <div class="tarjeta c2">
            <h3>Condiciones clave</h3>
            <p>Estrés (prom. 5.60/10), ansiedad (prom. 5.16/10) y riesgo de depresión (bajo, medio y alto).</p>
        </div>
        <div class="tarjeta c3">
            <h3>Causas principales</h3>
            <p>Uso excesivo de redes, bajo rendimiento académico, poco sueño y baja actividad física.</p>
        </div>
        <div class="tarjeta c4">
            <h3>Comparación por riesgo</h3>
            <p>A mayor riesgo de depresión: más redes (2.97 a 6.60 h), menos sueño (6.85 a 5.23 h) y menor rendimiento.</p>
        </div>
    </div>
    """,
    unsafe_allow_html=True
)


# -----------------------------------------
# 4. CARGAR DATOS
# -----------------------------------------

RUTA = CARPETA / "Teen_Mental_Health_Dataset.csv"

# Si no existe con ese nombre, usa el único CSV de la carpeta
if not RUTA.exists():
    csvs = list(CARPETA.glob("*.csv"))
    if len(csvs) == 1:
        RUTA = csvs[0]
    else:
        st.error(
            f"No encontré 'Teen_Mental_Health_Dataset.csv' en {CARPETA}. "
            f"Archivos CSV encontrados: {[c.name for c in csvs]}"
        )
        st.stop()


@st.cache_data
def cargar_datos(ruta):
    datos = pd.read_csv(ruta, encoding="utf-8-sig")
    datos.columns = datos.columns.str.strip()
    return datos


df = cargar_datos(RUTA)


# -----------------------------------------
# 5. NORMALIZAR COLUMNAS
# -----------------------------------------

def normalizar(texto):
    texto = unicodedata.normalize("NFKD", str(texto))
    texto = "".join(
        c for c in texto
        if not unicodedata.combining(c)
    )
    return re.sub(r"[^A-Z0-9]", "", texto.upper())


# -----------------------------------------
# 6. TODAS LAS COLUMNAS DEL DATASET
# -----------------------------------------

columnas_requeridas = {
    "Edad": ["AGE"],
    "Género": ["GENDER"],
    "Horas diarias en redes sociales": ["DAILY_SOCIAL_MEDIA_HOURS"],
    "Plataforma de uso": ["PLATFORM_USAGE"],
    "Horas de sueño": ["SLEEP_HOURS"],
    "Pantalla antes de dormir": ["SCREEN_TIME_BEFORE_SLEEP"],
    "Rendimiento académico": ["ACADEMIC_PERFORMANCE"],
    "Actividad física": ["PHYSICAL_ACTIVITY"],
    "Nivel de interacción social": ["SOCIAL_INTERACTION_LEVEL"],
    "Nivel de estrés": ["STRESS_LEVEL"],
    "Nivel de ansiedad": ["ANXIETY_LEVEL"],
    "Riesgo de depresión": ["DEPRESSION_RISK"],
}

columnas_normalizadas = {
    normalizar(col): col for col in df.columns
}

columnas = {}

for nombre, alternativas in columnas_requeridas.items():
    encontrada = None
    for alternativa in alternativas:
        clave = normalizar(alternativa)
        if clave in columnas_normalizadas:
            encontrada = columnas_normalizadas[clave]
            break

    if encontrada is None:
        st.error(f"No se encontró la columna: {nombre}")
        st.write("Columnas disponibles:", df.columns.tolist())
        st.stop()

    columnas[nombre] = encontrada


# -----------------------------------------
# 7. PREPARAR CATEGORÍAS PARA FILTROS Y GRÁFICOS
# -----------------------------------------

def convertir_a_categoria(serie, clave_logica):
    if clave_logica == "Edad":
        return serie.fillna("(Sin valor)").astype(int).astype(str) + " años"
    elif clave_logica in RANGOS:
        rango = RANGOS[clave_logica]
        return pd.cut(
            serie,
            bins=rango["bins"],
            labels=rango["labels"],
            include_lowest=True
        ).astype(str)
    elif clave_logica in ["Nivel de estrés", "Nivel de ansiedad"]:
        return "Nivel " + serie.fillna("(Sin valor)").astype(int).astype(str)
    else:
        return serie.fillna("(Sin valor)").astype(str).str.strip()


df_cat = pd.DataFrame(index=df.index)
for nombre, col_real in columnas.items():
    df_cat[nombre] = convertir_a_categoria(df[col_real], nombre)

filtros = list(columnas.keys())


# -----------------------------------------
# 8. FILTROS LATERALES ENTRELAZADOS (TODAS LAS COLUMNAS)
# -----------------------------------------

st.sidebar.markdown("## Filtros")
st.sidebar.caption(
    "Cada filtro actualiza las opciones disponibles según las demás selecciones."
)

for nombre in filtros:
    clave = f"filtro_{nombre}"
    if clave not in st.session_state:
        st.session_state[clave] = []


def aplicar_filtros(datos_cat, excluir=None):
    mascara = pd.Series(True, index=datos_cat.index)
    for nombre in filtros:
        if nombre == excluir:
            continue
        seleccion = st.session_state[f"filtro_{nombre}"]
        if seleccion:
            mascara = mascara & datos_cat[nombre].isin(seleccion)
    return mascara


for nombre in filtros:
    clave = f"filtro_{nombre}"
    mascara_opciones = aplicar_filtros(df_cat, excluir=nombre)
    opciones = sorted(
        df_cat.loc[mascara_opciones, nombre].dropna().unique().tolist()
    )

    st.session_state[clave] = [
        valor for valor in st.session_state[clave] if valor in opciones
    ]

    st.sidebar.multiselect(
        nombre,
        options=opciones,
        key=clave,
        placeholder="Todos"
    )

if st.sidebar.button("Restablecer todos los filtros", use_container_width=True):
    for nombre in filtros:
        st.session_state[f"filtro_{nombre}"] = []
    st.rerun()


# -----------------------------------------
# 9. DATOS FILTRADOS
# -----------------------------------------

mascara_final = aplicar_filtros(df_cat)
df_filtrado = df.loc[mascara_final].copy()
df_cat_filtrado = df_cat.loc[mascara_final].copy()

partes_filtros = [
    f"{nombre}: {', '.join(st.session_state[f'filtro_{nombre}'])}"
    for nombre in filtros
    if st.session_state[f"filtro_{nombre}"]
]
descripcion_filtros = (
    " | ".join(partes_filtros) if partes_filtros else "Sin filtros (todos los registros)"
)


# -----------------------------------------
# 10. RESUMEN GENERAL
# -----------------------------------------

st.markdown("## Resumen general")

total_registros = len(df)
total_filtrados = len(df_filtrado)
riesgo_alto = int(
    (df_filtrado[columnas["Riesgo de depresión"]].astype(str).str.lower() == "high").sum()
)
pct_filtrados = total_filtrados / total_registros * 100 if total_registros else 0
pct_alto = riesgo_alto / total_filtrados * 100 if total_filtrados else 0

metricas = [
    ("Adolescentes en la selección", f"{total_filtrados:,}", f"{pct_filtrados:.1f}% del total", ACENTO),
    ("Total de registros", f"{total_registros:,}", "Base de datos completa", APAGADO),
    ("Riesgo alto de depresión", f"{riesgo_alto:,}", f"{pct_alto:.1f}% de la selección", RIESGO_ALTO),
]

for col, (titulo, valor, nota, color) in zip(st.columns(3), metricas):
    with col:
        st.markdown(
            f"""
            <div class="metric-card" style="border-top-color:{color}">
                <div class="metric-label">{titulo}</div>
                <div class="metric-value">{valor}</div>
                <div class="metric-note">{nota}</div>
            </div>
            """,
            unsafe_allow_html=True
        )

st.write("")


# -----------------------------------------
# 11. TEORÍA PRINCIPAL UNIFICADA POR CATEGORÍA
# -----------------------------------------

teoria_unificada_categorias = {
    "Edad": {
        "etiqueta": "Demografía · Impacto mínimo aislado",
        "dato": "13 a 19 años (prom. 15.98)",
        "texto": "Variable demográfica discreta (13 a 19 años). En este dataset es un factor de impacto mínimo frente a los niveles de estrés, ansiedad o depresión, pero ubica la etapa evolutiva del joven; aunque la adolescencia abarca cambios madurativos progresivos, la edad por sí sola no determina el malestar si no se acompaña de hábitos diarios críticos."
    },
    "Género": {
        "etiqueta": "Demografía · Composición muestral",
        "dato": "50.2% mujeres · 49.8% hombres",
        "texto": "Variable categórica nominal. Permite contextualizar la composición de la muestra y observar si la distribución de hábitos y bienestar emocional se mantiene equilibrada entre grupos; contar con proporciones equilibradas garantiza que los patrones observados representen a toda la muestra y no a un solo grupo."
    },
    "Horas diarias en redes sociales": {
        "etiqueta": "Detonante digital · Desplazamiento del tiempo",
        "dato": "Bajo: 2.97 h → Alto: 6.60 h/día",
        "texto": "Detonante digital clave: a mayor tiempo en redes aumentan estrés y ansiedad. En riesgo bajo de depresión promedia 2.97 h/día, sube a 5.42 h en riesgo medio y llega a 6.60 h en riesgo alto; bajo la lógica del desplazamiento del tiempo y la sobrecarga atencional, cada hora extra compite con el descanso y el estudio y suma estímulos constantes."
    },
    "Plataforma de uso": {
        "etiqueta": "Ecosistema digital · Impacto mínimo aislado",
        "dato": "4 categorías (~25% c/u)",
        "texto": "Variable categórica nominal (Instagram, TikTok, Both, Other). En estos registros la plataforma específica por sí sola muestra un impacto mínimo en comparación con la cantidad de horas y el hábito acumulado; más allá del nombre de la aplicación, el volumen diario y la continuidad del uso pesan más sobre el desgaste."
    },
    "Horas de sueño": {
        "etiqueta": "Hábito restaurador · Regulación emocional",
        "dato": "Bajo: 6.85 h → Alto: 5.23 h",
        "texto": "Relación inversa marcada con el malestar: quienes tienen riesgo bajo de depresión duermen en promedio 6.85 h, frente a 5.78 h en riesgo medio y 5.23 h en riesgo alto; el sueño restaura los circuitos de regulación afectiva y atención, por lo que dormir poco eleva la reactividad emocional y dificulta manejar la presión diaria."
    },
    "Pantalla antes de dormir": {
        "etiqueta": "Higiene nocturna · Rutina previa al descanso",
        "dato": "Promedio general: 1.71 h",
        "texto": "Mide el tiempo de pantalla previo al descanso; aunque en este dataset su efecto aislado es menor que el de las horas totales de sueño o redes, se vincula con la rutina nocturna y suele acompañar hábitos que retrasan el cierre del día y reducen las horas efectivas de sueño."
    },
    "Rendimiento académico": {
        "etiqueta": "Desempeño escolar · Relación inversa fuerte",
        "dato": "Bajo: 3.31 → Alto: 2.28",
        "texto": "Escala de 2.0 a 4.0 con fuerte relación inversa frente al deterioro emocional: promedia 3.31 en riesgo bajo de depresión, baja a 2.62 en riesgo medio y cae a 2.28 en riesgo alto; el bajo rendimiento académico se asocia con presión escolar, frustración y menor autoeficacia percibida, reforzando el malestar emocional."
    },
    "Actividad física": {
        "etiqueta": "Hábito protector · Relación inversa moderada",
        "dato": "Bajo: 1.09 h/d → Alto: 0.84 h/d",
        "texto": "Relación inversa moderada: el ejercicio diario pasa de 1.09 h/día en riesgo bajo de depresión a 0.94 h/día en riesgo medio y 0.84 h/día en riesgo alto; moverse favorece la descarga de tensión corporal y el bienestar general, aunque su efecto en este dataset es moderado frente a redes, sueño y rendimiento."
    },
    "Nivel de interacción social": {
        "etiqueta": "Vínculo social · Impacto mínimo aislado",
        "dato": "Low · Medium · High",
        "texto": "Variable categórica ordinal (low, medium, high). En este conjunto de datos su variación aislada tiene un impacto mínimo frente a factores como el sueño, el rendimiento académico o las horas de redes, ya que la interacción social por sí sola no compensa cuando se acumulan privación de sueño, sobrecarga digital y dificultades académicas."
    },
    "Nivel de estrés": {
        "etiqueta": "Condición psicológica · Tensión y sobrecarga",
        "dato": "Prom. 5.60 · Bajo: 3.17 → Alto: 9.11",
        "texto": "Tensión física o emocional ante exigencias y sobrecarga de estímulos (escala 1 a 10; promedio general 5.60). Sube de 3.17 en riesgo bajo de depresión a 7.16 en riesgo medio y 9.11 en riesgo alto; cuando se sostiene en el tiempo, actúa como puente hacia la ansiedad elevada y agrava el deterioro del bienestar."
    },
    "Nivel de ansiedad": {
        "etiqueta": "Condición psicológica · Activación y amenaza percibida",
        "dato": "Prom. 5.16 · Bajo: 2.87 → Alto: 8.49",
        "texto": "Respuesta emocional ante amenaza o peligro percibido (escala 1 a 10; promedio general 5.16). Pasa de 2.87 en riesgo bajo de depresión a 6.65 en riesgo medio y 8.49 en riesgo alto; la ansiedad sostenida incrementa la preocupación anticipatoria y el agotamiento mental, especialmente cuando coincide con altos niveles de estrés."
    },
    "Riesgo de depresión": {
        "etiqueta": "Indicador de desenlace · Efecto acumulativo",
        "dato": "Low (50.6%) · Medium (26.0%) · High (23.4%)",
        "texto": "Indicador categórico de riesgo (low, medium, high) que sintetiza la vulnerabilidad emocional cuando coinciden menos horas de sueño, menor rendimiento académico, mayor uso de redes y puntajes altos de estrés y ansiedad; bajo el efecto acumulativo, el riesgo alto se potencia al sumarse varios factores desfavorables y la retroalimentación clínica entre estrés y ansiedad."
    },
}


def render_bloque_teoria_principal(etiqueta, dato, texto_principal):
    st.markdown(
        f"""
        <div class="theory-card">
            <div class="theory-header">
                <span class="theory-tag">{etiqueta}</span>
                <span class="theory-stat">{dato}</span>
            </div>
            <p class="theory-body">{texto_principal}</p>
        </div>
        """,
        unsafe_allow_html=True
    )


def render_bloque_lista(etiqueta, dato, items):
    elementos = "".join(f"<li>{html.escape(item)}</li>" for item in items)
    st.markdown(
        f"""
        <div class="theory-card">
            <div class="theory-header">
                <span class="theory-tag">{html.escape(etiqueta)}</span>
                <span class="theory-stat">{html.escape(dato)}</span>
            </div>
            <ul class="theory-list">{elementos}</ul>
        </div>
        """,
        unsafe_allow_html=True
    )


# -----------------------------------------
# 12. CÁLCULOS COMPARTIDOS (PANTALLA, WORD Y EXCEL)
# -----------------------------------------

def orden_categorias(nombre, categorias):
    """Orden natural de las categorías; None si conviene ordenar por cantidad."""
    categorias = list(categorias)
    if nombre in RANGOS:
        base = RANGOS[nombre]["labels"]
        return [c for c in base if c in categorias] + [c for c in categorias if c not in base]
    if nombre in ("Edad", "Nivel de estrés", "Nivel de ansiedad"):
        def clave_numerica(c):
            coincidencia = re.search(r"\d+", str(c))
            return int(coincidencia.group()) if coincidencia else 10**6
        return sorted(categorias, key=clave_numerica)
    if nombre in ("Nivel de interacción social", "Riesgo de depresión"):
        return sorted(
            categorias,
            key=lambda c: ORDEN_RIESGO.index(str(c).lower()) if str(c).lower() in ORDEN_RIESGO else 99
        )
    return None


def calcular_frecuencias(serie_cat, nombre=None):
    """Cantidad y porcentaje por categoría. Con `nombre`, usa el orden natural."""
    conteo = serie_cat.value_counts()
    if nombre:
        orden = orden_categorias(nombre, conteo.index)
        if orden:
            conteo = conteo.reindex(orden)
    frecuencias = conteo.reset_index()
    frecuencias.columns = ["Categoría", "Cantidad"]
    total = frecuencias["Cantidad"].sum()
    if total:
        frecuencias["Porcentaje"] = (frecuencias["Cantidad"] / total * 100).round(1)
    else:
        frecuencias["Porcentaje"] = 0.0
    return frecuencias


def calcular_comparacion(datos, col_riesgo, col_metrica):
    """Promedio de una variable en cada grupo de riesgo (bajo, medio, alto)."""
    riesgo = datos[col_riesgo].astype(str).str.strip().str.lower()
    metrica = pd.to_numeric(datos[col_metrica], errors="coerce")
    grupos = metrica.groupby(riesgo).agg(["mean", "count"])

    filas = []
    for clave in ORDEN_RIESGO:
        if clave in grupos.index and grupos.loc[clave, "count"] > 0:
            filas.append({
                "Riesgo": ETIQUETAS_RIESGO[clave],
                "Valor": round(float(grupos.loc[clave, "mean"]), 2),
                "Registros": int(grupos.loc[clave, "count"]),
            })
    return pd.DataFrame(filas, columns=["Riesgo", "Valor", "Registros"])


def calcular_composicion(datos_cat, variable):
    """Porcentaje de adolescentes de cada grupo de riesgo dentro de cada categoría."""
    riesgo = datos_cat["Riesgo de depresión"].astype(str).str.strip().str.lower()
    tabla = pd.crosstab(datos_cat[variable], riesgo)
    for clave in ORDEN_RIESGO:
        if clave not in tabla.columns:
            tabla[clave] = 0
    tabla = tabla[ORDEN_RIESGO]
    orden = orden_categorias(variable, tabla.index)
    if orden:
        tabla = tabla.reindex([c for c in orden if c in tabla.index])
    else:
        tabla = tabla.loc[tabla.sum(axis=1).sort_values(ascending=False).index]
    totales = tabla.sum(axis=1)
    porcentajes = tabla.div(totales.where(totales > 0), axis=0) * 100
    porcentajes = porcentajes.fillna(0.0).astype(float)
    porcentajes["Total"] = totales.astype(int)
    return porcentajes


def calcular_correlaciones(datos, cols):
    numericas = pd.DataFrame({
        corto: pd.to_numeric(datos[cols[nombre]], errors="coerce")
        for nombre, corto in NOMBRES_CORRELACION.items()
    })
    if len(numericas.dropna(how="all")) < 3:
        return None
    return numericas.corr()


def pares_correlacion(corr, maximo=6):
    etiquetas = list(corr.columns)
    pares = []
    for i in range(len(etiquetas)):
        for j in range(i + 1, len(etiquetas)):
            r = corr.iloc[i, j]
            if pd.notna(r):
                pares.append((etiquetas[i], etiquetas[j], float(r)))
    pares.sort(key=lambda p: abs(p[2]), reverse=True)
    return pares[:maximo]


def describir_correlacion(r):
    a = abs(r)
    if a < 0.2:
        fuerza = "muy débil"
    elif a < 0.4:
        fuerza = "débil"
    elif a < 0.6:
        fuerza = "moderada"
    elif a < 0.8:
        fuerza = "fuerte"
    else:
        fuerza = "muy fuerte"
    sentido = "positiva (tienden a subir juntas)" if r > 0 else "negativa (cuando una sube, la otra tiende a bajar)"
    return f"{fuerza}, {sentido}"


def formato_valor(valor, unidad):
    if unidad.startswith("/"):
        return f"{valor:.2f}{unidad}"
    return f"{valor:.2f} {unidad}"


def lectura_comparacion(resumen, unidad):
    """Frase que describe cómo cambia el promedio entre riesgo bajo y alto."""
    if len(resumen) < 2:
        return "No hay datos de al menos dos grupos de riesgo con los filtros actuales."
    primero = resumen.iloc[0]
    ultimo = resumen.iloc[-1]
    v0 = float(primero["Valor"])
    v1 = float(ultimo["Valor"])
    texto = (
        f"Pasa de {formato_valor(v0, unidad)} en {primero['Riesgo'].lower()} "
        f"a {formato_valor(v1, unidad)} en {ultimo['Riesgo'].lower()}"
    )
    if v0 and v1 != v0:
        cambio = abs(v1 - v0) / abs(v0) * 100
        verbo = "sube" if v1 > v0 else "baja"
        return f"{texto} ({verbo} {cambio:.0f}%)."
    return f"{texto} (sin cambio)."


def lectura_frecuencia(frecuencias):
    if frecuencias.empty:
        return "No hay registros con los filtros actuales."
    principal = frecuencias.sort_values("Cantidad", ascending=False).iloc[0]
    return (
        f"La categoría más frecuente es «{principal['Categoría']}» con "
        f"{int(principal['Cantidad']):,} registros ({principal['Porcentaje']}%)."
    )


def texto_distribucion(frecuencias):
    """Párrafo más completo sobre cómo se reparten los adolescentes."""
    if frecuencias.empty:
        return "No hay registros con los filtros actuales."
    orden = frecuencias.sort_values("Cantidad", ascending=False).reset_index(drop=True)
    total = int(orden["Cantidad"].sum())
    primera = orden.iloc[0]
    texto = (
        f"En la selección actual hay {total:,} adolescentes repartidos en {len(orden)} categorías. "
        f"La más frecuente es «{primera['Categoría']}», con {int(primera['Cantidad']):,} "
        f"adolescentes ({primera['Porcentaje']}%)."
    )
    if len(orden) > 1:
        segunda = orden.iloc[1]
        texto += (
            f" Le sigue «{segunda['Categoría']}» con {int(segunda['Cantidad']):,} "
            f"({segunda['Porcentaje']}%)."
        )
    if len(orden) > 2:
        ultima = orden.iloc[-1]
        texto += (
            f" La menos frecuente es «{ultima['Categoría']}», con {int(ultima['Cantidad']):,} "
            f"({ultima['Porcentaje']}%)."
        )
    return texto


def lectura_composicion(comp):
    if len(comp) < 2:
        return "Hay una sola categoría con los filtros actuales, así que no se puede comparar."
    alto = comp["high"]
    mayor = alto.idxmax()
    menor = alto.idxmin()
    diferencia = float(alto[mayor] - alto[menor])
    return (
        f"El porcentaje de adolescentes con riesgo alto es más elevado en «{mayor}» "
        f"({alto[mayor]:.1f}%) y más bajo en «{menor}» ({alto[menor]:.1f}%), "
        f"una diferencia de {diferencia:.1f} puntos porcentuales."
    )


def calcular_hallazgos(datos, cols):
    """Un hallazgo por variable, calculado con los datos filtrados."""
    hallazgos = []
    for variable, unidad in UNIDADES.items():
        resumen = calcular_comparacion(datos, cols["Riesgo de depresión"], cols[variable])
        frase = lectura_comparacion(resumen, unidad)
        hallazgos.append(f"{variable}: {frase[0].lower()}{frase[1:]}")
    return hallazgos


def construir_catalogo(cols, nombre_csv):
    """Describe cada gráfica: qué muestra, de dónde salen los datos, por qué y para qué."""
    catalogo = []
    numero = 1
    col_riesgo = cols["Riesgo de depresión"]
    for tema, elementos in ESTRUCTURA_TEMAS:
        for tipo, variable in elementos:
            col = cols[variable]
            if tipo == "comparacion":
                titulo = f"{variable} según el riesgo de depresión"
                tipo_texto = "Barras: promedio por grupo de riesgo"
                que_muestra = (
                    f"Promedio de «{variable}» en cada grupo de riesgo de depresión "
                    f"(bajo, medio y alto)."
                )
                origen = (
                    f"Columna «{col}» del archivo «{nombre_csv}», promediada por grupo según la "
                    f"columna «{col_riesgo}» (low, medium, high). Solo cuenta los registros que "
                    f"pasan los filtros activos."
                )
                como_leer = (
                    "Cada barra es el promedio de un grupo. Si las barras suben de verde a rojo, "
                    "la variable aumenta con el riesgo; si bajan, disminuye."
                )
                unidad = UNIDADES[variable]
            else:
                titulo = f"Distribución: {variable}"
                tipo_texto = "Barras: cantidad de adolescentes por categoría"
                que_muestra = (
                    f"Cuántos adolescentes hay en cada categoría de «{variable}» y qué "
                    f"porcentaje del total representan."
                )
                origen = (
                    f"Columna «{col}» del archivo «{nombre_csv}». "
                    f"{AGRUPACION.get(variable, 'Se usan los valores tal como vienen en el archivo.')} "
                    f"Solo cuenta los registros que pasan los filtros activos."
                )
                como_leer = (
                    "Una barra más alta significa más adolescentes en esa categoría. "
                    "La tabla de la derecha muestra la cantidad exacta y el porcentaje."
                )
                unidad = ""
            catalogo.append({
                "numero": numero,
                "tema": tema,
                "hoja": HOJAS_TEMAS[tema],
                "tipo": tipo,
                "variable": variable,
                "titulo": titulo,
                "tipo_texto": tipo_texto,
                "que_muestra": que_muestra,
                "origen": origen,
                "por_que": POR_QUE[variable],
                "para_que": PARA_QUE[variable],
                "como_leer": como_leer,
                "unidad": unidad,
            })
            numero += 1
    return catalogo


def datos_de_grafica(entrada, datos, datos_cat, cols):
    if entrada["tipo"] == "comparacion":
        return calcular_comparacion(datos, cols["Riesgo de depresión"], cols[entrada["variable"]])
    return calcular_frecuencias(datos_cat[entrada["variable"]], entrada["variable"])


def lectura_de_grafica(entrada, tabla):
    if entrada["tipo"] == "comparacion":
        return lectura_comparacion(tabla, entrada["unidad"])
    return lectura_frecuencia(tabla)


# -----------------------------------------
# 13. FUNCIONES PARA CREAR GRÁFICOS EN PANTALLA
# -----------------------------------------

def estilo_oscuro(fig, altura, margen):
    """Aplica el estilo oscuro común a todas las gráficas."""
    fig.update_layout(
        height=altura,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Manrope, Segoe UI, Arial, sans-serif", color=TEXTO, size=12),
        margin=margen,
        hoverlabel=dict(bgcolor="#141922", bordercolor=BORDE, font=dict(color=TEXTO)),
        coloraxis_showscale=False,
        showlegend=False,
    )
    return fig


def mostrar_grafico(fig):
    st.plotly_chart(fig, use_container_width=True, theme=None)


def crear_grafico(serie_cat):
    frecuencias = calcular_frecuencias(serie_cat).sort_values("Cantidad", ascending=True)
    frecuencias["Etiqueta"] = (
        frecuencias["Cantidad"].astype(str)
        + "  ("
        + frecuencias["Porcentaje"].astype(str)
        + "%)"
    )

    fig = px.bar(
        frecuencias,
        x="Cantidad",
        y="Categoría",
        orientation="h",
        text="Etiqueta",
        color="Porcentaje",
        color_continuous_scale=[[0, "#2A4A73"], [1, ACENTO]],
        hover_data={"Cantidad": True, "Porcentaje": True, "Etiqueta": False}
    )

    fig.update_traces(
        textposition="outside",
        textfont=dict(size=12, color=TEXTO),
        marker_line_width=0,
        cliponaxis=False
    )

    estilo_oscuro(
        fig,
        altura=max(340, len(frecuencias) * 46),
        margen=dict(l=20, r=90, t=30, b=30)
    )
    fig.update_layout(
        xaxis=dict(
            title="Cantidad de registros",
            showgrid=True,
            gridcolor="#1B212C",
            zeroline=False,
            color=APAGADO
        ),
        yaxis=dict(title="", showgrid=False, automargin=True, color=TEXTO),
        bargap=0.35
    )

    return fig, frecuencias


def crear_grafico_comparacion(datos_num, col_riesgo, col_metrica, titulo_metrica, unidad):
    resumen = calcular_comparacion(datos_num, col_riesgo, col_metrica)

    fig = px.bar(
        resumen,
        x="Riesgo",
        y="Valor",
        text="Valor",
        color="Riesgo",
        color_discrete_map=COLORES_RIESGO_OSCURO,
        category_orders={"Riesgo": list(resumen["Riesgo"])},
    )

    fig.update_traces(
        textposition="outside",
        texttemplate=f"%{{y}} {unidad}",
        textfont=dict(size=13, color=TEXTO),
        marker_line_width=0,
        cliponaxis=False
    )

    estilo_oscuro(fig, altura=360, margen=dict(l=20, r=20, t=55, b=30))
    maximo = float(resumen["Valor"].max()) if not resumen.empty else 1
    fig.update_layout(
        title=dict(text=titulo_metrica, x=0.02, font=dict(size=15, color=TEXTO)),
        xaxis=dict(title="", showgrid=False, color=TEXTO),
        yaxis=dict(
            title=unidad,
            showgrid=True,
            gridcolor="#1B212C",
            zeroline=False,
            color=APAGADO,
            range=[0, maximo * 1.25 if maximo > 0 else 1]
        ),
        bargap=0.4
    )

    return fig


def render_subtema_categoria(nombre_col, datos_cat_sub, total_filtrados):
    info = teoria_unificada_categorias[nombre_col]
    st.markdown(f"### {nombre_col}")
    render_bloque_teoria_principal(
        info["etiqueta"],
        info["dato"],
        info["texto"]
    )

    fig, frecuencias = crear_grafico(datos_cat_sub[nombre_col])
    predominante = frecuencias.sort_values("Cantidad", ascending=False).iloc[0]

    m1, m2, m3 = st.columns(3)
    with m1:
        st.metric("Registros mostrados", f"{total_filtrados:,}")
    with m2:
        st.metric("Categorías activas", f"{len(frecuencias):,}")
    with m3:
        st.metric("Categoría predominante", str(predominante["Categoría"])[:28])

    mostrar_grafico(fig)


# -----------------------------------------
# 14. DESCARGA EN WORD (INFORME COMPLETO CON GRÁFICAS)
# -----------------------------------------

def _limpiar_ejes(ax, grid=None):
    for lado in ("top", "right"):
        ax.spines[lado].set_visible(False)
    for lado in ("left", "bottom"):
        ax.spines[lado].set_color("#9CA3AF")
    ax.tick_params(labelsize=9, colors="#374151")
    if grid:
        ax.grid(axis=grid, color="#E5E7EB", linewidth=0.8)
        ax.set_axisbelow(True)


def _figura_a_png(fig):
    memoria = io.BytesIO()
    fig.savefig(memoria, format="png", bbox_inches="tight", facecolor="white")
    memoria.seek(0)
    return memoria


def _png_comparacion(resumen, titulo, unidad, figsize=(5.4, 3.5), dpi=150):
    fig = Figure(figsize=figsize, dpi=dpi)
    ax = fig.subplots()
    colores = [COLORES_RIESGO_CLARO[r] for r in resumen["Riesgo"]]
    barras = ax.bar(list(resumen["Riesgo"]), list(resumen["Valor"]), color=colores, width=0.55)
    maximo = max(float(resumen["Valor"].max()), 0.0001)
    for barra, valor in zip(barras, resumen["Valor"]):
        ax.annotate(
            f"{valor:.2f} {unidad}",
            (barra.get_x() + barra.get_width() / 2, barra.get_height()),
            xytext=(0, 4), textcoords="offset points",
            ha="center", va="bottom", fontsize=9, fontweight="bold", color="#111827"
        )
    ax.set_ylim(0, maximo * 1.25)
    ax.set_ylabel(unidad, fontsize=9, color="#4B5563")
    ax.set_title(textwrap.fill(titulo, 60), fontsize=10.5, fontweight="bold", loc="left", color="#111827")
    _limpiar_ejes(ax, grid="y")
    return _figura_a_png(fig)


def _png_frecuencia(frecuencias, titulo, colores=None, figsize=None, dpi=150):
    if figsize is None:
        figsize = (5.4, max(2.6, 0.42 * len(frecuencias) + 1.2))
    fig = Figure(figsize=figsize, dpi=dpi)
    ax = fig.subplots()
    etiquetas = [str(c) for c in frecuencias["Categoría"]]
    valores = [int(v) for v in frecuencias["Cantidad"]]
    if colores:
        lista_colores = [colores.get(c, AZUL_CLARO) for c in etiquetas]
    else:
        lista_colores = AZUL_CLARO
    barras = ax.barh(etiquetas, valores, color=lista_colores, height=0.6)
    ax.invert_yaxis()
    for barra, valor, porcentaje in zip(barras, valores, frecuencias["Porcentaje"]):
        ax.annotate(
            f"{valor:,} ({porcentaje:.1f}%)",
            (barra.get_width(), barra.get_y() + barra.get_height() / 2),
            xytext=(4, 0), textcoords="offset points",
            va="center", fontsize=8.5, color="#111827"
        )
    ax.set_xlim(0, max(valores + [1]) * 1.3)
    ax.set_xlabel("Cantidad de registros", fontsize=9, color="#4B5563")
    ax.set_title(textwrap.fill(titulo, 60), fontsize=10.5, fontweight="bold", loc="left", color="#111827")
    _limpiar_ejes(ax, grid="x")
    return _figura_a_png(fig)


def _png_composicion(comp, titulo, figsize=None, dpi=150):
    if figsize is None:
        figsize = (6.0, max(2.8, 0.42 * len(comp) + 1.6))
    fig = Figure(figsize=figsize, dpi=dpi)
    ax = fig.subplots()
    etiquetas = [str(c) for c in comp.index]
    izquierda = [0.0] * len(comp)
    for clave in ORDEN_RIESGO:
        valores = [float(v) for v in comp[clave]]
        etiqueta = ETIQUETAS_RIESGO[clave]
        barras = ax.barh(
            etiquetas, valores, left=izquierda,
            color=COLORES_RIESGO_CLARO[etiqueta], height=0.62, label=etiqueta
        )
        color_texto = "#111827" if clave == "medium" else "white"
        for barra, valor, inicio in zip(barras, valores, izquierda):
            if valor >= 7:
                ax.text(
                    inicio + valor / 2, barra.get_y() + barra.get_height() / 2,
                    f"{valor:.0f}%", ha="center", va="center",
                    fontsize=8, fontweight="bold", color=color_texto
                )
        izquierda = [a + b for a, b in zip(izquierda, valores)]
    ax.invert_yaxis()
    ax.set_xlim(0, 100)
    ax.set_xlabel("% de adolescentes de cada categoría", fontsize=9, color="#4B5563")
    ax.set_title(textwrap.fill(titulo, 60), fontsize=10.5, fontweight="bold", loc="left", color="#111827")
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.2), ncol=3, frameon=False, fontsize=8.5)
    _limpiar_ejes(ax, grid="x")
    return _figura_a_png(fig)


def _png_correlaciones(corr, titulo, dpi=150):
    fig = Figure(figsize=(6.4, 5.4), dpi=dpi)
    ax = fig.subplots()
    imagen = ax.imshow(corr.values, cmap="RdBu_r", vmin=-1, vmax=1)
    etiquetas = list(corr.columns)
    ax.set_xticks(range(len(etiquetas)))
    ax.set_yticks(range(len(etiquetas)))
    ax.set_xticklabels(etiquetas, rotation=40, ha="right", fontsize=8.5)
    ax.set_yticklabels(etiquetas, fontsize=8.5)
    for i in range(len(etiquetas)):
        for j in range(len(etiquetas)):
            valor = corr.iloc[i, j]
            if pd.notna(valor):
                ax.text(
                    j, i, f"{valor:.2f}", ha="center", va="center", fontsize=8,
                    color="white" if abs(valor) > 0.55 else "#111827"
                )
    fig.colorbar(imagen, ax=ax, fraction=0.046, pad=0.04)
    ax.set_title(titulo, fontsize=10.5, fontweight="bold", loc="left", color="#111827")
    return _figura_a_png(fig)


def _sombrear_celda(celda, color_hex):
    propiedades = celda._tc.get_or_add_tcPr()
    sombreado = OxmlElement("w:shd")
    sombreado.set(qn("w:val"), "clear")
    sombreado.set(qn("w:color"), "auto")
    sombreado.set(qn("w:fill"), color_hex.lstrip("#"))
    propiedades.append(sombreado)


def _no_partir_fila(fila):
    propiedades = fila._tr.get_or_add_trPr()
    propiedades.append(OxmlElement("w:cantSplit"))


def _linea_inferior(parrafo, color="D1D5DB"):
    propiedades = parrafo._p.get_or_add_pPr()
    bordes = OxmlElement("w:pBdr")
    inferior = OxmlElement("w:bottom")
    inferior.set(qn("w:val"), "single")
    inferior.set(qn("w:sz"), "8")
    inferior.set(qn("w:space"), "6")
    inferior.set(qn("w:color"), color)
    bordes.append(inferior)
    propiedades.append(bordes)


def _numero_de_pagina(parrafo):
    run = parrafo.add_run()
    inicio = OxmlElement("w:fldChar")
    inicio.set(qn("w:fldCharType"), "begin")
    instruccion = OxmlElement("w:instrText")
    instruccion.set(qn("xml:space"), "preserve")
    instruccion.text = " PAGE "
    fin = OxmlElement("w:fldChar")
    fin.set(qn("w:fldCharType"), "end")
    run._r.append(inicio)
    run._r.append(instruccion)
    run._r.append(fin)
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor.from_string("6B7280")


def _fijar_fuente(estilo, nombre, tamano=None, color=None, negrita=None):
    estilo.font.name = nombre
    propiedades = estilo.element.get_or_add_rPr()
    fuentes = propiedades.find(qn("w:rFonts"))
    if fuentes is not None:
        for atributo in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            if fuentes.get(qn(atributo)) is not None:
                del fuentes.attrib[qn(atributo)]
        fuentes.set(qn("w:eastAsia"), nombre)
    if tamano:
        estilo.font.size = Pt(tamano)
    if color:
        estilo.font.color.rgb = RGBColor.from_string(color)
    if negrita is not None:
        estilo.font.bold = negrita


def _parrafo(doc, texto, tamano=11, color="1F2937", negrita=False, cursiva=False, despues=6, alinear=None):
    parrafo = doc.add_paragraph()
    run = parrafo.add_run(texto)
    run.font.size = Pt(tamano)
    run.font.bold = negrita
    run.font.italic = cursiva
    run.font.color.rgb = RGBColor.from_string(color)
    parrafo.paragraph_format.space_after = Pt(despues)
    if alinear is not None:
        parrafo.alignment = alinear
    return parrafo


def _titulo(doc, texto, nivel, nueva_pagina=False):
    encabezado = doc.add_heading(texto, level=nivel)
    if nueva_pagina:
        encabezado.paragraph_format.page_break_before = True
    return encabezado


def _viñetas(doc, items, despues=3):
    for item in items:
        parrafo = doc.add_paragraph(style="List Bullet")
        parrafo.add_run(item)
        parrafo.paragraph_format.space_after = Pt(despues)


def _imagen(doc, png, ancho_cm, pie=None):
    parrafo = doc.add_paragraph()
    parrafo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    parrafo.paragraph_format.space_after = Pt(2)
    parrafo.paragraph_format.keep_with_next = bool(pie)
    parrafo.add_run().add_picture(png, width=Cm(ancho_cm))
    if pie:
        _parrafo(doc, pie, tamano=9.5, color="6B7280", cursiva=True,
                 alinear=WD_ALIGN_PARAGRAPH.CENTER, despues=8)


def _tabla_simple(doc, encabezados, filas, anchos, tamano=9.5, negrita_primera=False, derecha=()):
    tabla = doc.add_table(rows=1, cols=len(encabezados))
    tabla.style = "Table Grid"
    tabla.alignment = WD_TABLE_ALIGNMENT.CENTER
    tabla.autofit = False
    for celda, texto, ancho in zip(tabla.rows[0].cells, encabezados, anchos):
        celda.width = Cm(ancho)
        _sombrear_celda(celda, "1F2937")
        run = celda.paragraphs[0].add_run(str(texto))
        run.font.bold = True
        run.font.size = Pt(tamano)
        run.font.color.rgb = RGBColor.from_string("FFFFFF")
    for numero, fila in enumerate(filas):
        nueva = tabla.add_row()
        _no_partir_fila(nueva)
        for indice, (celda, valor, ancho) in enumerate(zip(nueva.cells, fila, anchos)):
            celda.width = Cm(ancho)
            if numero % 2 == 1:
                _sombrear_celda(celda, "F3F4F6")
            parrafo = celda.paragraphs[0]
            run = parrafo.add_run(str(valor))
            run.font.size = Pt(tamano)
            if negrita_primera and indice == 0:
                run.font.bold = True
            if indice in derecha:
                parrafo.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _parrafo(doc, "", despues=4)
    return tabla


def _ficha(doc, pares, ancho_etiqueta=4.4, ancho_texto=12.8):
    """Tabla de dos columnas: etiqueta a la izquierda y explicación a la derecha."""
    tabla = doc.add_table(rows=0, cols=2)
    tabla.style = "Table Grid"
    tabla.alignment = WD_TABLE_ALIGNMENT.CENTER
    tabla.autofit = False
    for etiqueta, texto in pares:
        fila = tabla.add_row()
        _no_partir_fila(fila)
        fila.cells[0].width = Cm(ancho_etiqueta)
        fila.cells[1].width = Cm(ancho_texto)
        _sombrear_celda(fila.cells[0], "E5E7EB")
        r1 = fila.cells[0].paragraphs[0].add_run(etiqueta)
        r1.font.bold = True
        r1.font.size = Pt(9.5)
        r2 = fila.cells[1].paragraphs[0].add_run(texto)
        r2.font.size = Pt(9.5)
    _parrafo(doc, "", despues=4)
    return tabla


def _tabla_frecuencias(doc, frecuencias):
    filas = [
        (str(r["Categoría"]), f"{int(r['Cantidad']):,}", f"{r['Porcentaje']:.1f}%")
        for _, r in frecuencias.iterrows()
    ]
    _tabla_simple(doc, ["Categoría", "Cantidad", "% del total"], filas, [8.0, 4.0, 4.0], derecha=(1, 2))


def _tabla_composicion(doc, comp):
    filas = [
        (str(indice), f"{int(r['Total']):,}", f"{r['low']:.1f}%", f"{r['medium']:.1f}%", f"{r['high']:.1f}%")
        for indice, r in comp.iterrows()
    ]
    _tabla_simple(
        doc, ["Categoría", "Adolescentes", "Riesgo bajo", "Riesgo medio", "Riesgo alto"],
        filas, [5.2, 3.0, 3.0, 3.0, 3.0], derecha=(1, 2, 3, 4)
    )


def _tabla_perfil(doc, datos, cols):
    """Promedio de cada variable en los tres grupos de riesgo."""
    grupos = {}
    for variable, unidad in UNIDADES.items():
        resumen = calcular_comparacion(datos, cols["Riesgo de depresión"], cols[variable])
        grupos[variable] = {fila["Riesgo"]: fila["Valor"] for _, fila in resumen.iterrows()}
    filas = []
    for variable, unidad in UNIDADES.items():
        valores = grupos[variable]
        fila = [f"{variable} ({unidad})"]
        for etiqueta in ("Riesgo bajo", "Riesgo medio", "Riesgo alto"):
            fila.append(f"{valores[etiqueta]:.2f}" if etiqueta in valores else "—")
        filas.append(fila)
    _tabla_simple(
        doc, ["Variable (unidad)", "Riesgo bajo", "Riesgo medio", "Riesgo alto"],
        filas, [7.4, 3.2, 3.2, 3.2], negrita_primera=True, derecha=(1, 2, 3)
    )


def construir_word(datos, datos_cat, cols, filtros_txt, nombre_csv, total_base):
    """Crea el informe completo en Word (con gráficas) y devuelve los bytes del archivo."""
    catalogo = construir_catalogo(cols, nombre_csv)
    col_riesgo = cols["Riesgo de depresión"]
    ahora = datetime.now().strftime("%d/%m/%Y %H:%M")
    n = len(datos)
    altos = int((datos[col_riesgo].astype(str).str.lower() == "high").sum())
    pct_n = n / total_base * 100 if total_base else 0
    pct_altos = altos / n * 100 if n else 0

    doc = Document()
    seccion = doc.sections[0]
    seccion.page_width = Cm(21.59)
    seccion.page_height = Cm(27.94)
    for lado in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(seccion, lado, Cm(2.2))

    _fijar_fuente(doc.styles["Normal"], "Calibri", tamano=11)
    _fijar_fuente(doc.styles["Heading 1"], "Calibri", tamano=18, color="111827", negrita=True)
    _fijar_fuente(doc.styles["Heading 2"], "Calibri", tamano=14, color="1F3A5F", negrita=True)
    _fijar_fuente(doc.styles["Heading 3"], "Calibri", tamano=12, color="1F3A5F", negrita=True)
    _fijar_fuente(doc.styles["List Bullet"], "Calibri", tamano=11)

    # Pie de página
    pie = seccion.footer.paragraphs[0]
    pie.alignment = WD_ALIGN_PARAGRAPH.CENTER
    texto_pie = pie.add_run("Salud mental en adolescentes  |  Página ")
    texto_pie.font.size = Pt(9)
    texto_pie.font.color.rgb = RGBColor.from_string("6B7280")
    _numero_de_pagina(pie)

    frecuencias_riesgo = calcular_frecuencias(datos_cat["Riesgo de depresión"], "Riesgo de depresión")
    colores_riesgo = {
        categoria: COLORES_RIESGO_CLARO[ETIQUETAS_RIESGO[str(categoria).lower()]]
        for categoria in frecuencias_riesgo["Categoría"]
        if str(categoria).lower() in ETIQUETAS_RIESGO
    }

    # ---------------- Portada ----------------
    _parrafo(doc, "", despues=70)
    _parrafo(doc, "INFORME DE ANÁLISIS", tamano=12, color="2F7FD8", negrita=True, despues=6)
    _parrafo(doc, "Salud mental en adolescentes", tamano=34, color="111827", negrita=True, despues=6)
    _parrafo(
        doc,
        "Hábitos digitales, sueño, rendimiento y bienestar emocional en jóvenes de 13 a 19 años",
        tamano=15, color="4B5563", despues=26
    )
    tabla_kpi = doc.add_table(rows=1, cols=3)
    tabla_kpi.alignment = WD_TABLE_ALIGNMENT.CENTER
    indicadores = [
        ("Adolescentes en la selección", f"{n:,}", f"{pct_n:.1f}% del total", "111827"),
        ("Total de registros", f"{total_base:,}", "Base de datos completa", "111827"),
        ("Riesgo alto de depresión", f"{altos:,}", f"{pct_altos:.1f}% de la selección", "E5384A"),
    ]
    for celda, (etiqueta, valor, nota, color) in zip(tabla_kpi.rows[0].cells, indicadores):
        _sombrear_celda(celda, "F3F4F6")
        r1 = celda.paragraphs[0].add_run(etiqueta)
        r1.font.size = Pt(9.5)
        r1.font.color.rgb = RGBColor.from_string("6B7280")
        r2 = celda.add_paragraph().add_run(valor)
        r2.font.size = Pt(24)
        r2.font.bold = True
        r2.font.color.rgb = RGBColor.from_string(color)
        r3 = celda.add_paragraph().add_run(nota)
        r3.font.size = Pt(9.5)
        r3.font.color.rgb = RGBColor.from_string("6B7280")
    _parrafo(doc, "", despues=40)
    _parrafo(doc, f"Generado el {ahora}", tamano=10, color="6B7280", despues=2)
    _parrafo(doc, f"Fuente de datos: {nombre_csv}", tamano=10, color="6B7280", despues=2)
    _parrafo(doc, f"Filtros aplicados: {filtros_txt}", tamano=10, color="6B7280", despues=2)

    # ---------------- Contenido ----------------
    secciones_tema = [
        (f"{4 + i}. Tema {i + 1}: {tema}", [v for _, v in elementos])
        for i, (tema, elementos) in enumerate(ESTRUCTURA_TEMAS)
    ]
    _titulo(doc, "Contenido", 1, nueva_pagina=True)
    indice = [("1. Resumen ejecutivo", []), ("2. Contexto y objetivos del análisis", []),
              ("3. Datos y metodología", [])]
    indice += secciones_tema
    indice += [("7. Análisis integrado de las variables", []), ("8. Conclusiones", []),
               ("9. Recomendaciones y limitaciones", []), ("10. Glosario de variables", [])]
    for texto_indice, subitems in indice:
        _parrafo(doc, texto_indice, tamano=12, negrita=True, despues=2)
        for sub in subitems:
            p = _parrafo(doc, f"•  {sub}", tamano=10.5, color="4B5563", despues=0)
            p.paragraph_format.left_indent = Cm(0.9)
        _parrafo(doc, "", despues=2)

    # ---------------- 1. Resumen ejecutivo ----------------
    _titulo(doc, "1. Resumen ejecutivo", 1, nueva_pagina=True)
    _parrafo(
        doc,
        f"Este informe resume cómo se relacionan los hábitos digitales, el sueño, el rendimiento "
        f"académico, la actividad física y el estado emocional de {n:,} adolescentes de 13 a 19 años "
        f"(de {total_base:,} registros en total). Para mostrar qué cambia cuando el problema se agrava, "
        f"los jóvenes se comparan según su riesgo de depresión: bajo, medio y alto."
    )
    texto_riesgo = ""
    if not frecuencias_riesgo.empty:
        partes = []
        for _, fila in frecuencias_riesgo.iterrows():
            clave = str(fila["Categoría"]).lower()
            if clave in ETIQUETAS_RIESGO:
                partes.append(f"{fila['Porcentaje']:.1f}% en {ETIQUETAS_RIESGO[clave].lower()}")
        if partes:
            texto_riesgo = "En la selección actual, " + ", ".join(partes) + "."
    if texto_riesgo:
        _parrafo(doc, texto_riesgo)
    _imagen(
        doc,
        _png_frecuencia(frecuencias_riesgo, "Distribución del riesgo de depresión", colores_riesgo,
                        figsize=(6.0, 2.6)),
        13.5, lectura_frecuencia(frecuencias_riesgo)
    )
    doc.add_heading("Hallazgos clave", level=2)
    _parrafo(doc, "Cómo cambia cada variable entre el grupo de riesgo bajo y el de riesgo alto:", despues=4)
    _viñetas(doc, calcular_hallazgos(datos, cols))
    _parrafo(doc, "", despues=2)
    _parrafo(
        doc,
        "En resumen: los jóvenes con mayor riesgo de depresión pasan más tiempo en redes, duermen menos, "
        "rinden menos en la escuela, se mueven menos y reportan más estrés y ansiedad. Son asociaciones "
        "que se observan juntas, no causas demostradas.",
        cursiva=True, color="374151"
    )

    # ---------------- 2. Contexto y objetivos ----------------
    _titulo(doc, "2. Contexto y objetivos del análisis", 1, nueva_pagina=True)
    doc.add_heading("Por qué importa este tema", level=2)
    _parrafo(
        doc,
        "La adolescencia es una etapa de cambios rápidos: el cuerpo, las relaciones, las exigencias "
        "escolares y la vida digital se transforman casi al mismo tiempo. En ese contexto, los hábitos "
        "diarios (cuánto se duerme, cuánto tiempo se pasa frente a las pantallas, cuánto se estudia o se "
        "mueve el cuerpo) pueden fortalecer o desgastar el bienestar emocional."
    )
    _parrafo(
        doc,
        "Este informe no busca diagnosticar a nadie. Su propósito es ordenar la información de una base "
        "de datos de adolescentes y mostrar, de forma visual y sencilla, qué hábitos y qué condiciones "
        "emocionales aparecen juntos cuando el riesgo de depresión es mayor."
    )
    doc.add_heading("Objetivo general", level=2)
    _parrafo(
        doc,
        "Describir la relación entre los hábitos digitales, el sueño, el rendimiento académico, la "
        "actividad física, el estrés y la ansiedad de los adolescentes, tomando como referencia su "
        "nivel de riesgo de depresión."
    )
    doc.add_heading("Preguntas que guían el análisis", level=2)
    _viñetas(doc, [
        "¿Cuánto tiempo pasan en redes sociales los jóvenes de cada grupo de riesgo?",
        "¿Duermen menos, rinden menos y se mueven menos quienes tienen mayor riesgo?",
        "¿Cuánto aumentan el estrés y la ansiedad al pasar de riesgo bajo a riesgo alto?",
        "¿Importan por sí solas la edad, el género, la plataforma o la interacción social?",
        "¿Qué variables cambian juntas y con qué fuerza?",
    ])
    doc.add_heading("Cómo está organizado el informe", level=2)
    _parrafo(
        doc,
        "El análisis se divide en tres temas. El primero describe el perfil de los jóvenes y su entorno "
        "digital; el segundo, el sueño, el rendimiento y los hábitos de vida; el tercero, las condiciones "
        "emocionales y el riesgo de depresión. Cada variable tiene su propia página con una gráfica, una "
        "tabla, una explicación y una lectura de los datos. Al final se integran todos los resultados, "
        "se presentan las conclusiones y se proponen recomendaciones generales."
    )

    # ---------------- 3. Datos y metodología ----------------
    _titulo(doc, "3. Datos y metodología", 1, nueva_pagina=True)
    doc.add_heading("Fuente y alcance de los datos", level=2)
    _parrafo(
        doc,
        f"Los datos provienen del archivo «{nombre_csv}», que contiene {total_base:,} registros de "
        f"adolescentes y 12 variables sobre su perfil, sus hábitos y su estado emocional. Este informe "
        f"usa {n:,} registros ({pct_n:.1f}% del total) según los filtros activos en el momento de "
        f"descargarlo."
    )
    _parrafo(doc, f"Filtros aplicados: {filtros_txt}.", color="4B5563", cursiva=True)
    doc.add_heading("Cómo se calcularon los resultados", level=2)
    _viñetas(doc, [
        "Distribuciones: se cuenta cuántos adolescentes hay en cada categoría y qué porcentaje del total representan.",
        "Comparaciones por riesgo: se calcula el promedio de una variable en cada grupo de riesgo de depresión (bajo, medio y alto).",
        "Composición del riesgo: dentro de cada categoría de una variable, se calcula qué porcentaje de jóvenes tiene riesgo bajo, medio y alto.",
        "Correlaciones: se mide con el coeficiente de Pearson (r) qué tan juntas suben o bajan dos variables numéricas. Va de -1 a 1.",
        "Las variables numéricas se agrupan en rangos para poder contarlas (por ejemplo, 0–2 h, 2–4 h de redes).",
    ])
    doc.add_heading("Variables analizadas", level=2)
    filas_vars = [
        (variable, TIPOS_VARIABLE[variable][0], TIPOS_VARIABLE[variable][1],
         AGRUPACION.get(variable, "Se usan los valores tal como vienen en el archivo."))
        for variable in teoria_unificada_categorias
    ]
    _tabla_simple(
        doc, ["Variable", "Tipo", "Escala o valores", "Cómo se agrupa"],
        filas_vars, [4.2, 3.2, 4.2, 5.6], tamano=8.5, negrita_primera=True
    )
    doc.add_heading("Cómo leer las gráficas", level=2)
    _parrafo(
        doc,
        "Las gráficas de color verde, ámbar y rojo comparan los tres grupos de riesgo: verde es riesgo bajo, "
        "ámbar es riesgo medio y rojo es riesgo alto. Las gráficas azules muestran cuántos adolescentes hay "
        "en cada categoría. Las barras apiladas muestran, dentro de cada categoría, qué parte de los "
        "jóvenes pertenece a cada grupo de riesgo."
    )

    # ---------------- 4 a 6. Temas ----------------
    def bloque_comparacion(entrada, numero_sub, nueva_pagina):
        variable = entrada["variable"]
        info = teoria_unificada_categorias[variable]
        tabla = datos_de_grafica(entrada, datos, datos_cat, cols)
        _titulo(doc, f"{numero_sub} {entrada['titulo']}", 2, nueva_pagina=nueva_pagina)
        _parrafo(doc, f"{info['etiqueta']}  |  {info['dato']}", tamano=10, color="2F7FD8", negrita=True, despues=4)
        if tabla.empty:
            _parrafo(doc, "No hay datos con los filtros actuales.")
            return
        _imagen(doc, _png_comparacion(tabla, entrada["titulo"], entrada["unidad"]), 12.5,
                lectura_comparacion(tabla, entrada["unidad"]))
        filas = [
            (r["Riesgo"], f"{r['Valor']:.2f} {entrada['unidad']}", f"{int(r['Registros']):,}")
            for _, r in tabla.iterrows()
        ]
        _tabla_simple(doc, ["Grupo de riesgo", f"Promedio ({entrada['unidad']})", "Registros"],
                      filas, [6.0, 5.6, 5.6], derecha=(1, 2))
        _parrafo(doc, info["texto"])
        _ficha(doc, [
            ("¿Por qué se analiza?", entrada["por_que"]),
            ("¿Para qué sirve?", entrada["para_que"]),
            ("¿Cómo se lee?", entrada["como_leer"]),
        ])

    def bloque_frecuencia(entrada, numero_sub):
        variable = entrada["variable"]
        info = teoria_unificada_categorias[variable]
        frecuencias = datos_de_grafica(entrada, datos, datos_cat, cols)
        _titulo(doc, f"{numero_sub} {variable}", 2, nueva_pagina=True)
        _parrafo(doc, f"{info['etiqueta']}  |  {info['dato']}", tamano=10, color="2F7FD8", negrita=True, despues=4)
        _parrafo(doc, info["texto"])
        if frecuencias.empty:
            _parrafo(doc, "No hay registros con los filtros actuales.")
            return
        doc.add_heading("Distribución de los adolescentes", level=3)
        colores = colores_riesgo if variable == "Riesgo de depresión" else None
        alto_fig = max(2.6, 0.38 * len(frecuencias) + 1.3)
        _imagen(
            doc,
            _png_frecuencia(frecuencias, entrada["titulo"], colores, figsize=(6.2, alto_fig)),
            14.0, lectura_frecuencia(frecuencias)
        )
        _parrafo(doc, texto_distribucion(frecuencias))
        _tabla_frecuencias(doc, frecuencias)

        if variable == "Riesgo de depresión":
            doc.add_heading("Perfil promedio de cada grupo de riesgo", level=3)
            _parrafo(
                doc,
                "La siguiente tabla reúne el promedio de las variables numéricas principales en cada grupo "
                "de riesgo. Permite ver de un vistazo cómo cambia el perfil del joven cuando el riesgo aumenta."
            )
            _tabla_perfil(doc, datos, cols)
        else:
            comp = calcular_composicion(datos_cat, variable)
            if not comp.empty:
                doc.add_heading("Riesgo de depresión dentro de cada categoría", level=3)
                _imagen(
                    doc,
                    _png_composicion(comp, f"Riesgo de depresión según {variable.lower()}",
                                     figsize=(6.2, max(2.8, 0.40 * len(comp) + 1.7))),
                    14.0, lectura_composicion(comp)
                )
                _tabla_composicion(doc, comp)
        _ficha(doc, [
            ("¿De dónde salen los datos?", entrada["origen"]),
            ("¿Por qué se analiza?", entrada["por_que"]),
            ("¿Para qué sirve?", entrada["para_que"]),
        ])

    for indice_tema, (tema, _) in enumerate(ESTRUCTURA_TEMAS, start=1):
        numero_seccion = 3 + indice_tema
        _titulo(doc, f"{numero_seccion}. Tema {indice_tema}: {tema}", 1, nueva_pagina=True)
        _parrafo(doc, TEMA_INTRO[tema], color="4B5563", cursiva=True)
        _parrafo(doc, TEMA_NARRATIVA[tema])
        sub = 1
        comparaciones = [e for e in catalogo if e["tema"] == tema and e["tipo"] == "comparacion"]
        frecuencias_tema = [e for e in catalogo if e["tema"] == tema and e["tipo"] == "frecuencia"]
        for posicion, entrada in enumerate(comparaciones):
            bloque_comparacion(entrada, f"{numero_seccion}.{sub}", nueva_pagina=posicion > 0)
            sub += 1
        for entrada in frecuencias_tema:
            bloque_frecuencia(entrada, f"{numero_seccion}.{sub}")
            sub += 1

    # ---------------- 7. Análisis integrado ----------------
    _titulo(doc, "7. Análisis integrado de las variables", 1, nueva_pagina=True)
    _parrafo(
        doc,
        "Hasta aquí se revisó cada variable por separado. Esta sección las pone juntas: muestra el perfil "
        "promedio de cada grupo de riesgo y mide qué variables numéricas suben o bajan al mismo tiempo."
    )
    doc.add_heading("Perfil promedio por grupo de riesgo", level=2)
    _tabla_perfil(doc, datos, cols)
    for hallazgo in calcular_hallazgos(datos, cols)[:3]:
        _parrafo(doc, f"•  {hallazgo}", despues=2, color="374151")
    _parrafo(doc, "", despues=4)

    doc.add_heading("Mapa de correlaciones", level=2)
    corr = calcular_correlaciones(datos, cols)
    if corr is None:
        _parrafo(doc, "No hay suficientes registros con los filtros actuales para calcular correlaciones.")
    else:
        _parrafo(
            doc,
            "El mapa muestra el coeficiente de correlación de Pearson entre cada par de variables numéricas. "
            "Los tonos rojos indican que las dos variables tienden a subir juntas; los tonos azules, que "
            "cuando una sube la otra tiende a bajar; los tonos claros, que casi no hay relación."
        )
        _imagen(doc, _png_correlaciones(corr, "Correlación entre variables numéricas"), 13.0,
                "Cada celda es el coeficiente r entre dos variables (de -1 a 1).")
        pares = pares_correlacion(corr)
        if pares:
            doc.add_heading("Relaciones más fuertes", level=3)
            filas_pares = [(f"{a} y {b}", f"{r:+.2f}", describir_correlacion(r)) for a, b, r in pares]
            _tabla_simple(doc, ["Par de variables", "r", "Lectura"], filas_pares,
                          [6.0, 2.0, 9.2], derecha=(1,))
            _parrafo(
                doc,
                "Una correlación alta indica que dos variables cambian juntas, pero no demuestra que una "
                "cause la otra. Por ejemplo, el estrés y la ansiedad pueden subir a la vez porque comparten "
                "causas o porque se alimentan entre sí.",
                cursiva=True, color="374151"
            )

    # ---------------- 8. Conclusiones ----------------
    _titulo(doc, "8. Conclusiones", 1, nueva_pagina=True)
    _parrafo(doc, "Lo más importante que muestran los datos:", despues=4)
    _viñetas(doc, CONCLUSIONES, despues=6)
    doc.add_heading("Resultados de la selección actual", level=2)
    _viñetas(doc, calcular_hallazgos(datos, cols), despues=4)
    _parrafo(doc, "", despues=2)
    _parrafo(
        doc,
        "En conjunto, el riesgo de depresión no se asocia con un solo factor sino con una acumulación: "
        "más horas en redes, menos sueño, menor rendimiento académico, menos actividad física y niveles "
        "más altos de estrés y ansiedad aparecen juntos en los jóvenes con mayor riesgo."
    )

    # ---------------- 9. Recomendaciones y limitaciones ----------------
    _titulo(doc, "9. Recomendaciones y limitaciones", 1, nueva_pagina=True)
    doc.add_heading("Recomendaciones generales", level=2)
    _parrafo(
        doc,
        "Estas orientaciones se basan en las asociaciones observadas y no reemplazan la valoración de un "
        "profesional de salud mental.",
        cursiva=True, color="4B5563"
    )
    _viñetas(doc, RECOMENDACIONES, despues=5)
    doc.add_heading("Limitaciones del análisis", level=2)
    _viñetas(doc, LIMITACIONES, despues=5)

    # ---------------- 10. Glosario ----------------
    _titulo(doc, "10. Glosario de variables", 1, nueva_pagina=True)
    _parrafo(
        doc,
        "Significado de cada variable del archivo. Las cifras de la columna «Dato clave» corresponden "
        "al conjunto completo de datos.",
        despues=6
    )
    filas_glosario = [
        (variable, info["etiqueta"], info["dato"])
        for variable, info in teoria_unificada_categorias.items()
    ]
    _tabla_simple(doc, ["Variable", "Qué aporta", "Dato clave"], filas_glosario,
                  [4.6, 6.6, 6.0], negrita_primera=True)
    _parrafo(
        doc,
        "Para ver cada gráfica con su tabla y su explicación en un libro de cálculo, descarga también "
        "el archivo de Excel que acompaña este informe.",
        color="4B5563", cursiva=True, despues=0
    )

    salida = io.BytesIO()
    doc.save(salida)
    return salida.getvalue()


# -----------------------------------------
# 15. DESCARGA EN EXCEL (GRÁFICAS + TABLAS + CUADRO DE EXPLICACIÓN)
# -----------------------------------------

def _alto_texto(texto, ancho_caracteres, alto_linea=13.5, minimo=18):
    lineas = 0
    for parte in str(texto).split("\n"):
        lineas += max(1, math.ceil(len(parte) / max(ancho_caracteres, 1)))
    return max(minimo, lineas * alto_linea + 5)


PIXELES_FILA = 20  # alto de una fila normal de Excel (15 pt)


def construir_excel(datos, datos_cat, cols, filtros_txt, nombre_csv, total_base):
    """Crea el libro de Excel (índice, guía, hojas por tema, glosario y datos).

    Cada gráfica se inserta como imagen (se ve en cualquier programa), con su tabla
    de datos al lado y un cuadro de texto con la explicación justo debajo.
    """
    catalogo = construir_catalogo(cols, nombre_csv)
    col_riesgo = cols["Riesgo de depresión"]
    ahora = datetime.now().strftime("%d/%m/%Y %H:%M")

    salida = io.BytesIO()
    libro = xlsxwriter.Workbook(salida, {"in_memory": True})
    libro.set_properties({
        "title": "Salud mental en adolescentes: gráficas y explicación",
        "subject": "Resumen de gráficas con su origen, motivo y utilidad",
        "author": "Dashboard de salud mental",
    })

    base = {"font_name": "Arial", "font_size": 10, "valign": "top"}

    def formato(**extra):
        propiedades = dict(base)
        propiedades.update(extra)
        return libro.add_format(propiedades)

    f_titulo = formato(bold=True, font_size=20, font_color="#111827", valign="vcenter")
    f_sub = formato(font_size=10.5, font_color="#6B7280", text_wrap=True)
    f_seccion = formato(bold=True, font_size=12, font_color="#FFFFFF", bg_color="#111827", valign="vcenter", indent=1)
    f_th = formato(bold=True, font_color="#FFFFFF", bg_color="#1F2937", border=1, border_color="#374151",
                   text_wrap=True, valign="vcenter")
    f_td = formato(text_wrap=True, border=1, border_color="#D1D5DB")
    f_td_centro = formato(text_wrap=True, border=1, border_color="#D1D5DB", align="center")
    f_td_negrita = formato(text_wrap=True, border=1, border_color="#D1D5DB", bold=True)
    f_entero = formato(border=1, border_color="#D1D5DB", num_format="#,##0", align="right")
    f_decimal = formato(border=1, border_color="#D1D5DB", num_format="0.00", align="right")
    f_porcentaje = formato(border=1, border_color="#D1D5DB", num_format='0.0"%"', align="right")
    f_etiqueta = formato(bold=True, bg_color="#F3F4F6", border=1, border_color="#D1D5DB", text_wrap=True)
    f_enlace = formato(font_color="#1D4ED8", underline=1, border=1, border_color="#D1D5DB", text_wrap=True)
    f_enlace_simple = formato(font_color="#1D4ED8", underline=1)
    f_viñeta = formato(text_wrap=True)
    f_leyenda = {
        nombre: formato(bold=True, font_color="#FFFFFF", bg_color=color, align="center", valign="vcenter",
                        border=1, border_color="#FFFFFF")
        for nombre, color in COLORES_RIESGO_CLARO.items()
    }
    f_leyenda_azul = formato(bold=True, font_color="#FFFFFF", bg_color=AZUL_CLARO, align="center",
                             valign="vcenter", border=1, border_color="#FFFFFF")

    # Las hojas se crean en el orden en que se verán
    nombres_hojas = ["Inicio", "Guía de gráficas"] + list(HOJAS_TEMAS.values()) + ["Glosario", "Datos filtrados"]
    hojas = {nombre: libro.add_worksheet(nombre) for nombre in nombres_hojas}
    for nombre_hoja_i, hoja in hojas.items():
        hoja.hide_gridlines(2)
        if nombre_hoja_i != "Datos filtrados":
            hoja.set_landscape()
            hoja.set_paper(9)
            hoja.fit_to_pages(1, 0)

    # ---------- Hojas de cada tema: gráfica, tabla y cuadro de explicación ----------
    ancho_imagen_in = 8.0
    ancho_caja_px = 800
    for tema, _ in ESTRUCTURA_TEMAS:
        nombre_hoja = HOJAS_TEMAS[tema]
        hoja = hojas[nombre_hoja]
        hoja.set_zoom(90)
        hoja.set_column("A:A", 2)
        hoja.set_column("B:L", 10)
        hoja.set_column("M:M", 28)
        hoja.set_column("N:N", 16)
        hoja.set_column("O:O", 14)

        hoja.merge_range("B1:O1", tema, f_titulo)
        hoja.set_row(0, 34)
        hoja.merge_range("B2:O2", TEMA_INTRO[tema], f_sub)
        hoja.write_url("B3", "internal:'Guía de gráficas'!A1", f_enlace_simple, string="← Volver a la guía de gráficas")

        fila = 4
        for entrada in [e for e in catalogo if e["tema"] == tema]:
            tabla = datos_de_grafica(entrada, datos, datos_cat, cols)
            entrada["fila"] = fila
            es_comparacion = entrada["tipo"] == "comparacion"
            lectura = lectura_de_grafica(entrada, tabla)

            hoja.merge_range(fila, 1, fila, 14, f"Gráfica {entrada['numero']}: {entrada['titulo']}", f_seccion)
            hoja.set_row(fila, 24)
            fila_imagen = fila + 1

            if tabla.empty:
                hoja.merge_range(fila_imagen, 1, fila_imagen, 14, "Sin datos con los filtros actuales.", f_td)
                fila += 4
                continue

            # Gráfica (imagen)
            if es_comparacion:
                alto_in = 3.8
                png = _png_comparacion(tabla, entrada["titulo"], entrada["unidad"],
                                       figsize=(ancho_imagen_in, alto_in), dpi=140)
            else:
                alto_in = max(3.4, 0.42 * len(tabla) + 1.5)
                colores = None
                if entrada["variable"] == "Riesgo de depresión":
                    colores = {
                        c: COLORES_RIESGO_CLARO[ETIQUETAS_RIESGO[str(c).lower()]]
                        for c in tabla["Categoría"] if str(c).lower() in ETIQUETAS_RIESGO
                    }
                png = _png_frecuencia(tabla, entrada["titulo"], colores,
                                      figsize=(ancho_imagen_in, alto_in), dpi=140)
            hoja.insert_image(fila_imagen, 1, f"grafica_{entrada['numero']}.png",
                              {"image_data": io.BytesIO(png.getvalue()), "x_offset": 2, "y_offset": 4})

            # Tabla de datos, al lado de la gráfica
            if es_comparacion:
                encabezados = ["Grupo de riesgo", f"Promedio ({entrada['unidad']})", "Registros"]
            else:
                encabezados = ["Categoría", "Cantidad", "% del total"]
            for columna, encabezado in enumerate(encabezados):
                hoja.write(fila_imagen, 12 + columna, encabezado, f_th)
            for desplazamiento, registro in enumerate(tabla.itertuples(index=False), start=1):
                if es_comparacion:
                    hoja.write(fila_imagen + desplazamiento, 12, registro[0], f_td)
                    hoja.write_number(fila_imagen + desplazamiento, 13, float(registro[1]), f_decimal)
                    hoja.write_number(fila_imagen + desplazamiento, 14, int(registro[2]), f_entero)
                else:
                    hoja.write(fila_imagen + desplazamiento, 12, str(registro[0]), f_td)
                    hoja.write_number(fila_imagen + desplazamiento, 13, int(registro[1]), f_entero)
                    hoja.write_number(fila_imagen + desplazamiento, 14, float(registro[2]), f_porcentaje)

            # Cuadro de texto con la explicación, justo debajo de la gráfica
            filas_imagen = math.ceil(alto_in * 96 / PIXELES_FILA) + 1
            fila_caja = fila_imagen + filas_imagen
            secciones_texto = [
                ("¿Qué muestra?", entrada["que_muestra"]),
                ("¿De dónde salen los datos?", entrada["origen"]),
                ("¿Por qué se analiza?", entrada["por_que"]),
                ("¿Para qué sirve?", entrada["para_que"]),
                ("¿Cómo se lee?", entrada["como_leer"]),
                ("Lectura de los datos actuales", lectura),
            ]
            texto_caja = "\n\n".join(f"{titulo.upper()}\n{contenido}" for titulo, contenido in secciones_texto)
            lineas = sum(1 + math.ceil(len(contenido) / 105) for _, contenido in secciones_texto)
            lineas += len(secciones_texto) - 1
            alto_caja = lineas * 17 + 30
            hoja.insert_textbox(
                fila_caja, 1, texto_caja,
                {
                    "width": ancho_caja_px,
                    "height": alto_caja,
                    "x_offset": 2,
                    "y_offset": 2,
                    "font": {"name": "Arial", "size": 10, "color": "#1F2937"},
                    "align": {"vertical": "top", "horizontal": "left"},
                    "fill": {"color": "#F8FAFC"},
                    "line": {"color": "#94A3B8", "width": 1},
                },
            )
            filas_caja = math.ceil(alto_caja / PIXELES_FILA) + 1
            fila = fila_caja + filas_caja + 2

    # ---------- Guía de gráficas ----------
    guia = hojas["Guía de gráficas"]
    anchos_guia = [6, 30, 34, 26, 40, 50, 42, 42, 44, 18]
    for columna, ancho in enumerate(anchos_guia):
        guia.set_column(columna, columna, ancho)
    guia.merge_range(0, 0, 0, 9, "Guía de gráficas", f_titulo)
    guia.set_row(0, 34)
    guia.merge_range(
        1, 0, 1, 9,
        "Una fila por gráfica, en el orden en que aparecen en cada tema: qué muestra, de dónde salen sus datos, "
        "por qué se analiza y para qué sirve. Usa el enlace de la última columna para ir a la gráfica.",
        f_sub
    )
    guia.set_row(1, 30)
    encabezados_guia = [
        "N°", "Tema", "Gráfica", "Tipo", "¿Qué muestra?", "¿De dónde salen los datos?",
        "¿Por qué se analiza?", "¿Para qué sirve?", "¿Cómo se lee?", "Ir a la gráfica",
    ]
    fila_encabezado = 3
    for columna, encabezado in enumerate(encabezados_guia):
        guia.write(fila_encabezado, columna, encabezado, f_th)
    guia.set_row(fila_encabezado, 26)
    for desplazamiento, entrada in enumerate(catalogo, start=1):
        fila_guia = fila_encabezado + desplazamiento
        valores = [
            entrada["numero"], entrada["tema"], entrada["titulo"], entrada["tipo_texto"],
            entrada["que_muestra"], entrada["origen"], entrada["por_que"], entrada["para_que"],
            entrada["como_leer"],
        ]
        for columna, valor in enumerate(valores):
            if columna == 0:
                guia.write_number(fila_guia, columna, valor, f_td_centro)
            elif columna == 2:
                guia.write(fila_guia, columna, valor, f_td_negrita)
            else:
                guia.write(fila_guia, columna, valor, f_td)
        guia.write_url(
            fila_guia, 9, f"internal:'{entrada['hoja']}'!B{entrada['fila'] + 1}",
            f_enlace, string=f"Ir a hoja {entrada['hoja'][0]}"
        )
        guia.set_row(fila_guia, max(_alto_texto(valor, ancho) for valor, ancho in zip(valores[1:], anchos_guia[1:])))
    guia.autofilter(fila_encabezado, 0, fila_encabezado + len(catalogo), 9)
    guia.freeze_panes(fila_encabezado + 1, 3)

    # ---------- Glosario ----------
    glosario = hojas["Glosario"]
    for columna, ancho in enumerate([32, 30, 22, 34, 38, 90]):
        glosario.set_column(columna, columna, ancho)
    glosario.merge_range(0, 0, 0, 5, "Glosario de variables", f_titulo)
    glosario.set_row(0, 34)
    glosario.merge_range(
        1, 0, 1, 5,
        "Qué significa cada variable del archivo. Las cifras de «Dato clave» corresponden al conjunto completo de datos.",
        f_sub
    )
    encabezados_glosario = ["Variable", "Columna en el archivo", "Tipo de dato", "Valores o escala", "Dato clave", "Explicación"]
    for columna, encabezado in enumerate(encabezados_glosario):
        glosario.write(3, columna, encabezado, f_th)
    for desplazamiento, (variable, info) in enumerate(teoria_unificada_categorias.items(), start=1):
        tipo_dato, escala = TIPOS_VARIABLE[variable]
        fila_g = 3 + desplazamiento
        valores_g = [variable, cols[variable], tipo_dato, escala, info["dato"], info["texto"]]
        for columna, valor in enumerate(valores_g):
            glosario.write(fila_g, columna, valor, f_td_negrita if columna == 0 else f_td)
        glosario.set_row(fila_g, _alto_texto(info["texto"], 90))
    glosario.freeze_panes(4, 1)

    # ---------- Datos filtrados ----------
    hoja_datos = hojas["Datos filtrados"]
    hoja_datos.hide_gridlines(0)
    tabla_datos = datos.astype(object).where(datos.notna(), "")
    filas_datos = tabla_datos.values.tolist()
    nombres_columnas = [str(c) for c in datos.columns]
    hoja_datos.add_table(
        0, 0, max(len(filas_datos), 1), len(nombres_columnas) - 1,
        {
            "data": filas_datos,
            "columns": [{"header": nombre} for nombre in nombres_columnas],
            "style": "Table Style Medium 2",
        }
    )
    for columna, nombre in enumerate(nombres_columnas):
        hoja_datos.set_column(columna, columna, min(max(len(nombre) + 4, 14), 32))
    hoja_datos.freeze_panes(1, 0)

    # ---------- Inicio ----------
    inicio = hojas["Inicio"]
    inicio.set_column("A:A", 2)
    inicio.set_column("B:B", 36)
    inicio.set_column("C:C", 22)
    inicio.set_column("D:D", 78)
    ancho_inicio = 22 + 78

    inicio.merge_range("B2:D2", "Salud mental en adolescentes", f_titulo)
    inicio.set_row(1, 36)
    inicio.merge_range("B3:D3", "Gráficas y explicación de cada una", formato(font_size=13, font_color="#4B5563"))
    inicio.merge_range("B4:D4", f"Generado el {ahora}  |  Fuente: {nombre_csv}", f_sub)

    inicio.write("B6", "Filtros aplicados", f_etiqueta)
    inicio.merge_range("C6:D6", filtros_txt, f_td)
    inicio.set_row(5, _alto_texto(filtros_txt, ancho_inicio))

    n = len(datos)
    altos = int((datos[col_riesgo].astype(str).str.lower() == "high").sum())
    pct_n = n / total_base * 100 if total_base else 0
    pct_altos = altos / n * 100 if n else 0

    inicio.merge_range("B8:D8", "Indicadores", f_seccion)
    inicio.set_row(7, 24)
    for columna, encabezado in enumerate(["Indicador", "Valor", "Nota"]):
        inicio.write(8, 1 + columna, encabezado, f_th)
    indicadores = [
        ("Adolescentes en la selección", n, f"{pct_n:.1f}% del total de registros"),
        ("Total de registros", total_base, "Base de datos completa"),
        ("Riesgo alto de depresión", altos, f"{pct_altos:.1f}% de la selección"),
    ]
    for desplazamiento, (nombre, valor, nota) in enumerate(indicadores, start=1):
        inicio.write(8 + desplazamiento, 1, nombre, f_td_negrita)
        inicio.write_number(8 + desplazamiento, 2, valor, f_entero)
        inicio.write(8 + desplazamiento, 3, nota, f_td)

    fila_i = 13
    inicio.merge_range(fila_i, 1, fila_i, 3, "Hallazgos clave (riesgo bajo frente a riesgo alto)", f_seccion)
    inicio.set_row(fila_i, 24)
    for desplazamiento, hallazgo in enumerate(calcular_hallazgos(datos, cols), start=1):
        inicio.merge_range(fila_i + desplazamiento, 1, fila_i + desplazamiento, 3, f"•  {hallazgo}", f_viñeta)
        inicio.set_row(fila_i + desplazamiento, _alto_texto(hallazgo, ancho_inicio + 14))

    fila_i = fila_i + len(UNIDADES) + 2
    inicio.merge_range(fila_i, 1, fila_i, 3, "Contenido del libro", f_seccion)
    inicio.set_row(fila_i, 24)
    inicio.write(fila_i + 1, 1, "Hoja", f_th)
    inicio.merge_range(fila_i + 1, 2, fila_i + 1, 3, "Qué encontrarás", f_th)
    contenido = [
        ("Guía de gráficas", f"Tabla con las {len(catalogo)} gráficas en orden: qué muestra cada una, de dónde salen los datos, por qué se analiza y para qué sirve."),
        (HOJAS_TEMAS[PESTANA_1], "Gráficas del contexto, el perfil de los jóvenes y su uso de redes. Cada gráfica trae su tabla de datos y, debajo, un cuadro de texto con la explicación."),
        (HOJAS_TEMAS[PESTANA_2], "Gráficas de sueño, rendimiento académico, actividad física y pantalla antes de dormir, con su tabla y su explicación."),
        (HOJAS_TEMAS[PESTANA_3], "Gráficas de estrés, ansiedad, interacción social y riesgo de depresión, con su tabla y su explicación."),
        ("Glosario", "Significado, tipo y escala de cada variable del archivo."),
        ("Datos filtrados", "Los registros que pasan los filtros activos, con filtros y encabezados fijos."),
    ]
    for desplazamiento, (hoja_destino, descripcion) in enumerate(contenido, start=2):
        inicio.write_url(fila_i + desplazamiento, 1, f"internal:'{hoja_destino}'!A1", f_enlace, string=hoja_destino)
        inicio.merge_range(fila_i + desplazamiento, 2, fila_i + desplazamiento, 3, descripcion, f_td)
        inicio.set_row(fila_i + desplazamiento, _alto_texto(descripcion, ancho_inicio))

    fila_i = fila_i + len(contenido) + 3
    inicio.merge_range(fila_i, 1, fila_i, 3, "Cómo leer los colores", f_seccion)
    inicio.set_row(fila_i, 24)
    leyenda = [
        (f_leyenda["Riesgo bajo"], "Riesgo bajo", "Grupo de adolescentes con riesgo bajo de depresión."),
        (f_leyenda["Riesgo medio"], "Riesgo medio", "Grupo con riesgo medio de depresión."),
        (f_leyenda["Riesgo alto"], "Riesgo alto", "Grupo con riesgo alto de depresión."),
        (f_leyenda_azul, "Azul", "Cantidad de adolescentes en cada categoría (gráficas de distribución)."),
    ]
    for desplazamiento, (formato_color, nombre, descripcion) in enumerate(leyenda, start=1):
        inicio.write(fila_i + desplazamiento, 1, nombre, formato_color)
        inicio.merge_range(fila_i + desplazamiento, 2, fila_i + desplazamiento, 3, descripcion, f_td)

    fila_i = fila_i + len(leyenda) + 2
    inicio.merge_range(fila_i, 1, fila_i, 3, "Notas", f_seccion)
    inicio.set_row(fila_i, 24)
    notas = [
        "Los promedios y conteos se calcularon con los registros de la hoja «Datos filtrados», agrupados como se explica en cada gráfica.",
        "Estos datos muestran asociaciones, no causas: que dos variables cambien juntas no demuestra que una provoque la otra.",
    ]
    for desplazamiento, nota in enumerate(notas, start=1):
        inicio.merge_range(fila_i + desplazamiento, 1, fila_i + desplazamiento, 3, f"•  {nota}", f_viñeta)
        inicio.set_row(fila_i + desplazamiento, _alto_texto(nota, ancho_inicio + 14))

    inicio.activate()
    inicio.set_first_sheet()
    libro.close()
    return salida.getvalue()


# -----------------------------------------
# 16. GENERACIÓN EN MEMORIA Y BOTONES DE DESCARGA
# -----------------------------------------

@st.cache_data(show_spinner=False)
def generar_word(datos, datos_cat, cols, filtros_txt, nombre_csv, total_base):
    return construir_word(datos, datos_cat, cols, filtros_txt, nombre_csv, total_base)


@st.cache_data(show_spinner=False)
def generar_excel(datos, datos_cat, cols, filtros_txt, nombre_csv, total_base):
    return construir_excel(datos, datos_cat, cols, filtros_txt, nombre_csv, total_base)


MIME_WORD = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
MIME_EXCEL = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _argumentos_exportacion():
    return (df_filtrado, df_cat_filtrado, columnas, descripcion_filtros, RUTA.name, len(df))


def _avisos_exportacion():
    """Devuelve True si se puede generar; si no, muestra el aviso correspondiente."""
    if not EXPORT_DISPONIBLE:
        st.warning(
            "Para activar las descargas instala las librerías que faltan con este comando "
            "y vuelve a ejecutar la app:"
        )
        st.code("pip install python-docx xlsxwriter matplotlib", language="bash")
        st.caption(f"Detalle técnico: {EXPORT_ERROR}")
        return False
    if df_filtrado.empty:
        st.info("No hay registros con los filtros actuales. Quita algún filtro para generar los archivos.")
        return False
    return True


def _boton_word(clave):
    # El archivo se prepara solo para los filtros activos; si cambian, hay que prepararlo de nuevo.
    if st.button("Preparar informe de Word", key=f"preparar_word_{clave}", use_container_width=True):
        st.session_state["word_listo"] = descripcion_filtros
    if st.session_state.get("word_listo") == descripcion_filtros:
        with st.spinner("Creando el informe de Word (puede tardar unos segundos)..."):
            try:
                bytes_word = generar_word(*_argumentos_exportacion())
            except Exception as error:
                st.error(f"No se pudo crear el Word: {error}")
            else:
                st.download_button(
                    "Descargar informe en Word",
                    data=bytes_word,
                    file_name="informe_salud_mental.docx",
                    mime=MIME_WORD,
                    key=f"descargar_word_{clave}",
                    use_container_width=True
                )


def _boton_excel(clave):
    if st.button("Preparar archivo de Excel", key=f"preparar_excel_{clave}", use_container_width=True):
        st.session_state["excel_listo"] = descripcion_filtros
    if st.session_state.get("excel_listo") == descripcion_filtros:
        with st.spinner("Creando el libro de Excel..."):
            try:
                bytes_excel = generar_excel(*_argumentos_exportacion())
            except Exception as error:
                st.error(f"No se pudo crear el Excel: {error}")
            else:
                st.download_button(
                    "Descargar gráficas en Excel",
                    data=bytes_excel,
                    file_name="graficas_salud_mental.xlsx",
                    mime=MIME_EXCEL,
                    key=f"descargar_excel_{clave}",
                    use_container_width=True
                )


def render_word_superior():
    """Bloque destacado al inicio de la página para descargar el informe en Word."""
    st.markdown(
        """
        <div class="word-banner">
            <div class="word-titulo">Descarga el informe completo en Word</div>
            <p>Más de 20 páginas con el resumen del tema: hallazgos, gráficas, tablas y la explicación de
            cada variable. Refleja los filtros activos del panel lateral.</p>
        </div>
        """,
        unsafe_allow_html=True
    )
    if _avisos_exportacion():
        columna_izq, _ = st.columns([1, 2])
        with columna_izq:
            _boton_word("superior")


def render_descargas(clave):
    st.markdown("### Descargar el resumen")
    st.caption("Los archivos reflejan los filtros activos del panel lateral.")

    if not _avisos_exportacion():
        return

    col_word, col_excel = st.columns(2)

    with col_word:
        st.markdown("**Informe en Word (.docx)**")
        st.caption("Informe de más de 20 páginas con hallazgos, gráficas, tablas y explicaciones.")
        _boton_word(clave)

    with col_excel:
        st.markdown("**Gráficas explicadas en Excel (.xlsx)**")
        st.caption("Cada gráfica con su tabla y un cuadro de texto con la explicación debajo, en orden por tema.")
        _boton_excel(clave)


with zona_word_superior:
    render_word_superior()


# -----------------------------------------
# 17. RESUMEN RÁPIDO (TODO EL TEMA EN UNA PÁGINA)
# -----------------------------------------

def render_resumen_rapido():
    st.markdown("### Resumen rápido del tema")

    if df_filtrado.empty:
        st.warning("No hay registros para la combinación actual de filtros. Prueba quitar alguno.")
        return

    render_bloque_teoria_principal(
        "Resumen · Vista rápida",
        f"{len(df_filtrado):,} adolescentes en la selección",
        "Esta vista junta lo esencial: cómo cambian los hábitos y las condiciones emocionales de los "
        "adolescentes cuando aumenta el riesgo de depresión. Las cifras y las gráficas se actualizan con "
        "los filtros del panel lateral. Para ver el detalle de cada variable, elige uno de los temas de arriba."
    )

    render_bloque_lista(
        "Hallazgos clave",
        "Riesgo bajo frente a riesgo alto",
        calcular_hallazgos(df_filtrado, columnas)
    )

    st.markdown("#### Qué cambia cuando sube el riesgo")
    variables = list(UNIDADES.items())
    for grupo in (variables[:3], variables[3:]):
        for columna, (variable, unidad) in zip(st.columns(3), grupo):
            with columna:
                mostrar_grafico(
                    crear_grafico_comparacion(
                        df_filtrado,
                        columnas["Riesgo de depresión"],
                        columnas[variable],
                        NOMBRES_CORTOS[variable],
                        unidad
                    )
                )

    st.markdown("#### Cuántos adolescentes hay en cada nivel de riesgo")
    izquierda, derecha = st.columns([3, 2])
    with izquierda:
        figura_riesgo, _ = crear_grafico(df_cat_filtrado["Riesgo de depresión"])
        mostrar_grafico(figura_riesgo)
    with derecha:
        render_bloque_lista("Conclusiones", "Lectura general", CONCLUSIONES)

    render_descargas("resumen")


# -----------------------------------------
# 18. ACCESO SUPERIOR A PESTAÑAS (SOLO SE MUESTRAN AL CLICAR)
# -----------------------------------------

st.markdown("## Explora por tema")

pestana_activa = st.radio(
    "Selecciona el tema que deseas explorar:",
    options=[OPCION_INICIAL, OPCION_RESUMEN, PESTANA_1, PESTANA_2, PESTANA_3],
    index=0,
    horizontal=True,
    label_visibility="collapsed"
)

if pestana_activa == OPCION_INICIAL:
    st.info(
        "Descarga arriba el informe completo en Word, o empieza por «Resumen rápido del tema» para ver "
        "lo esencial con gráficas y descargar también el Excel. Con cada tema puedes ver el detalle."
    )

elif pestana_activa == OPCION_RESUMEN:
    render_resumen_rapido()

elif pestana_activa == PESTANA_1:
    if df_filtrado.empty:
        st.warning("No hay registros para la combinación actual de filtros. Prueba quitar alguno.")
    else:
        sub1_1, sub1_2, sub1_3, sub1_4, sub1_5 = st.tabs([
            "Enfoque general y redes vs. riesgo",
            "Edad",
            "Género",
            "Horas diarias en redes",
            "Plataforma de uso"
        ])

        with sub1_1:
            st.subheader("Salud mental adolescente vinculada a hábitos digitales y estilo de vida")
            render_bloque_teoria_principal(
                "Enfoque integral · Desplazamiento del tiempo",
                "Redes: 2.97 h (bajo) → 6.60 h (alto)",
                "El conjunto de datos evalúa el bienestar psicológico de jóvenes entre 13 y 19 años frente a su rutina diaria (exposición a redes sociales, pantallas antes de dormir, horas de sueño, rendimiento académico, actividad física e interacción social). El uso excesivo de redes sociales es un detonante clave que pasa de 2.97 h/día en riesgo bajo de depresión a 5.42 h/día en riesgo medio y 6.60 h/día en riesgo alto; bajo la lógica del desplazamiento del tiempo y la sobrecarga atencional, dedicar más horas diarias a redes compite con el descanso y el estudio y suma estímulos constantes."
            )
            mostrar_grafico(
                crear_grafico_comparacion(
                    df_filtrado,
                    columnas["Riesgo de depresión"],
                    columnas["Horas diarias en redes sociales"],
                    "Horas diarias en redes según riesgo de depresión",
                    "h/día"
                )
            )

        with sub1_2:
            render_subtema_categoria("Edad", df_cat_filtrado, len(df_filtrado))

        with sub1_3:
            render_subtema_categoria("Género", df_cat_filtrado, len(df_filtrado))

        with sub1_4:
            render_subtema_categoria("Horas diarias en redes sociales", df_cat_filtrado, len(df_filtrado))

        with sub1_5:
            render_subtema_categoria("Plataforma de uso", df_cat_filtrado, len(df_filtrado))

elif pestana_activa == PESTANA_2:
    if df_filtrado.empty:
        st.warning("No hay registros para la combinación actual de filtros. Prueba quitar alguno.")
    else:
        sub2_1, sub2_2, sub2_3, sub2_4, sub2_5 = st.tabs([
            "Comparación de causas y hábitos",
            "Horas de sueño",
            "Pantalla antes de dormir",
            "Rendimiento académico",
            "Actividad física"
        ])

        with sub2_1:
            st.subheader("Causas por las que se generan estas condiciones y comparación")
            render_bloque_teoria_principal(
                "Comparación de causas · Impacto diferencial y regulación",
                "Sueño: 6.85 → 5.23 h · Rend.: 3.31 → 2.28",
                "Al comparar las causas frente al riesgo de depresión se observa que la privación de sueño baja de 6.85 h (riesgo bajo) a 5.23 h (riesgo alto), el rendimiento académico cae de 3.31 a 2.28 y la actividad física pasa de 1.09 h/día a 0.84 h/día, mientras que factores aislados como edad, plataforma específica o interacción social tienen impacto mínimo; el sueño insuficiente y las dificultades académicas merman la regulación emocional y la atención, y la menor actividad física reduce un apoyo moderado frente a la tensión."
            )
            c_a, c_b, c_c = st.columns(3)
            with c_a:
                mostrar_grafico(
                    crear_grafico_comparacion(
                        df_filtrado,
                        columnas["Riesgo de depresión"],
                        columnas["Horas de sueño"],
                        "Sueño vs. riesgo de depresión",
                        "h"
                    )
                )
            with c_b:
                mostrar_grafico(
                    crear_grafico_comparacion(
                        df_filtrado,
                        columnas["Riesgo de depresión"],
                        columnas["Rendimiento académico"],
                        "Rendimiento vs. riesgo de depresión",
                        "pts"
                    )
                )
            with c_c:
                mostrar_grafico(
                    crear_grafico_comparacion(
                        df_filtrado,
                        columnas["Riesgo de depresión"],
                        columnas["Actividad física"],
                        "Actividad física vs. riesgo de depresión",
                        "h/d"
                    )
                )

        with sub2_2:
            render_subtema_categoria("Horas de sueño", df_cat_filtrado, len(df_filtrado))

        with sub2_3:
            render_subtema_categoria("Pantalla antes de dormir", df_cat_filtrado, len(df_filtrado))

        with sub2_4:
            render_subtema_categoria("Rendimiento académico", df_cat_filtrado, len(df_filtrado))

        with sub2_5:
            render_subtema_categoria("Actividad física", df_cat_filtrado, len(df_filtrado))

elif pestana_activa == PESTANA_3:
    if df_filtrado.empty:
        st.warning("No hay registros para la combinación actual de filtros. Prueba quitar alguno.")
    else:
        sub3_1, sub3_2, sub3_3, sub3_4, sub3_5 = st.tabs([
            "Condiciones clínicas y efecto acumulativo",
            "Interacción social",
            "Nivel de estrés",
            "Nivel de ansiedad",
            "Riesgo de depresión"
        ])

        with sub3_1:
            st.subheader("Condiciones que aparecen en la base de datos y efecto acumulativo")
            render_bloque_teoria_principal(
                "Condiciones y retroalimentación · Efecto acumulativo",
                "Estrés: 3.17 → 9.11 · Ansiedad: 2.87 → 8.49",
                "1. Estrés: tensión física o emocional ante exigencias y sobrecarga (promedio general 5.60; sube de 3.17 en riesgo bajo a 9.11 en riesgo alto). 2. Ansiedad: respuesta emocional ante amenaza o preocupación (promedio general 5.16; sube de 2.87 en riesgo bajo a 8.49 en riesgo alto). 3. Depresión: estado de ánimo afectado (tristeza, pérdida de interés, fatiga); existe retroalimentación clínica y un efecto acumulativo cuando se suman más redes, menos sueño y menor rendimiento académico."
            )
            e_izq, e_der = st.columns(2)
            with e_izq:
                mostrar_grafico(
                    crear_grafico_comparacion(
                        df_filtrado,
                        columnas["Riesgo de depresión"],
                        columnas["Nivel de estrés"],
                        "Estrés promedio según riesgo de depresión",
                        "/10"
                    )
                )
            with e_der:
                mostrar_grafico(
                    crear_grafico_comparacion(
                        df_filtrado,
                        columnas["Riesgo de depresión"],
                        columnas["Nivel de ansiedad"],
                        "Ansiedad promedio según riesgo de depresión",
                        "/10"
                    )
                )

        with sub3_2:
            render_subtema_categoria("Nivel de interacción social", df_cat_filtrado, len(df_filtrado))

        with sub3_3:
            render_subtema_categoria("Nivel de estrés", df_cat_filtrado, len(df_filtrado))

        with sub3_4:
            render_subtema_categoria("Nivel de ansiedad", df_cat_filtrado, len(df_filtrado))

        with sub3_5:
            render_subtema_categoria("Riesgo de depresión", df_cat_filtrado, len(df_filtrado))


# -----------------------------------------
# 19. TABLA (OCULTA EN EXPANDER)
# -----------------------------------------

st.write("")

with st.expander("Consultar registros filtrados"):
    st.dataframe(
        df_filtrado,
        use_container_width=True,
        hide_index=True
    )


# -----------------------------------------
# 20. EXPORTAR INFORMACIÓN
# -----------------------------------------

st.markdown("## Exportar información")

# En «Resumen rápido» las descargas ya aparecen dentro de esa vista
if pestana_activa != OPCION_RESUMEN:
    render_descargas("final")

st.download_button(
    label="Descargar datos filtrados (CSV)",
    data=df_filtrado.to_csv(index=False).encode("utf-8-sig"),
    file_name="salud_mental_adolescente_filtrado.csv",
    mime="text/csv"
)

st.caption(
    "Dashboard de análisis estadístico | Salud mental en adolescentes"
)