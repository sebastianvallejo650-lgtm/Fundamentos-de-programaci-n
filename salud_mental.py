import pandas as pd
import streamlit as st

st.set_page_config(page_title="Salud Mental en Adolescentes", layout="wide")

# ---------- RUTA DEL ARCHIVO (se define primero) ----------
ruta = "https://raw.githubusercontent.com/johanbxr838/fundamentos-de-programacion/ed7f9362bca47bcab6d0dc1e7dd0707602723ae8/datasets/salud_mental_adolescentes.csv"

# ---------- ESTILOS ----------
st.markdown(
    """
<style>
/* Solo centra lo que esté dentro de .encabezado */
.encabezado { text-align: center; }
.encabezado h1 { color: #4A3AFF; font-weight: 800; }
.encabezado h2 { color: #6C63FF; }

/* Subtítulos del resto de la página: a la izquierda */
h3 { color: #3D348B; text-align: left; }

/* Tarjetas */
.tarjetas {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 20px;
    margin: 30px 0;
}
.tarjeta {
    border-radius: 18px;
    padding: 24px 18px;
    text-align: center;
    color: white;
    box-shadow: 0 6px 16px rgba(0,0,0,0.25);
    transition: transform 0.2s ease;
}
.tarjeta:hover { transform: translateY(-6px); }
.tarjeta .icono { font-size: 40px; margin-bottom: 8px; }
.tarjeta h3 { color: white !important; font-size: 19px; margin: 0 0 10px 0; text-align: center; }
.tarjeta p { font-size: 14.5px; line-height: 1.5; margin: 0; color: white !important; }

.c1 { background: linear-gradient(135deg, #6C63FF, #4A3AFF); }
.c2 { background: linear-gradient(135deg, #FF6B6B, #E63946); }
.c3 { background: linear-gradient(135deg, #F7971E, #FFB347); }
.c4 { background: linear-gradient(135deg, #11998E, #38EF7D); }

@media (max-width: 1000px) {
    .tarjetas { grid-template-columns: repeat(2, 1fr); }
}
</style>
""",
    unsafe_allow_html=True,
)

# ---------- TÍTULOS (centrados) ----------
st.markdown(
    """
<div class="encabezado">
    <h1>Salud Mental en Adolescentes</h1>
    <h2>Análisis de datos sobre la salud mental en adolescentes</h2>
</div>
""",
    unsafe_allow_html=True,
)

# ---------- TARJETAS (centradas) ----------
tarjetas = [
    ("c1", "🧠", "Salud mental adolescente vinculada a hábitos digitales y estilo de vida",
     "Evalúa el bienestar psicológico de jóvenes de 13 a 19 años (estrés, ansiedad y riesgo de depresión) frente a su rutina diaria."),
    ("c2", "📊", "Condiciones que aparecen en la base de datos",
     "Tres condiciones psicológicas (estrés, ansiedad y depresión) medidas en una escala del 1 al 10, con promedio general de 5.60."),
    ("c3", "⚠️", "Causas por las que se generan estas condiciones",
     "El uso excesivo de redes sociales, el bajo rendimiento académico, la privación de sueño y la baja actividad física son los factores de mayor impacto."),
    ("c4", "🔍", "Comparación de causas y lo que generan",
     "A mayor riesgo de depresión: más horas en redes (2.97 a 6.60), menos sueño (6.85 a 5.23 h) y menor rendimiento académico (3.31 a 2.28)."),
]

html = '<div class="tarjetas">'
for clase, icono, titulo, resumen in tarjetas:
    html += (
        f'<div class="tarjeta {clase}">'
        f'<div class="icono">{icono}</div>'
        f'<h3>{titulo}</h3>'
        f'<p>{resumen}</p>'
        f'</div>'
    )
html += "</div>"

st.markdown(html, unsafe_allow_html=True)

# ---------- DETALLE (a la izquierda) ----------
st.subheader("Salud mental adolescente vinculada a hábitos digitales y estilo de vida")
st.write("El conjunto de datos evalúa el bienestar psicológico de jóvenes entre 13 y 19 años midiendo de forma simultánea tres indicadores clínicos (nivel de estrés, nivel de ansiedad y riesgo de depresión) frente a cambios observables de su rutina diaria como: tiempo de exposición a redes sociales, uso de pantallas antes de dormir, horas de sueño, rendimiento académico, actividad física e interacción social.")

st.subheader("Condiciones que aparecen en la base de datos")
st.write("El archivo muestra tres condiciones psicológicas:")
st.write("1. **Estrés:** Es respuesta de tensión física o emocional ante exigencias del entorno y sobrecarga de estímulos. En la base de datos se mide en una escala numérica continua del 1 al 10 (promedio general: 5.60), donde los valores cercanos a 10 representan una sobrecarga severa.")
st.write("2. **Ansiedad:** Es una respuesta emocional ante situaciones de amenaza o peligro percibido, que puede manifestarse a través de síntomas físicos, cognitivos y conductuales. En la base de datos se mide en una escala numérica continua del 1 al 10 (promedio general: 5.60), donde los valores cercanos a 10 representan un nivel elevado de ansiedad.")
st.write("3. **Depresión:** Es un trastorno del estado de ánimo que se caracteriza por la presencia de tristeza, pérdida de interés o placer, cambios en el apetito y el sueño, fatiga y dificultad para concentrarse. En la base de datos se mide en una escala numérica continua del 1 al 10 (promedio general: 5.60), donde los valores cercanos a 10 representan un nivel elevado de depresión.")

st.subheader("Causas por las que se generan estas condiciones")
st.write("Al relacionar cambios de hábitos con los indicadores clínicos del conjunto de datos, se identifican causas directas y un grupo de cambios de mínimo impacto.")
st.write("- **Uso excesivo de redes sociales:** Es el detonante más fuerte. A mayor cantidad de horas en redes sociales, aumentan de forma directa tanto el estrés como la ansiedad. Quienes tienen riesgo alto de depresión pasan en promedio 6.6 horas diarias en redes, frente a 2.97 horas diarias en quienes tienen riesgo bajo.")
st.write("- **Bajo rendimiento académico:** Medido en una escala de 2.0 a 4.0, presenta la correlación inversa más alta con el deterioro mental. Un desempeño académico bajo coincide sistemáticamente con los niveles más altos de angustia psicológica.")
st.write("- **Privación de sueño:** Dormir pocas horas tiene una fuerte relación inversa con el estrés y la ansiedad. Los adolescentes con riesgo alto de depresión duermen en promedio 5.23 horas, mientras que los de riesgo bajo duermen 6.85 horas.")
st.write("- **Baja actividad física:** Medida en horas diarias, muestra una relación inversa moderada; la falta de ejercicio se asocia con un incremento progresivo del riesgo depresivo.")
st.write("- **Factores de impacto mínimo en este dataset:** El tiempo de pantalla justo antes de dormir, la edad, la plataforma específica utilizada y el nivel de interacción social presencial presentan variaciones nulas sobre los niveles de estrés, ansiedad o depresión dentro de estos registros.")

st.subheader("Comparación de causas y lo que generan")
st.write("- **Horas diarias en redes sociales frente a estrés, ansiedad y depresión:** Presenta una correlación directa muy alta tanto con el estrés como con la ansiedad. En los adolescentes con riesgo bajo de depresión el consumo promedio es de 2.97 horas/día, sube a 5.42 horas/día en el grupo de riesgo medio y alcanza 6.60 horas/día en quienes tienen riesgo alto. Esta exposición prolongada genera una sobrecarga constante de estímulos digitales que dispara el estrés y la ansiedad por encima de 8/10 cuando se superan las 6 horas diarias.")
st.write("- **Rendimiento académico frente a deterioro emocional:** Mantiene la relación inversa más fuerte del dataset con el estrés y la ansiedad. Mientras que los jóvenes con riesgo bajo de depresión mantienen un promedio académico de 3.31 sobre 4.00, en el nivel medio desciende a 2.62 y en el nivel alto cae a 2.28. Este descenso escolar genera frustración y presión académica continua, acompañando directamente el tránsito hacia el riesgo alto de depresión.")
st.write("- **Horas de sueño frente a regulación emocional:** Muestra una correlación inversa alta con el estrés y la ansiedad. Los adolescentes en riesgo bajo de depresión duermen en promedio 6.85 horas por noche, frente a 5.78 horas en riesgo medio y apenas 5.23 horas en riesgo alto. Dormir menos de 5.5 horas diarias provoca agotamiento neurocognitivo, reduce la capacidad de regulación emocional e incrementa de forma marcada la vulnerabilidad depresiva.")
st.write("- **Actividad física frente a tensión acumulada:** Presenta una correlación inversa moderada con el estrés y la ansiedad. El tiempo diario dedicado al ejercicio pasa de 1.09 horas/día en adolescentes con riesgo bajo de depresión a 0.94 horas/día en riesgo medio y 0.84 horas/día en riesgo alto. Aunque su peso es menor que el de las redes sociales o el sueño, la reducción de la actividad física disminuye la liberación de tensión corporal y refuerza secundariamente los cuadros de ansiedad y depresión.")
st.write("- **Interacción entre estrés, ansiedad y riesgo de depresión:** Entre los propios indicadores clínicos existe una retroalimentación casi total. En el grupo de riesgo bajo de depresión el estrés promedio es de 3.17/10 y la ansiedad de 2.87/10; en el grupo de riesgo medio suben a 7.16/10 y 6.65/10; y en el grupo de riesgo alto alcanzan 9.11/10 y 8.49/10, respectivamente. De este modo, el estrés elevado actúa como puente directo hacia la ansiedad severa y consolida un estado de riesgo depresivo alto.")
st.write("- **Efecto acumulativo en la salud mental:** En conjunto, el aumento de horas en redes sociales desplaza horas de sueño y reduce el rendimiento académico; esa combinación eleva simultáneamente el estrés y la ansiedad por encima de niveles críticos, desembocando en un riesgo alto de depresión.")

# ---------- DATOS ----------
st.subheader("Base de datos")

try:
    df = pd.read_csv(ruta)
    st.dataframe(df, use_container_width=True)
except Exception as e:
    st.error(f"No se pudo cargar el archivo: {e}")
