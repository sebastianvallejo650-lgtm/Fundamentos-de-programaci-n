import streamlit as st
import pandas as pd

ruta = "Estudiantes_Matriculados_en_Programas_Académicos_-_Institución_Universitaria_Colegio_Mayor_de_Antioquia_20261126.csv"

df = pd.read_csv(ruta)

st.title("Dashboard de Estudiantes Matriculados")

st.write("Datos utilizando Streamlit y pandas.")
st.dataframe(df.head())

COL = "PROGRAMA CONSECUTIVO"   # columna del filtro principal
EXCLUIR = {"MUNICIPIO"}        # categorías que no se usan como filtro ni gráfico
MAX_CAT = 50                   # más valores únicos que esto -> sin filtro/gráfico de categoría
TOP = 15                       # barras máximas por gráfico
TITULO = "Explorador de programas"

# Marca (encabezado, bordes, pestañas, encabezado del Excel)
AZUL, VERDE = "#2F4A63", "#637545"
# Gráficos: tonos pensados para verse bien en tema claro y oscuro
BARRA, DESTACADO = "#4F7CAC", "#E8A33D"   # azul acero + ámbar (máximo contraste entre sí)
GRIS, PASTEL = "#718096", "#C5CDD5"       # textos secundarios y "Otros"

TEXTOS = {}  # opcional: tu propio texto por categoría, p. ej. {"ESTADO": "Mi texto"}
FRASES = [   # textos cortos; se elige uno al azar por categoría
    "Esta vista resume cómo se distribuyen los registros según {cat}. Hoy predomina «{top}» con {n} registros ({pct} del total filtrado).",
    "{cat}: se observan {k} valores distintos y el más frecuente es «{top}», con {pct} de los registros.",
    "Panorama por {cat}. «{top}» lidera con {n} registros, de un total de {total} en la selección actual.",
    "Lectura rápida de {cat}: «{top}» concentra el {pct} de los registros que cumplen los filtros.",
]

df = df.rename(columns=lambda c: str(c).strip())


# ───────────────────────── Utilidades de datos ─────────────────────────
def texto(s):
    """Serie como texto limpio, con nulos visibles."""
    return s.astype("string").str.strip().fillna("(Sin valor)")


def ordenar(valores):
    """Orden natural con pandas: 'PROG 2' antes de 'PROG 10'."""
    s = pd.Series(list(valores), dtype="string")
    n = pd.to_numeric(s.str.extract(r"(\d+)")[0], errors="coerce")
    orden = pd.DataFrame({"n": n, "t": s.str.lower()}).sort_values(["n", "t"], na_position="last")
    return s.loc[orden.index].tolist()


def es_fecha(s):
    return pd.api.types.is_datetime64_any_dtype(s)


def es_rango(s):
    """Fechas y números con muchos valores se filtran por rango."""
    if es_fecha(s):
        return True
    return pd.api.types.is_numeric_dtype(s) and not pd.api.types.is_bool_dtype(s) and s.nunique() > MAX_CAT


@st.cache_data(show_spinner="Preparando datos…")
def preparar(d):
    """Se calcula una sola vez: columnas útiles, textos limpios e índice de búsqueda."""
    utiles = [c for c in d.columns if c.upper() not in EXCLUIR and d[c].nunique(dropna=False) > 1]
    rangos = [c for c in utiles if c != COL and es_rango(d[c])]
    cats = [COL] + [c for c in utiles if c != COL and c not in rangos and d[c].nunique() <= MAX_CAT]
    T = d[cats].apply(texto)
    idx = pd.Series("", index=d.index, dtype="string")
    for c in d.columns:
        idx = idx + " " + d[c].astype("string").fillna("")
    return cats, rangos, T, idx.str.lower()


@st.cache_data
def a_csv(d):
    return d.to_csv(index=False).encode("utf-8-sig")  # abre bien en Excel


@st.cache_data(show_spinner="Generando Excel…")
def a_excel(d):
    """DataFrame -> .xlsx con encabezado azul, panel fijo y columnas ajustadas."""
    buf = pd.io.common.BytesIO()  # buffer en memoria que ya trae pandas
    try:
        objeto = d.style.apply_index(
            lambda s: [f"background-color: {AZUL}; color: #FFFFFF; font-weight: bold"] * len(s), axis=1
        )
    except ImportError:
        objeto = d
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        objeto.to_excel(w, index=False, sheet_name="Datos")
        ws = w.sheets["Datos"]
        ws.freeze_panes = "A2"
        for i, c in enumerate(d.columns, start=1):
            mayor = d[c].astype(str).str.len().max()
            ancho = min(max(len(str(c)), 0 if pd.isna(mayor) else int(mayor)) + 3, 50)
            ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = ancho
    return buf.getvalue()


# ───────────────────────── Gráficos (Vega-Lite, sin librerías extra) ─────────────────────────
def rgba(h, a):
    """'#RRGGBB' + opacidad -> 'rgba(r,g,b,a)'."""
    return f"rgba({int(h[1:3], 16)},{int(h[3:5], 16)},{int(h[5:7], 16)},{a})"


def mezcla(a, b, t):
    """Color intermedio entre dos hex (t de 0 a 1)."""
    ca = [int(a[i:i + 2], 16) for i in (1, 3, 5)]
    cb = [int(b[i:i + 2], 16) for i in (1, 3, 5)]
    return "#%02X%02X%02X" % tuple(round(x + (y - x) * t) for x, y in zip(ca, cb))


def barras(vc):
    d = vc.head(TOP).rename_axis("valor").reset_index(name="registros")
    d["valor"] = d["valor"].astype(str)
    d["registros"] = d["registros"].astype("int64")
    d["pct"] = d["registros"] / vc.sum()
    d["etiqueta"] = d["registros"].map("{:,}".format) + "  ·  " + d["pct"].map("{:.1%}".format)
    d["destacado"] = ["Principal"] + ["Otros"] * (len(d) - 1)
    spec = {
        "width": "container",
        "height": {"step": 32},
        "encoding": {
            "y": {"field": "valor", "type": "nominal", "sort": "-x",
                  "axis": {"title": None, "domain": False, "ticks": False,
                           "labelLimit": 280, "labelPadding": 8, "labelFontSize": 12}},
            "x": {"field": "registros", "type": "quantitative",
                  "scale": {"domain": [0, float(d["registros"].max()) * 1.25]},
                  "axis": {"title": None, "domain": False, "ticks": False, "tickCount": 4,
                           "format": ",d", "labelFontSize": 11,
                           "gridColor": "rgba(136,136,136,0.2)", "gridDash": [3, 3]}},
        },
        "layer": [
            {"mark": {"type": "bar", "cornerRadiusEnd": 5, "height": {"band": 0.68}},
             "encoding": {
                 "color": {"field": "destacado", "type": "nominal", "legend": None,
                           "scale": {"domain": ["Principal", "Otros"], "range": [DESTACADO, BARRA]}},
                 "tooltip": [{"field": "valor", "title": "Valor"},
                             {"field": "registros", "title": "Registros", "format": ","},
                             {"field": "pct", "title": "% del total", "format": ".1%"}]}},
            {"mark": {"type": "text", "align": "left", "dx": 7, "fontSize": 11,
                      "fontWeight": 600, "color": GRIS},
             "encoding": {"text": {"field": "etiqueta", "type": "nominal"}}},
        ],
        "config": {"view": {"stroke": None}},
    }
    return d, spec


def dona(vc):
    """Top 5 + 'Otros': el líder en ámbar y el resto en degradado de azules."""
    top = vc.head(5).rename_axis("valor").reset_index(name="registros")
    top["valor"] = top["valor"].astype(str)
    top["registros"] = top["registros"].astype("int64")
    resto = int(vc.iloc[5:].sum())
    colores = [DESTACADO] + [mezcla("#3C6490", "#A8C0D8", i / max(len(top) - 2, 1)) for i in range(len(top) - 1)]
    if resto:
        top = pd.concat([top, pd.DataFrame({"valor": ["Otros"], "registros": [resto]})], ignore_index=True)
        colores.append(PASTEL)
    top["pct"] = top["registros"] / vc.sum()
    top["orden"] = range(len(top))
    spec = {
        "width": "container",
        "height": 230,
        "layer": [
            {"mark": {"type": "arc", "innerRadius": 68, "outerRadius": 104, "cornerRadius": 4, "padAngle": 0.02},
             "encoding": {
                 "theta": {"field": "registros", "type": "quantitative", "stack": True},
                 "order": {"field": "orden", "type": "quantitative"},
                 "color": {"field": "valor", "type": "nominal",
                           "scale": {"domain": top["valor"].tolist(), "range": colores},
                           "legend": {"orient": "bottom", "title": None, "columns": 2,
                                      "symbolType": "circle", "labelLimit": 130}},
                 "tooltip": [{"field": "valor", "title": "Valor"},
                             {"field": "registros", "title": "Registros", "format": ","},
                             {"field": "pct", "title": "% del total", "format": ".1%"}]}},
            {"mark": {"type": "text", "fontSize": 26, "fontWeight": 700, "color": BARRA, "dy": -6},
             "encoding": {"text": {"value": f"{top['pct'].iloc[0]:.0%}"}}},
            {"mark": {"type": "text", "fontSize": 11, "color": GRIS, "dy": 16},
             "encoding": {"text": {"value": "valor líder"}}},
        ],
        "config": {"view": {"stroke": None}},
    }
    return top, spec


def tendencia(fechas):
    """Registros por mes (rellena meses sin datos con 0)."""
    s = fechas.dropna()
    if s.empty:
        return None, None
    mes = s.dt.to_period("M").dt.to_timestamp()
    d = mes.groupby(mes).size().asfreq("MS", fill_value=0).rename_axis("fecha").reset_index(name="registros")
    if len(d) < 2:
        return None, None
    d["registros"] = d["registros"].astype("int64")
    capas = [{
        "mark": {"type": "area", "interpolate": "monotone",
                 "line": {"color": BARRA, "strokeWidth": 2.5},
                 "color": {"x1": 1, "y1": 1, "x2": 1, "y2": 0, "gradient": "linear",
                           "stops": [{"offset": 0, "color": rgba(BARRA, 0)},
                                     {"offset": 1, "color": rgba(BARRA, 0.45)}]}}}]
    if len(d) <= 36:
        capas.append({"mark": {"type": "point", "filled": True, "size": 55, "color": DESTACADO, "opacity": 1},
                      "encoding": {"tooltip": [
                          {"field": "fecha", "type": "temporal", "title": "Mes", "format": "%m/%Y"},
                          {"field": "registros", "title": "Registros", "format": ","}]}})
    spec = {
        "width": "container",
        "height": 260,
        "encoding": {
            "x": {"field": "fecha", "type": "temporal",
                  "axis": {"title": None, "format": "%m/%Y", "grid": False, "domain": False,
                           "ticks": False, "labelFontSize": 11}},
            "y": {"field": "registros", "type": "quantitative",
                  "axis": {"title": None, "domain": False, "ticks": False, "tickCount": 4, "format": ",d",
                           "labelFontSize": 11, "gridColor": "rgba(136,136,136,0.2)", "gridDash": [3, 3]}},
        },
        "layer": capas,
        "config": {"view": {"stroke": None}},
    }
    return d, spec


def nota(c, vc):
    """Texto corto de la categoría: el tuyo si está en TEXTOS; si no, uno al azar (fijo durante la sesión)."""
    if c in TEXTOS:
        return TEXTOS[c]
    clave = f"t_{c}"
    if clave not in st.session_state:
        st.session_state[clave] = int(pd.Series(range(len(FRASES))).sample(1).iloc[0])
    n, total = int(vc.iloc[0]), int(vc.sum())
    return FRASES[st.session_state[clave]].format(
        cat=c.title(), top=vc.index[0], n=f"{n:,}", pct=f"{n / total:.0%}", k=len(vc), total=f"{total:,}"
    )


def reiniciar():
    for k in [k for k in st.session_state if k.startswith("f_")]:
        del st.session_state[k]


# ───────────────────────── Estilo ─────────────────────────
st.markdown(
    f"""<style>
    .block-container {{padding-top: 2rem;}}
    footer {{visibility: hidden;}}
    .hero {{background: linear-gradient(120deg, {AZUL}, {VERDE}); color: #fff;
        padding: 1.3rem 1.6rem; border-radius: 14px; margin-bottom: 1rem;}}
    .hero-t {{font-size: 1.7rem; font-weight: 700; line-height: 1.2;}}
    .hero-s {{opacity: .88; font-size: .95rem; margin-top: .25rem;}}
    [data-testid="stMetric"] {{border-left: 4px solid {VERDE}; padding: .6rem .9rem;
        border-radius: 8px; background: {AZUL}14;}}
    .stTabs [data-baseweb="tab-highlight"] {{background-color: {VERDE};}}
    span[data-baseweb="tag"] {{background-color: {AZUL} !important; color: #fff !important;}}
    [data-testid="stMarkdownContainer"] blockquote {{border-left: 4px solid {VERDE};}}
    </style>""",
    unsafe_allow_html=True,
)

cats, rangos, T, indice = preparar(df)
fechas = [c for c in rangos if es_fecha(df[c])]
activos = []

# ───────────────────────── Filtros ─────────────────────────
with st.sidebar:
    st.header("Filtros")
    st.button("🔄 Reiniciar filtros", on_click=reiniciar, width="stretch")

    # Búsqueda global + rangos (numéricos y fechas)
    q = st.text_input("🔎 Buscar en todo el DataFrame", key="f_busqueda").strip().lower()
    base = indice.str.contains(q, regex=False) if q else pd.Series(True, index=df.index)
    if q:
        activos.append(f"Búsqueda: “{q}”")

    if rangos:
        with st.expander("📏 Rangos de números y fechas"):
            for c in rangos:
                s, key = df[c], f"f_{c}"
                if s.dropna().empty or s.min() == s.max():
                    continue
                if es_fecha(s):
                    lo, hi = s.min().date(), s.max().date()
                    r = st.date_input(c, (lo, hi), min_value=lo, max_value=hi, key=key)
                    if len(r) == 2 and tuple(r) != (lo, hi):
                        base &= (s >= pd.Timestamp(r[0])) & (s < pd.Timestamp(r[1]) + pd.Timedelta(days=1))
                        activos.append(f"{c}: {r[0]} → {r[1]}")
                else:
                    tipo = int if pd.api.types.is_integer_dtype(s) else float
                    lo, hi = tipo(s.min()), tipo(s.max())
                    r = st.slider(c, lo, hi, (lo, hi), key=key)
                    if r != (lo, hi):
                        base &= s.between(*r)
                        activos.append(f"{c}: {r[0]:,} – {r[1]:,}")

    # ── Filtros entrelazados: las opciones de cada uno dependen de todos los demás ──
    def sin(c):
        """Máscara con todos los filtros activos excepto el de la columna c."""
        m = base.copy()
        for k in cats:
            if k != c and (sel := st.session_state.get(f"f_{k}")):
                m &= T[k].isin(sel)
        return m

    # Elimina selecciones que dejaron de ser válidas (hasta estabilizar)
    if any(st.session_state.get(f"f_{c}") for c in cats):
        for _ in range(len(cats) + 1):
            cambio = False
            for c in cats:
                validos = set(T.loc[sin(c), c].unique())
                actual = st.session_state.get(f"f_{c}", [])
                ok = [v for v in actual if v in validos]
                if ok != actual:
                    st.session_state[f"f_{c}"] = ok
                    cambio = True
            if not cambio:
                break

    for c in cats:
        cnt = T.loc[sin(c), c].value_counts()
        st.multiselect(
            c.title(),
            options=ordenar(cnt.index),
            format_func=lambda x, cnt=cnt: f"{x}  ({cnt[x]:,})",
            placeholder="Todos (sin filtrar)",
            key=f"f_{c}",
        )
        if sel := st.session_state.get(f"f_{c}"):
            activos.append(f"{c}: {', '.join(sel)}")

mascara = sin(None)  # todos los filtros combinados
df_f = df[mascara]

# ───────────────────────── Encabezado y KPIs ─────────────────────────
st.markdown(
    f"""<div class="hero"><div class="hero-t">{TITULO}</div>
    <div class="hero-s">{len(df_f):,} de {len(df):,} registros · {len(activos)} filtro(s) activo(s)</div></div>""",
    unsafe_allow_html=True,
)

if df_f.empty:
    st.warning("Ninguna fila coincide con los filtros. Prueba a quitar alguno.")
    st.stop()

lider = T.loc[mascara, COL].value_counts().index[0]
k1, k2, k3, k4 = st.columns(4)
k1.metric("Filas mostradas", f"{len(df_f):,}", f"de {len(df):,}", delta_color="off")
k2.metric("% del total", f"{len(df_f) / len(df):.1%}")
k3.metric("Programas distintos", f"{T.loc[mascara, COL].nunique():,}")
k4.metric("Programa líder", lider)

if activos:
    st.caption("**Filtros activos:** " + "  ·  ".join(activos))

# Descargas
d1, d2 = st.columns(2)
d1.download_button("⬇️ Descargar CSV", a_csv(df_f), "datos_filtrados.csv", "text/csv", width="stretch")
try:
    d2.download_button(
        "⬇️ Descargar Excel",
        a_excel(df_f),
        "datos_filtrados.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        width="stretch",
    )
except ImportError:
    d2.info("Para exportar a Excel instala el motor de pandas: `pip install openpyxl`")

# ───────────────────────── Pestañas ─────────────────────────
etiquetas = (["📈 Evolución"] if fechas else []) + [c.title() for c in cats]
pestanas = st.tabs(etiquetas)

if fechas:  # pestaña de evolución mensual (solo si hay columnas de fecha)
    with pestanas[0]:
        col_f = st.selectbox("Columna de fecha", fechas, key="t_fecha") if len(fechas) > 1 else fechas[0]
        datos, spec = tendencia(df_f[col_f])
        with st.container(border=True):
            st.markdown(f"##### Registros por mes · {col_f.title()}")
            if datos is None:
                st.info("No hay suficiente rango de fechas para mostrar la evolución.")
            else:
                st.vega_lite_chart(datos, spec)
        pestanas = pestanas[1:]

for pestana, c in zip(pestanas, cats):  # una pestaña por categoría: gráficos + texto debajo
    with pestana:
        vc = T.loc[mascara, c].value_counts()
        izq, der = st.columns([3, 2])
        with izq, st.container(border=True):
            st.markdown(f"##### {c.title()} · {len(vc)} valores")
            st.vega_lite_chart(*barras(vc))
            if len(vc) > TOP:
                st.caption(f"Se muestran los {TOP} valores más frecuentes.")
        with der, st.container(border=True):
            st.markdown("##### Participación")
            st.vega_lite_chart(*dona(vc))
        st.markdown("> " + nota(c, vc))

# La única tabla, oculta hasta que la abras
with st.expander("📋 Ver tabla de datos", expanded=False):
    st.dataframe(df_f, width="stretch", hide_index=True)