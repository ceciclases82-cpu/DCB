
from __future__ import annotations

from pathlib import Path
import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

BASE_DIR = Path(__file__).resolve().parent
BASE_FILE = BASE_DIR / "Base.xlsx"
TP_FILE = BASE_DIR / "TP.docx"

st.set_page_config(
    page_title="Dinero, precios y actividad económica | DCB-UNS",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

INTRO = "Dispositivo interactivo desarrollado por la cátedra de DCB-UNS para explorar la evidencia empírica argentina y responder el TP"
SUBINTRO = "El dispositivo permite examinar relaciones entre inflación, agregados monetarios, tasa de interés, tipo de cambio y actividad económica utilizando distintas frecuencias y rezagos."

GUIDE_ITEMS = [
    "Leer primero el diccionario para identificar con precisión qué representa cada variable, cómo fue construida y en qué frecuencia está medida.",
    "Explorar luego una relación por vez: observar la serie temporal, el gráfico de dispersión y los rezagos antes de formular conclusiones.",
    "Comparar siempre corto y largo plazo. Un vínculo débil en frecuencia mensual puede fortalecerse al pasar a la frecuencia interanual, o no hacerlo.",
    "No inferir conclusiones utilizando sólo una relación o variable. Contrastar agregados monetarios, tasa de interés, tipo de cambio y actividad real.",
    "Interpretar conjuntamente correlación, pendiente, R², cantidad de observaciones y cambios en la muestra. Ningún indicador aislado constituye una prueba suficiente.",
    "Evaluar si la evidencia es compatible con neutralidad o no neutralidad del dinero distinguiendo entre variables nominales y reales, corto y largo plazo, y contemporaneidad frente a rezagos.",
]

RELATION_GROUPS = {
    "Variables nominales | Corto plazo (mensual)": ["m0", "m1", "m2", "tcn", "interes"],
    "Variables nominales | Largo plazo (interanual)": ["m0", "m1", "m2", "tcn", "interes"],
    "Actividad económica | Corto plazo (trimestral)": ["pbi", "m0", "m1", "m2"],
    "Actividad económica | Largo plazo (trimestral interanual)": ["pbi", "m0", "m1", "m2"],
}

SHEET_BY_GROUP = {
    "Variables nominales | Corto plazo (mensual)": "mensual",
    "Variables nominales | Largo plazo (interanual)": "interanual",
    "Actividad económica | Corto plazo (trimestral)": "trimestral_cp",
    "Actividad económica | Largo plazo (trimestral interanual)": "trimestral_lp",
}

DISPLAY_NAMES = {
    "inflacion": "Inflación",
    "m0": "M0",
    "m1": "M1",
    "m2": "M2",
    "tcn": "Tipo de cambio nominal",
    "interes": "Tasa de interés nominal anual",
    "emae": "EMAE",
    "ipc": "IPC nivel general",
    "pbi": "PBI real",
}

PANDEMIC_START = pd.Timestamp("2020-03-01")
PANDEMIC_END = pd.Timestamp("2020-12-31")
POST_PANDEMIC_START = pd.Timestamp("2021-01-01")

TP_STRUCTURE = [
    {"kind": "section_major", "title": "0. ANÁLISIS DE LOS DATOS"},
    {"kind": "text", "text": "Analizaremos el mismo período de tiempo (2017-2013), con datos en dos frecuencias distintas: mensual e interanual mes a mes."},
    {"kind": "question", "id": "", "text": "¿Por qué creés que usamos la frecuencia mensual para analizar el corto plazo y la interanual para analizar el largo plazo? ¿Qué implicancias tiene esto en la interpretación de los resultados?"},

    {"kind": "section_major", "title": "1. INFLACIÓN VS. AGREGADOS MONETARIOS."},
    {"kind": "question", "id": "1.1.", "text": "Resultados esperados. De acuerdo a la teoría de la neutralidad del dinero, ¿qué relación sería esperable hallar entre la inflación y los agregados monetarios a nivel gráfico, tanto en la frecuencia mensual como en la interanual?"},
    {"kind": "question", "id": "1.2.", "text": "¿Cómo evolucionó la relación entre la inflación y los agregados (su variación porcentual) en cada frecuencia?"},
    {"kind": "question", "id": "1.3.", "text": "Gráficos. ¿Los agregados monetarios correlacionan con la inflación de la forma que prevé la teoría cuantitativa? ¿Qué agregado es el que más fuertemente correlaciona con la inflación? ¿Puede ensayarse a priori una hipótesis sobre por qué este agregado sería el más relevante de los tres en cada frecuencia?"},
    {"kind": "question", "id": "1.4.", "text": "Rezagos. Observá lo que ocurre con los rezagos en ambas frecuencias. ¿Son relevantes para explicar la inflación?"},
    {"kind": "question", "id": "1.5.", "text": "Correlaciones. En la pestaña de correlaciones, se muestra un heatmap de correlaciones de Pearson simples entre la inflación y los agregados (M0, M1 y M2) y sus valores rezagados, para ambas frecuencias. ¿Coincide el análisis gráfico previo con las correlaciones calculadas? ¿Cuál es el agregado más persistente en su impacto sobre la inflación, y cuál es el que pierde correlación más rápidamente?"},

    {"kind": "subsection", "title": "INFLACIÓN Y TASA DE INTERÉS"},
    {"kind": "question", "id": "2.1.", "text": "Resultados esperados. La ecuación de Fisher sostiene que la inflación es igual a la tasa de interés real (de equilibrio) más la inflación esperada (que en ausencia de incertidumbre, es igual a la inflación efectiva). Si se aplica la lógica de la teoría cuantitativa (es decir, de la neutralidad del dinero en el corto plazo) a la ecuación de Fisher ¿qué relación se espera entre la inflación y la tasa de interés, en el corto y en el largo plazo plazo?"},
    {"kind": "question", "id": "2.2.", "text": "¿Qué relación se observa gráficamente entre la inflación y la tasa de interés en ambas frecuencias? ¿La recta de regresión (tna en función de la inflación) está por encima o por debajo de la línea de 45° en cada frecuencia? ¿Qué significa esto en términos de la reacción de la política monetaria (a través de movimientos en la tasa de interés)?"},
    {"kind": "question", "id": "2.3.", "text": "Rezagos de la tasa de interés. Revisá el gráfico de la inflación vs. la tasa de interés rezagada en ambas frecuencias, e indicá cuántos meses se mantiene el impacto de la tasa de interés sobre la inflación."},
    {"kind": "question", "id": "2.4.", "text": "Correlaciones. Usá el heatmap para comparar el análisis gráfico con el cálculo de las correlaciones de Pearson. Coinciden?"},

    {"kind": "subsection", "title": "INFLACIÓN Y TIPO DE CAMBIO NOMINAL"},
    {"kind": "question", "id": "3.1.", "text": "Resultados esperados. La teoría de la neutralidad del dinero fue originalmente desarrollada para una economía cerrada. No obstante, puede extenderse el razonamiento a una economía abierta. En este contexto ¿qué relación teórica se esperaría en el corto y en el largo plazo entre la inflación y el tipo de cambio nominal (TCN)?"},
    {"kind": "question", "id": "3.2.", "text": "Gráficos. ¿Qué se observa gráficamente en la relación entre inflación y variación del TCN, en ambas frecuencias? ¿Qué implica la diferencia entre los coeficientes y el R2 de cada regresión?"},
    {"kind": "question", "id": "3.3.", "text": "Rezagos. Revisá el gráfico de la inflación vs. el TCN rezagado, e indicá cuántos meses se mantiene el impacto de las variaciones del TCN sobre la inflación."},
    {"kind": "question", "id": "3.4.", "text": "Correlaciones. Usá el heatmap para comparar el análisis gráfico con el cálculo de las correlaciones de Pearson. Coinciden?"},

    {"kind": "section_major", "title": "2. INFLACIÓN, AGREGADOS Y ACTIVIDAD ECONÓMICA"},
    {"kind": "text", "text": "En general, la hipótesis de neutralidad del dinero se verifica como lo hicimos en análisis anterior: a partir del testeo de la relación entre inflación y variables nominales. Pero también es posible (y teóricamente válido) hacerlo a partir de la relación entre variables nominales y reales."},
    {"kind": "question", "id": "4.1.", "text": "Resultados esperados. ¿Qué relación esperaría encontrar (de acuerdo a la teoría) entre la inflación y el crecimiento real? ¿Y con los agregados?"},
    {"kind": "question", "id": "4.2.", "text": "Gráficos. ¿Qué se observa gráficamente en la relación entre inflación y variación del pbi trimestral en frecuencia inter-trimestral e interanual? ¿Qué ocurre si elimina de la muestra el período de pandemia?"},
    {"kind": "question", "id": "4.3.", "text": "Rezagos. Revisá los gráficos de la inflación vs. el crecimiento del pbi trimestral. Observá si existen rezagos en el impacto de la relación, en ambas frecuencias."},
    {"kind": "question", "id": "4.4.", "text": "Correlaciones. Usá el heatmap para comparar el análisis gráfico con el cálculo de las correlaciones de Pearson. Coinciden?"},
    {"kind": "question", "id": "4.5.", "text": "¿Qué puede concluir acerca de las relaciones entre inflación, agregados y crecimiento real en Argentina?"},
]


@st.cache_data(show_spinner=False)
def load_data() -> dict[str, pd.DataFrame]:
    book = pd.read_excel(BASE_FILE, sheet_name=None)
    cleaned: dict[str, pd.DataFrame] = {}
    for name, df in book.items():
        df = df.copy()
        df.columns = [str(c).strip().lower() if c is not None else f"col_{i}" for i, c in enumerate(df.columns)]
        if "fecha" in df.columns:
            df["fecha"] = pd.to_datetime(df["fecha"], errors="coerce")
        cleaned[name.lower()] = df
    return cleaned


def inject_css() -> None:
    st.markdown(
        """
        <style>
        .block-container {padding-top: 2rem; padding-bottom: 2rem; max-width: 1200px;}
        html, body, [class*="css"] {font-size: 17px; color: #24364b;}
        p, li, div {line-height: 1.5;}
        [data-testid="stSidebar"] {background: linear-gradient(180deg,#f4f7fb 0%, #e8eff8 100%);}        
        .hero {
            background: linear-gradient(135deg, #005b96 0%, #0a6bb8 58%, #3a8fd8 100%);
            color: white;
            padding: 1.7rem 1.8rem 1.4rem 1.8rem;
            border-radius: 18px;
            box-shadow: 0 18px 40px rgba(0,71,123,0.18);
            margin-bottom: 1.25rem;
        }
        .hero h1 {
            font-size: 2.22rem;
            line-height: 1.18;
            margin: 0 0 .5rem 0;
            font-weight: 700;
            letter-spacing: -0.01em;
        }
        .hero p {margin: .15rem 0; font-size: 1.08rem; opacity: 0.98;}
        .section-card {
            background: #ffffff;
            border: 1px solid #e7edf5;
            border-radius: 16px;
            padding: 1.1rem 1.15rem;
            box-shadow: 0 8px 22px rgba(31,51,73,0.06);
            margin-bottom: 1rem;
        }
        .section-title {
            font-size: 1.28rem;
            font-weight: 700;
            color: #0f5f9a;
            margin-bottom: .35rem;
        }
        .section-caption {
            color: #4a5f76;
            font-size: 1.02rem;
            margin-bottom: .25rem;
        }
        .guide-item {
            background: #fbfcfe;
            border-left: 4px solid #0a6bb8;
            border-radius: 10px;
            padding: .88rem 1rem;
            margin-bottom: .55rem;
        }
        .question-card {
            background: #ffffff;
            border: 1px solid #e7edf5;
            border-radius: 14px;
            padding: .9rem 1rem .4rem 1rem;
            margin: .65rem 0 1rem 0;
            box-shadow: none;
        }
        .question-label {
            color: #1f3350;
            font-weight: 500;
            line-height: 1.45;
            margin-bottom: .55rem;
        }
        .major-title {
            background: linear-gradient(90deg,#edf5fc 0%, #f6f9fd 100%);
            border: 1px solid #dbe6f3;
            border-radius: 14px;
            padding: .85rem 1rem;
            font-size: 1.18rem;
            font-weight: 700;
            color: #0c5f99;
            margin: 1.2rem 0 .75rem 0;
        }
        .sub-title {
            font-size: 1rem;
            font-weight: 700;
            color: #0a6bb8;
            margin: 1rem 0 .4rem 0;
            letter-spacing: .01em;
        }
        .metric-strip {
            background:#ffffff;
            border:1px solid #e7edf5;
            border-radius: 16px;
            padding:.25rem .2rem;
            box-shadow: 0 8px 22px rgba(31,51,73,0.06);
            margin-bottom:.8rem;
        }
        .dictionary-card {
            background:#fbfcfe;
            border:1px solid #e4ecf6;
            border-radius:14px;
            padding:.95rem 1rem;
            margin-bottom:.8rem;
        }
        .dictionary-card h4{margin:.1rem 0 .45rem 0;color:#0c5f99;font-size:1.1rem;}
        .dictionary-meta{color:#42576e;font-size:1rem;margin:.2rem 0;}
        .small-muted{color:#445a71;font-size:1.02rem;}

        .question-card {background: transparent; border: 0; border-radius: 0; padding: .15rem 0 .2rem 0; margin: .7rem 0 1rem 0;}
        .question-label {color: #20364e; font-weight: 500; font-size: 1.06rem; margin-bottom: .45rem;}
        .stTextArea textarea {font-size: 1rem !important; color: #24364b !important; background: #ffffff !important;}
        .stTextArea label, .stSelectbox label, .stSlider label, .stRadio label {font-size: 1rem !important; color: #24364b !important;}
        .stCaption, [data-testid="stCaptionContainer"] {color: #4b6076 !important;}
        .stAlert {font-size: 1rem !important;}
        a {color: #0a6bb8 !important;}
        </style>
        """,
        unsafe_allow_html=True,
    )


def available_lags(sheet_name: str) -> int:
    return 6 if sheet_name in {"mensual", "interanual"} else 4


def format_date_for_download(ts: pd.Timestamp, freq: str) -> str:
    if pd.isna(ts):
        return ""
    if freq.startswith("trimestral"):
        quarter = ((ts.month - 1) // 3) + 1
        return f"{ts.year}-T{quarter}"
    return ts.strftime("%Y-%m")


def subset_period(df: pd.DataFrame, mode: str) -> pd.DataFrame:
    out = df.copy()
    if mode == "Muestra completa":
        return out
    if mode == "Sin pandemia":
        mask = ~((out["fecha"] >= PANDEMIC_START) & (out["fecha"] <= PANDEMIC_END))
        return out.loc[mask]
    if mode == "Pre-pandemia":
        return out.loc[out["fecha"] < PANDEMIC_START]
    if mode == "Post-pandemia":
        return out.loc[out["fecha"] >= POST_PANDEMIC_START]
    return out


def build_relation(sheet_name: str, x_var: str, lag: int) -> tuple[pd.DataFrame, str, str]:
    data = load_data()[sheet_name].copy()
    y_var = "inflacion" if x_var != "pbi" else "pbi"
    if sheet_name in {"trimestral_cp", "trimestral_lp"} and x_var == "pbi":
        y_var = "inflacion"
    elif sheet_name in {"trimestral_cp", "trimestral_lp"} and x_var in {"m0", "m1", "m2"}:
        y_var = "pbi"
    if x_var not in data.columns or y_var not in data.columns:
        raise ValueError(f"No se encontró la variable {x_var} en la hoja {sheet_name}.")
    data["x"] = pd.to_numeric(data[x_var], errors="coerce").shift(lag)
    data["y"] = pd.to_numeric(data[y_var], errors="coerce")
    out = data[["fecha", "y", "x"]].dropna().copy()
    x_label = DISPLAY_NAMES.get(x_var, x_var)
    if lag:
        x_label = f"{x_label} rezagada"
    return out, DISPLAY_NAMES.get(y_var, y_var), x_label


def ols_stats(df: pd.DataFrame) -> dict[str, float]:
    if len(df) < 3:
        return {"corr": np.nan, "slope": np.nan, "intercept": np.nan, "r2": np.nan}
    x = df["x"].to_numpy(dtype=float)
    y = df["y"].to_numpy(dtype=float)
    slope, intercept = np.polyfit(x, y, 1)
    corr = np.corrcoef(x, y)[0, 1]
    return {"corr": corr, "slope": slope, "intercept": intercept, "r2": corr**2}


def make_time_series(df: pd.DataFrame, y_name: str, x_name: str) -> go.Figure:
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=df["fecha"], y=df["y"], mode="lines+markers", name=y_name))
    fig.add_trace(go.Scatter(x=df["fecha"], y=df["x"], mode="lines+markers", name=x_name))
    fig.update_layout(height=430, margin=dict(l=20, r=20, t=20, b=20), legend_title_text="", paper_bgcolor="white", plot_bgcolor="white")
    return fig


def make_scatter(df: pd.DataFrame, stats: dict[str, float], y_name: str, x_name: str, invert_axes: bool = False) -> go.Figure:
    x = df["y"] if invert_axes else df["x"]
    y = df["x"] if invert_axes else df["y"]
    x_lab = y_name if invert_axes else x_name
    y_lab = x_name if invert_axes else y_name
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=x, y=y, mode="markers", name="Observaciones", text=df["fecha"].dt.strftime("%Y-%m"), hovertemplate="%{text}<br>X=%{x:.2f}<br>Y=%{y:.2f}<extra></extra>"))
    if len(df) >= 3 and not np.isnan(stats["slope"]):
        line_x = np.linspace(float(x.min()), float(x.max()), 100)
        if invert_axes:
            line_y = (line_x - stats["intercept"]) / stats["slope"] if abs(stats["slope"]) > 1e-12 else np.full_like(line_x, np.nan)
        else:
            line_y = stats["intercept"] + stats["slope"] * line_x
        fig.add_trace(go.Scatter(x=line_x, y=line_y, mode="lines", name="Recta de regresión"))
    lower = float(min(x.min(), y.min()))
    upper = float(max(x.max(), y.max()))
    fig.add_trace(go.Scatter(x=[lower, upper], y=[lower, upper], mode="lines", name="Línea de 45°", line=dict(dash="dash")))
    fig.update_layout(height=430, margin=dict(l=20, r=20, t=20, b=20), xaxis_title=x_lab, yaxis_title=y_lab, legend_title_text="", paper_bgcolor="white", plot_bgcolor="white")
    return fig


def build_heatmap_table(sheet_name: str, variables: list[str], sample_mode: str) -> pd.DataFrame:
    rows = []
    max_lag = available_lags(sheet_name)
    for var in variables:
        row = {"variable": DISPLAY_NAMES[var]}
        for lag in range(max_lag + 1):
            df, _, _ = build_relation(sheet_name, var, lag)
            df = subset_period(df, sample_mode)
            row[f"lag_{lag}"] = ols_stats(df)["corr"]
        rows.append(row)
    return pd.DataFrame(rows)


def make_heatmap_figure(table: pd.DataFrame) -> go.Figure:
    lag_cols = [c for c in table.columns if c.startswith("lag_")]
    z = table[lag_cols].to_numpy(dtype=float)
    x_labels = [c.replace("lag_", "Rezago ") for c in lag_cols]
    y_labels = table["variable"].tolist()
    text = [["—" if pd.isna(v) else f"{v:.2f}" for v in row] for row in z]
    fig = go.Figure(data=go.Heatmap(z=z, x=x_labels, y=y_labels, text=text, texttemplate="%{text}", zmin=-1, zmax=1, hovertemplate="%{y}<br>%{x}<br>Correlación = %{z:.2f}<extra></extra>"))
    fig.update_layout(height=420, margin=dict(l=20, r=20, t=20, b=20), paper_bgcolor="white", plot_bgcolor="white")
    return fig


def metric_text(value: float) -> str:
    return "—" if pd.isna(value) else f"{value:.2f}"


def render_header() -> None:
    st.markdown(
        f"""
        <div class="hero">
            <h1>{INTRO}</h1>
            <p>{SUBINTRO}</p>
            <p>Se recomienda comenzar por la guía de uso y el diccionario antes de pasar a la exploración empírica.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_section_intro(title: str, caption: str | None = None) -> None:
    body = f'<div class="section-card"><div class="section-title">{title}</div>'
    if caption:
        body += f'<div class="section-caption">{caption}</div>'
    body += '</div>'
    st.markdown(body, unsafe_allow_html=True)


def render_dictionary() -> None:
    render_section_intro("Diccionario", "Definiciones operativas de las variables, sus frecuencias y acceso directo a las fuentes originales.")
    dic = load_data()["diccionario"].copy()
    for _, row in dic.iterrows():
        variable = str(row.get("variable", "")).strip()
        definicion = str(row.get("definicion", row.get("descripcion", ""))).strip()
        if variable.lower() == "m2" and definicion.lower() == "variación porcentual de m1":
            definicion = "variación porcentual de M2"
        frecuencia = str(row.get("frecuencia", "")).strip()
        fuente = str(row.get("fuente", "")).strip()
        fuente_md = f'<a href="{fuente}" target="_blank">Abrir fuente</a>' if fuente.startswith("http") else fuente
        st.markdown(
            f"""
            <div class="dictionary-card">
                <h4>{variable.upper()}</h4>
                <div>{definicion}</div>
                <div class="dictionary-meta"><strong>Frecuencia:</strong> {frecuencia}</div>
                <div class="dictionary-meta"><strong>Fuente:</strong> {fuente_md}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )


def render_guide() -> None:
    render_section_intro("Guía para utilizar este dispositivo", "Sugerencias de trabajo para recorrer el material y construir interpretaciones consistentes.")
    for i, item in enumerate(GUIDE_ITEMS, start=1):
        st.markdown(f'<div class="guide-item"><strong>{i}.</strong> {item}</div>', unsafe_allow_html=True)


def render_explore() -> None:
    render_section_intro("Explorar relaciones", "Seleccione un bloque, una variable y un rezago. El dispositivo ajusta automáticamente la muestra válida para cada comparación.")
    c1, c2, c3 = st.columns([1.55, 1.1, 1.0])
    with c1:
        group = st.selectbox("Bloque y frecuencia", list(RELATION_GROUPS.keys()))
    sheet_name = SHEET_BY_GROUP[group]
    with c2:
        variable = st.selectbox("Variable explicativa", RELATION_GROUPS[group], format_func=lambda x: DISPLAY_NAMES[x])
    with c3:
        sample_mode = st.selectbox("Muestra", ["Muestra completa", "Sin pandemia", "Pre-pandemia", "Post-pandemia"])

    chart_placeholder = st.container()
    lag = st.select_slider(
        "Rezago",
        options=list(range(available_lags(sheet_name) + 1)),
        value=0,
        help="Seleccione el rezago de a un período por vez.",
    )

    df, y_name, x_name = build_relation(sheet_name, variable, lag)
    df = subset_period(df, sample_mode)
    stats = ols_stats(df)
    invert_axes = variable == "interes"

    st.markdown('<div class="metric-strip">', unsafe_allow_html=True)
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Observaciones", len(df))
    m2.metric("Correlación de Pearson", metric_text(stats["corr"]))
    m3.metric("Pendiente", metric_text(stats["slope"]))
    m4.metric("R²", metric_text(stats["r2"]))
    st.markdown('</div>', unsafe_allow_html=True)

    with chart_placeholder:
        tab1, tab2 = st.tabs(["Serie temporal", "Dispersión"])
        with tab1:
            st.plotly_chart(make_time_series(df, y_name, x_name), use_container_width=True)
            st.caption("La lectura temporal permite identificar sincronías, rezagos, quiebres de régimen y diferencias entre períodos.")
        with tab2:
            st.plotly_chart(make_scatter(df, stats, y_name, x_name, invert_axes=invert_axes), use_container_width=True)
            if invert_axes:
                st.caption("En la tasa de interés se invierten los ejes para respetar la lógica del TP: tasa en el eje vertical e inflación en el eje horizontal.")
            else:
                st.caption("La línea de 45° es una referencia visual. La interpretación debe complementarse con la pendiente, el R² y el contexto económico.")

    st.info("Sugerencia de lectura: comparar primero el comportamiento visual de la relación, luego examinar correlación y R², y recién después formular una conclusión teórica.")

    out = df.copy()
    out.insert(0, "fecha_descarga", [format_date_for_download(x, sheet_name) for x in out["fecha"]])
    csv = out.drop(columns=["fecha"]).rename(columns={"fecha_descarga": "fecha", "y": y_name, "x": x_name}).to_csv(index=False).encode("utf-8-sig")
    st.download_button("Descargar la muestra utilizada en esta vista (CSV)", data=csv, file_name=f"{sheet_name}_{variable}_lag{lag}.csv", mime="text/csv")


def render_correlations() -> None:
    render_section_intro("Correlaciones y rezagos", "Mapa sintético de correlaciones simples por variable y rezago para complementar la lectura gráfica.")
    c1, c2 = st.columns([1.5, 1])
    with c1:
        group = st.selectbox("Seleccionar bloque", list(RELATION_GROUPS.keys()), key="corr_group")
    with c2:
        sample_mode = st.selectbox("Muestra", ["Muestra completa", "Sin pandemia", "Pre-pandemia", "Post-pandemia"], key="corr_sample")
    sheet_name = SHEET_BY_GROUP[group]
    table = build_heatmap_table(sheet_name, RELATION_GROUPS[group], sample_mode)
    st.plotly_chart(make_heatmap_figure(table), use_container_width=True)
    st.caption("Las correlaciones simples no prueban causalidad. Su utilidad consiste en complementar la evidencia visual y ayudar a comparar persistencia por rezagos.")
    show = table.copy()
    for col in show.columns[1:]:
        show[col] = show[col].map(metric_text)
    st.dataframe(show, use_container_width=True, hide_index=True)


def render_practical() -> None:
    render_section_intro("Trabajo práctico", "Utilizá las cajas de texto para registrar tus respuestas y descargar un borrador de trabajo. Tené en cuenta que NO SE GRABAN para una siguiente sesión (tenés que completar todas y luego descargarlas).")
    response_bundle = []
    for item in TP_STRUCTURE:
        kind = item["kind"]
        if kind == "section_major":
            st.markdown(f'<div class="major-title">{item["title"]}</div>', unsafe_allow_html=True)
        elif kind == "subsection":
            st.markdown(f'<div class="sub-title">{item["title"]}</div>', unsafe_allow_html=True)
        elif kind == "text":
            st.markdown(f'<div class="small-muted">{item["text"]}</div>', unsafe_allow_html=True)
        elif kind == "question":
            label = f'{item["id"]} {item["text"]}'.strip()
            st.markdown('<div class="question-card">', unsafe_allow_html=True)
            st.markdown(f'<div class="question-label">{label}</div>', unsafe_allow_html=True)
            safe_id = item['id'].replace('.', '_') if item['id'] else f"sin_num_{abs(hash(item['text'])) % 10_000_000}"
            value = st.text_area(
                "Tu respuesta",
                key=f"resp_{safe_id}",
                height=130,
                placeholder="Tu respuesta",
                label_visibility="collapsed",
            )
            st.markdown('</div>', unsafe_allow_html=True)
            response_bundle.append({"pregunta": label, "respuesta": value})
    if response_bundle:
        compiled = []
        for item in response_bundle:
            compiled.append(item["pregunta"])
            compiled.append(item["respuesta"] if item["respuesta"].strip() else "[Sin respuesta]")
            compiled.append("")
        st.download_button("Descargar respuestas provisorias (.txt)", data=("\n".join(compiled)).encode("utf-8-sig"), file_name="respuestas_tp_dcb_uns.txt", mime="text/plain")
        with open(TP_FILE, "rb") as f:
            st.download_button("Descargar TP original (.docx)", data=f.read(), file_name="TP.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")


def main() -> None:
    inject_css()
    render_header()
    with st.sidebar:
        st.markdown("### Navegación")
        page = st.radio(
            "Ir a",
            [
                "Guía para utilizar este dispositivo",
                "Diccionario",
                "Explorar relaciones",
                "Correlaciones y rezagos",
                "Trabajo práctico",
            ],
        )
        st.markdown("---")
        st.markdown("**Frecuencias disponibles**")
        st.markdown('<span style="color:#42576e;font-size:1rem;">Mensual · Interanual · Trimestral</span>', unsafe_allow_html=True)
        st.markdown("---")
        st.caption("Cátedra de Dinero, Crédito y Bancos · UNS")

    if page == "Guía para utilizar este dispositivo":
        render_guide()
    elif page == "Diccionario":
        render_dictionary()
    elif page == "Explorar relaciones":
        render_explore()
    elif page == "Correlaciones y rezagos":
        render_correlations()
    elif page == "Trabajo práctico":
        render_practical()


if __name__ == "__main__":
    main()
