"""
Streamlit UI para la simulación de operaciones (Go Modular).

Lee `proyeccion_contratos.xlsx` como base y permite ajustar 4 parámetros
desde la web sin tocar el Excel ni el código de simulación:
  - Años de observación y warm-up
  - Crecimiento anual (%)
  - Multiplicador de λ base (escala la demanda del año actual)
  - N° de montajistas por equipo

Cómo correr:
    pip install streamlit
    streamlit run app.py
"""

import copy
from pathlib import Path

import numpy as np
import pandas as pd
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go

# Paleta única para todos los gráficos
COLOR_A      = "#3b82f6"     # azul
COLOR_B      = "#ef4444"     # rojo
COLOR_DIFF   = "#8b5cf6"     # violeta
COLOR_TAMANO = {"Chico": "#60a5fa", "Mediano": "#3b82f6", "Grande": "#1e40af"}
PLOTLY_TEMPLATE = "plotly_white"

import simular_contratos as sc
from simular_contratos import (
    TAMANOS, MESES, CONTRATISTAS, cargar_parametros,
    configurar_horizonte, sample_m2,
)
from simular_operaciones import correr_pareado


EXCEL_PATH = Path(__file__).parent / "proyeccion_contratos.xlsx"

st.set_page_config(page_title="Simulación Go Modular", layout="wide",
                   initial_sidebar_state="expanded")


# =============================================================
# Carga + simulación cacheadas
# =============================================================
@st.cache_data(show_spinner=False)
def _cargar_base(path_str: str):
    """Lee el Excel una sola vez por sesión."""
    return cargar_parametros(Path(path_str))


@st.cache_data(show_spinner=False)
def correr(horizon: int, warmup: int, growth_pct: float, lam_mult: float,
           path_str: str):
    """
    Carga la base del Excel, aplica los overrides de la UI y corre la
    simulación pareada A vs B. Cacheado por combinación de parámetros.
    """
    P = copy.deepcopy(_cargar_base(path_str))
    P["horizon_years"] = horizon
    P["warmup_years"] = warmup
    P["growth_rate"] = growth_pct / 100.0
    P["growth_active"] = growth_pct > 0
    P["growth_efectivo"] = P["growth_rate"] if P["growth_active"] else 0.0
    P["lambdas"] = P["lambdas"] * lam_mult

    configurar_horizonte(P["horizon_years"], P["warmup_years"])
    rA, rB, demanda = correr_pareado(P, P["n_sims"], P["seed"])
    return P, rA, rB, demanda


def _restore_globals(P):
    """Después de leer un resultado cacheado, restaura las dimensiones
    del horizonte en simular_contratos para que el ploteo use valores correctos."""
    configurar_horizonte(P["horizon_years"], P["warmup_years"])


def fmt_clp(x): return f"${x:,.0f}"
def pct(x, p): return float(np.percentile(x, p))


# =============================================================
# Sidebar
# =============================================================
st.sidebar.title("⚙️ Parámetros")
st.sidebar.caption("Ajusta y presiona **Correr simulación**")

horizon = st.sidebar.slider("Años de observación", 1, 15, 5)
warmup  = st.sidebar.slider("Años de warm-up", 0, 6, 2,
                            help="Años previos no contabilizados; necesarios "
                                 "para captar desmontajes heredados de contratos antiguos.")
growth_pct = st.sidebar.slider("Crecimiento anual de demanda (%)",
                                0.0, 100.0, 10.0, step=0.5)
lam_mult = st.sidebar.slider("Multiplicador λ base (año actual)",
                              0.5, 5.0, 1.0, step=0.1,
                              help="Escala la demanda actual. 1.0 = mantener λ del Excel; "
                                   "2.0 = duplicar la demanda actual.")

run_btn = st.sidebar.button("▶️ Correr simulación", type="primary", use_container_width=True)
st.sidebar.divider()
st.sidebar.caption(f"Excel: `{EXCEL_PATH.name}`\nN° iteraciones MC, seed y demás "
                   "parámetros vienen del Excel.")


# =============================================================
# Estado
# =============================================================
if "result" not in st.session_state:
    st.session_state.result = None

if run_btn:
    with st.spinner("Simulando… (puede tomar 30-60s)"):
        st.session_state.result = correr(
            horizon, warmup, growth_pct, lam_mult, str(EXCEL_PATH))

# =============================================================
# Cuerpo
# =============================================================
st.title("Simulación de operaciones — Go Modular")
st.caption("Comparación de 1 vs 2 equipos propios + contratistas")

if st.session_state.result is None:
    st.info("👈 Ajusta parámetros en el panel lateral y presiona **Correr simulación**.")
    st.stop()

P, rA, rB, demanda = st.session_state.result
_restore_globals(P)

van_proyecto = rB["npv"] - rA["npv"]

# ---------- KPIs (VAN como métrica principal) ----------
c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("VAN A (1 equipo)",    f"${rA['npv'].mean()/1e6:,.0f} M",
          help="Valor presente neto del flujo de caja (ingresos − costos), "
               "descontado a la tasa anual del Excel.")
c2.metric("VAN B (2 equipos)",   f"${rB['npv'].mean()/1e6:,.0f} M")
c3.metric("VAN_proyecto (B − A)",  f"${van_proyecto.mean()/1e6:,.0f} M",
          delta=f"P(B mejor) = {(van_proyecto > 0).mean()*100:.0f}%",
          delta_color="normal" if van_proyecto.mean() >= 0 else "inverse",
          help="VAN del proyecto incremental: agregar un 2° equipo propio "
               "(B) en lugar de quedarse con uno (A).")
c4.metric("% tratos perdidos (A)", f"{rA['pct_perdidas'].mean()*100:.1f}%")
c5.metric("% tratos perdidos (B)", f"{rB['pct_perdidas'].mean()*100:.1f}%")

st.divider()

(tab_resumen, tab_mensual, tab_crono, tab_demanda, tab_oper,
 tab_perdidas) = st.tabs(
    ["📊 Resumen VAN", "🗓 Mes a mes", "📅 Cronograma",
     "📈 Demanda", "🏗 Operaciones", "❌ Tratos perdidos"])

# ===========================================================
# TAB 1: Resumen de costos
# ===========================================================
with tab_resumen:
    st.subheader("Comparación VAN A vs B (decisión principal)")

    col_g, col_t = st.columns([1.4, 1])

    with col_g:
        fig = go.Figure()
        fig.add_trace(go.Histogram(x=rA["npv"] / 1e6, nbinsx=40,
                                    name="A: 1 equipo", marker_color=COLOR_A, opacity=0.65))
        fig.add_trace(go.Histogram(x=rB["npv"] / 1e6, nbinsx=40,
                                    name="B: 2 equipos", marker_color=COLOR_B, opacity=0.65))
        for val, color, name in [(rA["npv"].mean()/1e6, "#1e40af", "Media A"),
                                  (rB["npv"].mean()/1e6, "#991b1b", "Media B")]:
            fig.add_vline(x=val, line=dict(color=color, dash="dash", width=2),
                          annotation_text=name, annotation_position="top")
        fig.update_layout(barmode="overlay", template=PLOTLY_TEMPLATE,
                          title=f"Distribución del VAN (descontado a {P['tasa_descuento_anual']*100:.0f}%/año)",
                          xaxis_title="VAN (millones CLP)",
                          yaxis_title="Frecuencia (simulaciones)",
                          legend=dict(orientation="h", y=-0.2),
                          height=420, margin=dict(l=10, r=10, t=50, b=10))
        st.plotly_chart(fig, use_container_width=True)

    with col_t:
        p_low, p_high = P["p_low"], P["p_high"]
        st.markdown("**Cifras anualizadas** (sólo `VAN` es total descontado)")
        keys = ["ingresos_total", "costo_total", "costo_sueldos_base",
                "costo_sueldos_var", "costo_camiones_propios", "costo_contr", "npv"]
        labels = ["Ingresos (UF)", "Costo total", "  Sueldos base",
                  "  Sueldos variable", "  Camiones (Go Modular)", "  Contratistas",
                  "VAN (descontado)"]
        df = pd.DataFrame({
            "A: media":            [rA[k].mean() for k in keys],
            f"A: p{int(p_low)}":   [pct(rA[k], p_low) for k in keys],
            f"A: p{int(p_high)}":  [pct(rA[k], p_high) for k in keys],
            "B: media":            [rB[k].mean() for k in keys],
            f"B: p{int(p_low)}":   [pct(rB[k], p_low) for k in keys],
            f"B: p{int(p_high)}":  [pct(rB[k], p_high) for k in keys],
        }, index=labels)
        st.dataframe(df.style.format("${:,.0f}"), use_container_width=True)

    st.markdown(f"**VAN_proyecto (B − A)**:  "
                f"media `{fmt_clp(van_proyecto.mean())}`  ·  "
                f"p{int(P['p_low'])} `{fmt_clp(pct(van_proyecto, P['p_low']))}`  ·  "
                f"p{int(P['p_high'])} `{fmt_clp(pct(van_proyecto, P['p_high']))}`  ·  "
                f"**P(B mejor que A) = {(van_proyecto > 0).mean()*100:.1f}%**")
    st.caption(f"VAN usa tasa descuento anual = {P['tasa_descuento_anual']*100:.1f}% "
               f"(equivalente mensual {((1+P['tasa_descuento_anual'])**(1/12)-1)*100:.3f}%). "
               f"UF base = ${P['uf_base']:,.0f} CLP, crece {P['uf_growth_mensual']*100:.4f}%/mes "
               f"(≈ {((1+P['uf_growth_mensual'])**12-1)*100:.2f}%/año). "
               f"Arriendo = {P['uf_m2_mensual']} UF/m²/mes.")

    st.divider()

    # ---------- Gráfico comparativo de flujos A vs B ----------
    st.subheader("Flujo incremental B − A y VAN_proyecto acumulado")
    st.caption("**Barras** = diferencia mensual de cash flow (B − A) sin descontar: "
                "verde si B genera más cash que A ese mes, rojo si A es mejor. "
                "**Línea morada** = VAN_proyecto acumulado descontado a la tasa anual. "
                "El valor final de la línea es el VAN_proyecto total.")

    cf_A_mes = demanda["series_A"]["cash_flow"].mean(axis=0)
    cf_B_mes = demanda["series_B"]["cash_flow"].mean(axis=0)
    diff_mes_nominal = cf_B_mes - cf_A_mes
    n_meses_obs = sc.N_MESES_OBS
    month_labels = [f"A{(m // 12) + 1}-{MESES[m % 12]}" for m in range(n_meses_obs)]

    # VAN_proyecto acumulado descontado
    r_anual = P["tasa_descuento_anual"]
    r_mes = (1 + r_anual) ** (1/12) - 1
    disc = 1.0 / (1.0 + r_mes) ** np.arange(n_meses_obs)
    van_proy_acum = np.cumsum(diff_mes_nominal * disc)

    # Colores por signo de la diferencia
    bar_colors = ["#10b981" if d >= 0 else "#ef4444" for d in diff_mes_nominal]

    fig = go.Figure()
    fig.add_trace(go.Bar(name="B − A (mensual)",
                          x=month_labels, y=diff_mes_nominal / 1e6,
                          marker_color=bar_colors,
                          hovertemplate="%{x}<br>B − A = %{y:.1f} M CLP<extra></extra>"))
    fig.add_trace(go.Scatter(name="VAN_proyecto (B − A) acumulado",
                              x=month_labels, y=van_proy_acum / 1e6,
                              mode="lines+markers", yaxis="y2",
                              line=dict(color=COLOR_DIFF, width=3),
                              marker=dict(size=5),
                              hovertemplate="%{x}<br>VAN acum. = %{y:.1f} M CLP<extra></extra>"))
    # Línea horizontal en 0 para el eje izquierdo
    fig.add_hline(y=0, line=dict(color="black", width=1))
    for y in range(1, P["horizon_years"]):
        fig.add_vline(x=y*12 - 0.5, line=dict(color="gray", dash="dash", width=1))
    fig.update_layout(template=PLOTLY_TEMPLATE,
                      yaxis=dict(title="Diferencia mensual B − A (M CLP)",
                                  zeroline=True, zerolinecolor="black"),
                      yaxis2=dict(title="VAN_proyecto acumulado (M CLP)",
                                  overlaying="y", side="right",
                                  showgrid=False, color=COLOR_DIFF,
                                  zeroline=True, zerolinecolor=COLOR_DIFF),
                      height=480, margin=dict(l=10, r=10, t=10, b=10),
                      xaxis=dict(tickangle=-45, tickfont=dict(size=9)),
                      legend=dict(orientation="h", y=-0.25))
    st.plotly_chart(fig, use_container_width=True)

    # Resumen numérico debajo del chart
    n_mes_pos = int((diff_mes_nominal > 0).sum())
    n_mes_neg = int((diff_mes_nominal < 0).sum())
    total_nom = diff_mes_nominal.sum() / 1e6
    total_disc = van_proy_acum[-1] / 1e6
    st.markdown(f"**Meses donde B gana**: {n_mes_pos} · "
                f"**meses donde A gana**: {n_mes_neg}  ·  "
                f"**Suma nominal B − A** = `{total_nom:+,.1f} M CLP`  ·  "
                f"**VAN_proyecto descontado** = `{total_disc:+,.1f} M CLP`")

    # Tabla compacta
    df_diff = pd.DataFrame({
        "Mes":  month_labels,
        "CF A (M CLP)": cf_A_mes / 1e6,
        "CF B (M CLP)": cf_B_mes / 1e6,
        "B − A (M CLP)": diff_mes_nominal / 1e6,
        "VAN_proyecto acumulado (M CLP)": van_proy_acum / 1e6,
    })
    with st.expander("Ver tabla mensual de flujos comparados"):
        st.dataframe(df_diff.style.format({c: "{:,.1f}" for c in df_diff.columns if c != "Mes"}),
                     use_container_width=True, hide_index=True)

# ===========================================================
# TAB 2: Mes a mes (cash flow detallado + calendario de montajes)
# ===========================================================
with tab_mensual:
    st.subheader("Desglose mensual de ingresos y costos")

    sel = st.radio("Escenario", ["A (1 equipo)", "B (2 equipos)"],
                   horizontal=True, key="sel_mens")
    series = demanda["series_A"] if sel.startswith("A") else demanda["series_B"]
    horizon = P["horizon_years"]
    n_meses = sc.N_MESES_OBS
    month_labels = [f"A{(m // 12) + 1}-{MESES[m % 12]}" for m in range(n_meses)]

    # Promedio mensual sobre réplicas, en MILLONES CLP
    rev_m    = series["revenue"].mean(axis=0) / 1e6
    base_m   = series["sueldos_base"].mean(axis=0) / 1e6
    var_m    = series["sueldos_var"].mean(axis=0) / 1e6
    contr_m  = series["contratistas"].mean(axis=0) / 1e6
    cam_m    = series["camiones_propios"].mean(axis=0) / 1e6
    cf_m     = series["cash_flow"].mean(axis=0) / 1e6

    fig = go.Figure()
    # Ingresos (positivos)
    fig.add_trace(go.Bar(name="Ingresos", x=month_labels, y=rev_m,
                          marker_color="#10b981"))
    # Costos (negativos, stacked)
    fig.add_trace(go.Bar(name="Sueldos base", x=month_labels, y=-base_m,
                          marker_color="#1e40af"))
    fig.add_trace(go.Bar(name="Sueldos variable", x=month_labels, y=-var_m,
                          marker_color="#60a5fa"))
    fig.add_trace(go.Bar(name="Camiones Go Modular", x=month_labels, y=-cam_m,
                          marker_color="#f59e0b"))
    fig.add_trace(go.Bar(name="Contratistas", x=month_labels, y=-contr_m,
                          marker_color="#ef4444"))
    # Cash flow neto como línea
    fig.add_trace(go.Scatter(name="Cash flow neto", x=month_labels, y=cf_m,
                              mode="lines+markers", line=dict(color="black", width=2),
                              marker=dict(size=5)))
    for y in range(1, horizon):
        fig.add_vline(x=y*12 - 0.5, line=dict(color="gray", dash="dash", width=1))
    fig.update_layout(template=PLOTLY_TEMPLATE, barmode="relative",
                      yaxis_title="Millones CLP (ingresos +, costos −)",
                      height=480, margin=dict(l=10, r=10, t=10, b=10),
                      xaxis=dict(tickangle=-45, tickfont=dict(size=9)),
                      legend=dict(orientation="h", y=-0.25))
    st.plotly_chart(fig, use_container_width=True)

    # Tabla mensual
    df_m = pd.DataFrame({
        "Mes": month_labels,
        "Ingresos":       rev_m,
        "Sueldos base":   -base_m,
        "Sueldos var":    -var_m,
        "Camiones Go M.": -cam_m,
        "Contratistas":   -contr_m,
        "Cash flow":      cf_m,
    })
    with st.expander("Ver tabla mensual completa (M CLP)"):
        st.dataframe(df_m.style.format({c: "{:,.1f}" for c in df_m.columns if c != "Mes"}),
                     use_container_width=True, hide_index=True)

    st.divider()

    # ---- Costos unitarios: por proyecto y por m², SEPARADOS por tipo ----
    st.subheader("Costos unitarios por tipo de tarea (anualizado)")
    st.caption("**Equipo propio**: los sueldos base se prorratean por utilización (días "
               "ocupados / 260 días hábiles) y luego se asignan a cada tipo de tarea "
               "proporcionalmente a los días que el equipo dedicó a ese tipo. Los camiones "
               "van 100% al montaje (las mantenciones y desmontajes no requieren camión "
               "para el equipo propio). **Contratistas**: pago directo según la tarea.")

    r_sel = rA if sel.startswith("A") else rB
    util_pct = r_sel["utilizacion"].mean() * 100
    st.markdown(f"**Utilización del equipo propio**: `{util_pct:.1f}%`  "
                f"(días hábiles ocupados / 260 días hábiles del año)")

    # ---- Tabla MONTAJE ----
    st.markdown("### 🏗 Montaje")
    df_mon = pd.DataFrame({
        "Concepto": ["Tareas / año", "m² montados / año",
                      "Costo total / año", "**Costo por tarea**",
                      "**Costo por m²**"],
        "Equipo propio": [
            f"{r_sel['n_propio_montaje'].mean():.1f}",
            f"{r_sel['m2_propio_montaje'].mean():,.0f}",
            f"${r_sel['costo_propio_montaje'].mean():,.0f}",
            f"${r_sel['cptar_propio_montaje'].mean():,.0f}",
            f"${r_sel['cpm2_propio_montaje'].mean():,.0f}",
        ],
        "Contratistas": [
            f"{r_sel['n_contr_montaje'].mean():.1f}",
            f"{r_sel['m2_contr_montaje'].mean():,.0f}",
            f"${r_sel['costo_contr_montaje'].mean():,.0f}",
            f"${r_sel['cptar_contr_montaje'].mean():,.0f}",
            f"${r_sel['cpm2_contr_montaje'].mean():,.0f}",
        ],
    })
    st.dataframe(df_mon, use_container_width=True, hide_index=True)

    # ---- Tabla DESMONTAJE ----
    st.markdown("### 🚧 Desmontaje")
    df_des = pd.DataFrame({
        "Concepto": ["Tareas / año", "m² desmontados / año",
                      "Costo total / año", "**Costo por tarea**",
                      "**Costo por m²**"],
        "Equipo propio": [
            f"{r_sel['n_propio_desmontaje'].mean():.1f}",
            f"{r_sel['m2_propio_desmontaje'].mean():,.0f}",
            f"${r_sel['costo_propio_desmontaje'].mean():,.0f}",
            f"${r_sel['cptar_propio_desmontaje'].mean():,.0f}",
            f"${r_sel['cpm2_propio_desmontaje'].mean():,.0f}",
        ],
        "Contratistas": [
            f"{r_sel['n_contr_desmontaje'].mean():.1f}",
            f"{r_sel['m2_contr_desmontaje'].mean():,.0f}",
            f"${r_sel['costo_contr_desmontaje'].mean():,.0f}",
            f"${r_sel['cptar_contr_desmontaje'].mean():,.0f}",
            f"${r_sel['cpm2_contr_desmontaje'].mean():,.0f}",
        ],
    })
    st.dataframe(df_des, use_container_width=True, hide_index=True)

    # ---- Tabla MANTENCIÓN (sin $/m²) ----
    with st.expander("🔧 Mantención (sin m² asociado — sólo costo por tarea)"):
        df_mant = pd.DataFrame({
            "Concepto": ["Tareas / año", "Costo total / año", "**Costo por tarea**"],
            "Equipo propio": [
                f"{r_sel['n_propio_mantencion'].mean():.1f}",
                f"${r_sel['costo_propio_mantencion'].mean():,.0f}",
                f"${r_sel['cptar_propio_mantencion'].mean():,.0f}",
            ],
            "Contratistas": [
                f"{r_sel['n_contr_mantencion'].mean():.1f}",
                f"${r_sel['costo_contr_mantencion'].mean():,.0f}",
                f"${r_sel['cptar_contr_mantencion'].mean():,.0f}",
            ],
        })
        st.dataframe(df_mant, use_container_width=True, hide_index=True)

    # Comparativo A vs B
    with st.expander("Comparativo A vs B (costo por m²)"):
        df_ab = pd.DataFrame({
            "Tipo y actor": [
                "Montaje · Equipo propio", "Montaje · Contratistas",
                "Desmontaje · Equipo propio", "Desmontaje · Contratistas",
            ],
            "A (1 equipo) — $/m²": [
                f"${rA['cpm2_propio_montaje'].mean():,.0f}",
                f"${rA['cpm2_contr_montaje'].mean():,.0f}",
                f"${rA['cpm2_propio_desmontaje'].mean():,.0f}",
                f"${rA['cpm2_contr_desmontaje'].mean():,.0f}",
            ],
            "B (2 equipos) — $/m²": [
                f"${rB['cpm2_propio_montaje'].mean():,.0f}",
                f"${rB['cpm2_contr_montaje'].mean():,.0f}",
                f"${rB['cpm2_propio_desmontaje'].mean():,.0f}",
                f"${rB['cpm2_contr_desmontaje'].mean():,.0f}",
            ],
        })
        st.dataframe(df_ab, use_container_width=True, hide_index=True)

    st.divider()

    # ---- Calendario de montajes (heatmap) ----
    st.subheader("Calendario de montajes")
    st.caption("Promedio de montajes por mes (cada réplica MC). "
               "Heatmap año × mes, intensidad = nº de montajes esperados.")

    # demanda["n_mes"]: (n_sims, N_MESES_OBS, 3) — montajes que aparecen ese mes
    n_mensual_total = demanda["n_mes"].sum(axis=2).mean(axis=0)  # (N_MESES_OBS,)
    # Reshape en años × meses
    matriz = n_mensual_total.reshape(horizon, 12)

    fig = go.Figure(data=go.Heatmap(
        z=matriz,
        x=MESES,
        y=[f"Año {y+1}" for y in range(horizon)],
        colorscale="Blues",
        text=[[f"{v:.1f}" for v in row] for row in matriz],
        texttemplate="%{text}",
        textfont=dict(size=11),
        colorbar=dict(title="Montajes")))
    fig.update_layout(template=PLOTLY_TEMPLATE,
                      yaxis=dict(autorange="reversed"),
                      height=80 + horizon * 38,
                      margin=dict(l=10, r=10, t=10, b=10))
    st.plotly_chart(fig, use_container_width=True)

    # Heatmap por tamaño (3 paneles)
    st.markdown("**Calendario por tamaño** (montajes promedio mes-año)")
    cols = st.columns(3)
    matrices = [demanda["n_mes"][:, :, ti].mean(axis=0).reshape(horizon, 12)
                for ti in range(3)]
    vmax = max(m.max() for m in matrices)
    scales = {"Chico": "Blues", "Mediano": "Purples", "Grande": "Reds"}
    for ti, t in enumerate(TAMANOS):
        with cols[ti]:
            fig = go.Figure(data=go.Heatmap(
                z=matrices[ti], x=MESES,
                y=[f"A{y+1}" for y in range(horizon)],
                colorscale=scales[t], zmin=0, zmax=vmax,
                text=[[f"{v:.1f}" for v in row] for row in matrices[ti]],
                texttemplate="%{text}", textfont=dict(size=9),
                showscale=False))
            fig.update_layout(template=PLOTLY_TEMPLATE,
                              title=t,
                              yaxis=dict(autorange="reversed"),
                              height=60 + horizon * 32,
                              margin=dict(l=5, r=5, t=30, b=5),
                              xaxis=dict(tickfont=dict(size=9)))
            st.plotly_chart(fig, use_container_width=True)


# ===========================================================
# TAB 3: Cronograma (timeline de eventos de la réplica representativa)
# ===========================================================
with tab_crono:
    st.subheader("Cronograma de eventos — flujo completo de asignaciones")
    st.caption("Muestra la **réplica #0** de la simulación Monte Carlo (cada réplica genera "
               "una demanda y asignación distinta — esta es una muestra representativa). "
               "Cada barra es una tarea (montaje, desmontaje o mantención) y su color indica "
               "el tipo; el eje Y muestra a quién se le asignó.")

    sel_c = st.radio("Escenario", ["A (1 equipo)", "B (2 equipos)"],
                      horizontal=True, key="sel_crono")
    eventos = demanda["eventos_A_rep0"] if sel_c.startswith("A") else demanda["eventos_B_rep0"]

    if not eventos:
        st.warning("No hay eventos en la réplica #0.")
    else:
        # Filtrar solo eventos cuyo inicio está en obs window
        eventos_obs = [e for e in eventos
                        if sc.OBS_START <= e["inicio"] < sc.OBS_END]

        df_ev = pd.DataFrame(eventos_obs)
        # Convertir días a fechas (día OBS_START = 2026-01-05, un lunes)
        base_date = pd.Timestamp("2026-01-05")
        df_ev["Inicio"] = base_date + pd.to_timedelta(df_ev["inicio"] - sc.OBS_START, unit="d")
        df_ev["Fin"]    = base_date + pd.to_timedelta(df_ev["fin"]    - sc.OBS_START, unit="d")
        df_ev["Año"]    = ((df_ev["inicio"] - sc.OBS_START) // 364 + 1).astype(int)
        df_ev["Etiqueta"] = (df_ev["tipo"].str.capitalize() + " " + df_ev["tamaño"]
                              + " (" + df_ev["m2"].round(0).astype(int).astype(str) + "m²)")
        df_ev["Duración (d)"] = df_ev["fin"] - df_ev["inicio"]

        # --- Filtros ---
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            year_sel = st.selectbox("Año", options=["Todos"] + [int(y) for y in sorted(df_ev["Año"].unique())])
        with c2:
            tipo_sel = st.multiselect("Tipo tarea",
                                       options=sorted(df_ev["tipo"].unique()),
                                       default=sorted(df_ev["tipo"].unique()))
        with c3:
            tam_sel = st.multiselect("Tamaño",
                                       options=sorted(df_ev["tamaño"].unique()),
                                       default=sorted(df_ev["tamaño"].unique()))
        with c4:
            asig_sel = st.multiselect("Asignado a",
                                       options=sorted(df_ev["asignado_a"].unique()),
                                       default=sorted(df_ev["asignado_a"].unique()))

        f = df_ev.copy()
        if year_sel != "Todos":
            f = f[f["Año"] == year_sel]
        f = f[f["tipo"].isin(tipo_sel)
              & f["tamaño"].isin(tam_sel)
              & f["asignado_a"].isin(asig_sel)]

        st.markdown(f"**{len(f)} eventos** en el filtro actual "
                    f"(de {len(df_ev)} totales en la réplica #0).")

        if len(f) == 0:
            st.info("Sin eventos para los filtros elegidos.")
        else:
            # Orden Y: equipos propios primero, contratistas después, perdido al final
            orden_y = (sorted([a for a in f["asignado_a"].unique() if "Equipo propio" in a])
                       + sorted([a for a in f["asignado_a"].unique() if a in CONTRATISTAS])
                       + [a for a in f["asignado_a"].unique() if "PERDIDO" in a])
            color_map = {"montaje": "#3b82f6", "desmontaje": "#8b5cf6",
                          "mantencion": "#10b981"}

            fig = px.timeline(f, x_start="Inicio", x_end="Fin", y="asignado_a",
                                color="tipo", color_discrete_map=color_map,
                                hover_name="Etiqueta",
                                hover_data={"cid": True, "tamaño": True,
                                             "m2": ":.0f", "Duración (d)": True,
                                             "Inicio": "|%d-%b-%Y",
                                             "Fin": "|%d-%b-%Y",
                                             "asignado_a": False, "tipo": False})
            fig.update_yaxes(categoryorder="array", categoryarray=orden_y[::-1])
            fig.update_layout(template=PLOTLY_TEMPLATE,
                              height=120 + 35 * len(orden_y),
                              margin=dict(l=10, r=10, t=10, b=10),
                              legend=dict(orientation="h", y=-0.15))
            st.plotly_chart(fig, use_container_width=True)

            # Resumen por asignado_a × tipo
            st.markdown("**Eventos por asignado × tipo** (en el filtro actual)")
            pivot = f.pivot_table(index="asignado_a", columns="tipo",
                                    values="cid", aggfunc="count",
                                    fill_value=0, margins=True, margins_name="Total")
            st.dataframe(pivot, use_container_width=True)

            # Tabla detalle ordenada por fecha
            with st.expander(f"Ver tabla detallada de {len(f)} eventos"):
                show = f[["Inicio", "Fin", "Duración (d)", "tipo", "tamaño",
                           "m2", "cid", "asignado_a"]].copy()
                show["Inicio"] = show["Inicio"].dt.strftime("%Y-%m-%d (%a)")
                show["Fin"]    = show["Fin"].dt.strftime("%Y-%m-%d (%a)")
                show["m2"]     = show["m2"].round(0).astype(int)
                show = show.sort_values("Inicio").reset_index(drop=True)
                st.dataframe(show, use_container_width=True, hide_index=True)


# ===========================================================
# TAB 4: Demanda
# ===========================================================
with tab_demanda:
    st.subheader("Demanda proyectada en la ventana de observación")
    if P["smoothing_alpha"] > 0:
        st.caption(f"📊 Suavizado estacional activo (α = **{P['smoothing_alpha']:.2f}**): "
                   f"{int(P['smoothing_alpha']*100)}% de la demanda anual se distribuye "
                   f"uniforme y {int((1-P['smoothing_alpha'])*100)}% sigue el patrón histórico. "
                   f"Cambia `Inputs!B38` para ajustar.")

    n_mean = demanda["n_contratos"].mean(axis=0)    # (year, tam)
    m2_mean = demanda["m2_total"].mean(axis=0)
    years = np.arange(1, P["horizon_years"] + 1)
    p_low, p_high = P["p_low"], P["p_high"]

    df_d = pd.DataFrame({
        "Año": years,
        "Chico (n)":   n_mean[:, 0],
        "Mediano (n)": n_mean[:, 1],
        "Grande (n)":  n_mean[:, 2],
        "Total (n)":   n_mean.sum(axis=1),
        "Chico (m²)":   m2_mean[:, 0],
        "Mediano (m²)": m2_mean[:, 1],
        "Grande (m²)":  m2_mean[:, 2],
        "Total (m²)":   m2_mean.sum(axis=1),
    })
    st.markdown("**N° de contratos por tamaño al año (promedio sobre réplicas)**")
    st.dataframe(df_d.style.format({c: "{:.2f}" if "(n)" in c else "{:,.0f}"
                                    for c in df_d.columns if c != "Año"}),
                 use_container_width=True)

    col_a, col_b = st.columns(2)

    with col_a:
        st.markdown("**Distribución anual de contratos (todos los tamaños)**")
        n_anual = demanda["n_contratos"].sum(axis=2)
        media = n_anual.mean(axis=0)
        lo = np.percentile(n_anual, p_low, axis=0)
        hi = np.percentile(n_anual, p_high, axis=0)
        fig = go.Figure()
        # Banda p_low-p_high
        fig.add_trace(go.Scatter(x=np.concatenate([years, years[::-1]]),
                                  y=np.concatenate([hi, lo[::-1]]),
                                  fill="toself", fillcolor="rgba(59,130,246,0.25)",
                                  line=dict(color="rgba(0,0,0,0)"),
                                  name=f"p{int(p_low)}–p{int(p_high)}",
                                  hoverinfo="skip"))
        fig.add_trace(go.Scatter(x=years, y=media, mode="lines+markers",
                                  line=dict(color="#1e40af", width=3),
                                  marker=dict(size=8), name="Media"))
        fig.update_layout(template=PLOTLY_TEMPLATE,
                          xaxis_title="Año", yaxis_title="Contratos",
                          height=380, margin=dict(l=10, r=10, t=10, b=10),
                          legend=dict(orientation="h", y=-0.2))
        st.plotly_chart(fig, use_container_width=True)

    with col_b:
        st.markdown("**Demanda mensual apilada por tamaño**")
        n_mensual = demanda["n_mes"].mean(axis=0)
        n_meses = n_mensual.shape[0]
        labels = [f"A{(m // 12) + 1}-{MESES[m % 12]}" for m in range(n_meses)]
        fig = go.Figure()
        for ti, t in enumerate(TAMANOS):
            fig.add_trace(go.Bar(x=labels, y=n_mensual[:, ti], name=t,
                                  marker_color=COLOR_TAMANO[t]))
        for y in range(1, P["horizon_years"]):
            fig.add_vline(x=y*12 - 0.5, line=dict(color="gray", dash="dash", width=1))
        fig.update_layout(template=PLOTLY_TEMPLATE, barmode="stack",
                          yaxis_title="Contratos esperados",
                          height=380, margin=dict(l=10, r=10, t=10, b=10),
                          legend=dict(orientation="h", y=-0.25),
                          xaxis=dict(tickangle=-45, tickfont=dict(size=9)))
        st.plotly_chart(fig, use_container_width=True)

    st.divider()
    st.markdown("**Histograma de m² por tamaño** (10.000 muestras desde la "
                "LogNormal trasladada configurada en el Excel)")
    rng = np.random.default_rng(0)
    cols = st.columns(3)
    for ti, t in enumerate(TAMANOS):
        with cols[ti]:
            mean, sd, mn, mx = P["m2_size"][t]
            xs = np.array([sample_m2(rng, mean, sd, mn, mx) for _ in range(10000)])
            fig = go.Figure()
            fig.add_trace(go.Histogram(x=xs, nbinsx=50, marker_color=COLOR_TAMANO[t],
                                        opacity=0.85, name=t))
            fig.add_vline(x=xs.mean(), line=dict(color="black", dash="dash", width=2),
                          annotation_text=f"μ={xs.mean():.0f}",
                          annotation_position="top right")
            fig.update_layout(template=PLOTLY_TEMPLATE, title=t,
                              xaxis_title="m²", yaxis_title="Frecuencia",
                              showlegend=False,
                              height=320, margin=dict(l=10, r=10, t=40, b=10))
            st.plotly_chart(fig, use_container_width=True)

# ===========================================================
# TAB 3: Operaciones
# ===========================================================
with tab_oper:
    st.subheader("Duración promedio de montaje y desmontaje por tamaño")
    st.caption("Promedio observado en la simulación (incluye 0/1 día extra de atraso). "
               "Comparado con la duración base del Excel.")
    dur = demanda["dur_promedio"]
    rows = []
    for t in TAMANOS:
        rows.append({
            "Tamaño": t,
            "Montaje base (d)":        P["dias_montaje"][t],
            "Montaje observado (d)":   round(dur[("montaje", t)], 2),
            "Desmontaje base (d)":     P["dias_desmontaje"][t],
            "Desmontaje observado (d)": round(dur[("desmontaje", t)], 2),
            "Prob. día extra":         f"{P['prob_extra'][t]*100:.0f}%",
        })
    df_dur = pd.DataFrame(rows)
    st.dataframe(df_dur, use_container_width=True, hide_index=True)

    st.divider()
    st.subheader("Ociosidad y uso de contratistas")
    st.caption("Ociosidad calculada sobre **días hábiles (L-V)**. Sábado y "
               "domingo no se cuentan ni en numerador ni en denominador, aunque "
               "el equipo sí puede trabajar esos días (eso ya se refleja en bonos).")
    dias_habiles_anuales = float(rA["dias_habiles_anuales"].mean())

    def _row(r, label):
        return {
            "Escenario": label,
            "Días hábiles/año":            f"{dias_habiles_anuales:.0f}",
            "Días ocupados hábil/equipo": f"{r['dias_ocup_prom'].mean():.1f}",
            "Días ociosos hábil/equipo":   f"{r['dias_ociosos_prom'].mean():.1f}",
            "% ociosidad":                  f"{r['pct_ociosidad'].mean()*100:.1f}%",
            "% tareas in-house":            f"{r['pct_propias'].mean()*100:.1f}%",
            "% tareas contratista":         f"{(1-r['pct_propias'].mean())*100:.1f}%",
            "Tareas in-house / año":        f"{r['n_propias'].mean():.1f}",
            "Tareas contratista / año":     f"{r['n_contr'].mean():.1f}",
            "Tratos perdidos / año":        f"{r['n_perdidas'].mean():.2f}",
            "% tratos perdidos":            f"{r['pct_perdidas'].mean()*100:.2f}%",
        }
    df_op = pd.DataFrame([_row(rA, "A (1 equipo)"), _row(rB, "B (2 equipos)")])
    st.dataframe(df_op, use_container_width=True, hide_index=True)

    st.markdown("**Distribución de días ociosos hábiles por equipo propio**")
    fig = go.Figure()
    fig.add_trace(go.Histogram(x=rA["dias_ociosos_prom"], nbinsx=30,
                                name="A: 1 equipo", marker_color=COLOR_A, opacity=0.65))
    fig.add_trace(go.Histogram(x=rB["dias_ociosos_prom"], nbinsx=30,
                                name="B: 2 equipos", marker_color=COLOR_B, opacity=0.65))
    fig.update_layout(barmode="overlay", template=PLOTLY_TEMPLATE,
                      xaxis_title="Días ociosos hábiles por equipo (año)",
                      yaxis_title="Frecuencia",
                      height=380, margin=dict(l=10, r=10, t=10, b=10),
                      legend=dict(orientation="h", y=-0.2))
    st.plotly_chart(fig, use_container_width=True)

# ===========================================================
# TAB 4: Tratos perdidos
# ===========================================================
with tab_perdidas:
    st.subheader("Tratos perdidos (montajes que no pudieron ser asignados)")

    sel = st.radio("Escenario", ["A (1 equipo)", "B (2 equipos)"],
                   horizontal=True, key="sel_perd")
    perd = demanda["perdidas_A"] if sel.startswith("A") else demanda["perdidas_B"]
    p_low, p_high = P["p_low"], P["p_high"]
    horizon = P["horizon_years"]
    years = np.arange(1, horizon + 1)

    # KPIs
    n_total_por_rep = perd["n_yr"].sum(axis=(1, 2))   # (n_sims,)
    m2_total_por_rep = perd["m2_yr"].sum(axis=(1, 2))
    n_promedio_anual = n_total_por_rep.mean() / horizon
    m2_promedio_anual = m2_total_por_rep.mean() / horizon

    c1, c2, c3 = st.columns(3)
    c1.metric("Total tratos perdidos (horizon)",
              f"{n_total_por_rep.mean():.1f}",
              help=f"En los {horizon} años observados, en promedio.")
    c2.metric("Promedio anual de tratos perdidos", f"{n_promedio_anual:.2f}")
    c3.metric("m² perdidos / año (prom)", f"{m2_promedio_anual:,.0f}")

    # Tabla año × tamaño
    st.markdown("**Tratos perdidos por año × tamaño** (media, m² entre paréntesis)")
    n_mean = perd["n_yr"].mean(axis=0)
    m2_mean = perd["m2_yr"].mean(axis=0)
    df_perd = pd.DataFrame({
        "Año": years,
        "Chico (n)":   n_mean[:, 0],
        "Chico (m²)":  m2_mean[:, 0],
        "Mediano (n)":  n_mean[:, 1],
        "Mediano (m²)": m2_mean[:, 1],
        "Grande (n)":  n_mean[:, 2],
        "Grande (m²)": m2_mean[:, 2],
        "Total (n)":   n_mean.sum(axis=1),
        "Total (m²)":  m2_mean.sum(axis=1),
    })
    st.dataframe(df_perd.style.format(
        {c: "{:.2f}" if "(n)" in c else "{:,.0f}" for c in df_perd.columns if c != "Año"}),
        use_container_width=True)

    col_a, col_b = st.columns(2)

    with col_a:
        st.markdown("**Tratos perdidos por mes (línea temporal)**")
        n_mes = perd["n_mes"].mean(axis=0)
        n_meses = n_mes.shape[0]
        labels = [f"A{(m // 12) + 1}-{MESES[m % 12]}" for m in range(n_meses)]
        fig = go.Figure()
        fig.add_trace(go.Bar(x=labels, y=n_mes, marker_color="#ef4444",
                              name="Tratos perdidos / mes"))
        for y in range(1, horizon):
            fig.add_vline(x=y * 12 - 0.5, line=dict(color="gray", dash="dash", width=1))
        fig.update_layout(template=PLOTLY_TEMPLATE,
                          yaxis_title="Tratos perdidos (media)",
                          height=380, margin=dict(l=10, r=10, t=10, b=10),
                          xaxis=dict(tickangle=-45, tickfont=dict(size=9)),
                          showlegend=False)
        st.plotly_chart(fig, use_container_width=True)

    with col_b:
        st.markdown("**Tratos perdidos anual con banda**")
        n_anual = perd["n_yr"].sum(axis=2)
        media = n_anual.mean(axis=0)
        lo = np.percentile(n_anual, p_low, axis=0)
        hi = np.percentile(n_anual, p_high, axis=0)
        fig = go.Figure()
        fig.add_trace(go.Scatter(x=np.concatenate([years, years[::-1]]),
                                  y=np.concatenate([hi, lo[::-1]]),
                                  fill="toself", fillcolor="rgba(239,68,68,0.25)",
                                  line=dict(color="rgba(0,0,0,0)"),
                                  name=f"p{int(p_low)}–p{int(p_high)}",
                                  hoverinfo="skip"))
        fig.add_trace(go.Scatter(x=years, y=media, mode="lines+markers",
                                  line=dict(color="#991b1b", width=3),
                                  marker=dict(size=8), name="Media"))
        fig.update_layout(template=PLOTLY_TEMPLATE,
                          xaxis_title="Año", yaxis_title="Tratos perdidos",
                          height=380, margin=dict(l=10, r=10, t=10, b=10),
                          legend=dict(orientation="h", y=-0.2))
        st.plotly_chart(fig, use_container_width=True)

    st.markdown(f"**Total perdido en {horizon} años:** media "
                f"`{n_total_por_rep.mean():.1f}` contratos, "
                f"`{m2_total_por_rep.mean():,.0f} m²` · "
                f"p{int(p_low)} `{pct(n_total_por_rep, p_low):.0f}` · "
                f"p{int(p_high)} `{pct(n_total_por_rep, p_high):.0f}` contratos.")


# ---------- Footer ----------
st.divider()
st.caption(
    f"Configuración usada · N° iteraciones MC: **{P['n_sims']:,}** · "
    f"seed: **{P['seed']}** · "
    f"horizonte: **{P['horizon_years']}a** + warm-up **{P['warmup_years']}a** · "
    f"crecimiento: **{'Sí ('+str(P['growth_rate']*100)+'%)' if P['growth_active'] else 'No'}** · "
    f"multiplicador λ: **{lam_mult:.1f}x** · "
    f"montajistas/equipo: **{P['roles']['Montajista']['n']}** (Excel) · "
    f"suavizado estacional α: **{P['smoothing_alpha']:.2f}**"
)
