"""
Simulación de demanda de contratos — fuente única de verdad para el modelo.

Doble rol
---------
- Como script (`python simular_contratos.py`): proyección de demanda multi-año
  con percentiles, escribe hoja 'Simulación' del Excel y genera PNGs.
- Como módulo: `simular_operaciones.py` importa cargar_parametros, generar_contratos,
  expandir_tareas, sample_m2, configurar_horizonte y los globals del horizonte.

Modelo de demanda
-----------------
- λ semanal por tamaño = proyección_mensual × peso_intra-mes (KDE circular).
  N_T(w) ~ Poisson(λ_T(w) × factor_crecimiento[año(w)])
- Cada contrato genera 2 tareas (montaje + desmontaje) separadas por
  meses_uso = max(0, N(dur)) + max(0, N(ext)) meses.
- Atrasos independientes en 3 puntos (pre-montaje, durante montaje, durante
  desmontaje), cada uno 0/1 día con prob_extra[t].
- m² por contrato: LogNormal trasladada (con piso y techo opcionales).
- Warm-up de N años previos a la ventana de observación garantiza que las
  desmontajes "heredadas" de contratos firmados antes entren a la ventana.

Todo lo configurable se lee del Excel. Permanecen como constantes en código:
  - Nombres de tamaños/meses/contratistas (estructurales).
  - DAYS_PER_MONTH = 30.4375 (constante física: 365.25/12).
"""

import sys
from pathlib import Path
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt


# =============================================================
# Constantes estructurales (no son "configuración", son nombres del dominio)
# =============================================================
TAMANOS = ["Chico", "Mediano", "Grande"]
MESES = ["Ene","Feb","Mar","Abr","May","Jun","Jul","Ago","Sep","Oct","Nov","Dic"]
CONTRATISTAS = ["Alca", "AIPA", "Arevalo"]
DAYS_PER_MONTH = 30.4375  # 365.25 / 12

# Dimensiones del horizonte — se setean tras leer el Excel.
WARMUP_YEARS = HORIZON_YEARS = None
TOTAL_YEARS = TOTAL_WEEKS = TOTAL_DAYS = None
OBS_START = OBS_END = OBS_DAYS = N_MESES_OBS = None


# =============================================================
# 1) Lectura completa de parámetros desde Excel
# =============================================================
def cargar_parametros(path: Path):
    """
    Lee todo lo que requieren tanto la simulación de demanda como la de
    operaciones. Una sola pasada por el Excel.
    """
    wb = load_workbook(path, data_only=True)

    # ---------- Hoja Inputs ----------
    inp = wb["Inputs"]

    # Proyección mensual
    proyeccion = np.zeros((12, 3))
    for m in range(12):
        for ci in range(3):
            v = inp.cell(row=6 + m, column=2 + ci).value
            proyeccion[m, ci] = float(v) if v is not None else 0.0

    # Monte Carlo
    n_sims = int(inp["B21"].value or 2000)
    seed   = int(inp["B22"].value or 42)
    p_low  = float(inp["B23"].value or 5)
    p_high = float(inp["B24"].value or 95)

    # Horizonte
    horizon_years = int(inp["B33"].value or 4)
    growth_rate   = float(inp["B34"].value or 0.0)
    growth_flag   = inp["B35"].value
    if isinstance(growth_flag, bool):
        growth_active = growth_flag
    else:
        growth_active = str(growth_flag).strip().lower() in ("true","verdadero","1","sí","si")
    growth_efectivo = growth_rate if growth_active else 0.0
    warmup_years = int(inp["B36"].value or 2)
    buffer_dias  = int(inp["B37"].value or 2)
    # Suavizado estacional: mezcla input histórico con uniforme.
    # α=0 → histórico estricto (puede tener meses con 0).
    # α=1 → demanda uniforme repartida entre 12 meses.
    smoothing_alpha = float(inp["B38"].value or 0.0)
    smoothing_alpha = max(0.0, min(1.0, smoothing_alpha))

    # ---------- Hoja Pesos KDE → λ semanal ----------
    pk = wb["Pesos KDE"]
    pesos = np.zeros((52, 3))
    semana_a_mes = np.zeros(52, dtype=int)
    for w in range(52):
        r = 5 + w
        semana_a_mes[w] = MESES.index(pk.cell(row=r, column=2).value) + 1
        for ci in range(3):
            pesos[w, ci] = float(pk.cell(row=r, column=3 + ci).value)
    # Suavizado estacional antes de calcular λ semanal:
    #   proy_efectiva[m, t] = (1-α) × proy[m, t] + α × (total_anual[t] / 12)
    if smoothing_alpha > 0:
        total_anual = proyeccion.sum(axis=0)
        prom_mensual = total_anual / 12.0
        proyeccion_efectiva = ((1.0 - smoothing_alpha) * proyeccion
                                + smoothing_alpha * prom_mensual[None, :])
    else:
        proyeccion_efectiva = proyeccion

    lambdas = proyeccion_efectiva[semana_a_mes - 1, :] * pesos

    # ---------- Hoja Parámetros ----------
    pr = wb["Parámetros"]

    def _read_int(row, col, label, fallback):
        v = pr.cell(row=row, column=col).value
        if v is None:
            print(f"⚠️  Celda {get_column_letter(col)}{row} ({label}) vacía → fallback {fallback}")
            return fallback
        return int(v)

    dias_montaje    = {TAMANOS[i]: _read_int(4+i, 2, f"Montaje {TAMANOS[i]}", [7,11,16][i]) for i in range(3)}
    dias_desmontaje = {TAMANOS[i]: _read_int(8+i, 2, f"Desmontaje {TAMANOS[i]}", [9,11,15][i]) for i in range(3)}

    # Costos contratista montaje
    # · cobro_fijo_montaje = sep_material + portón + faldón  (camión va aparte por nº)
    # · cobro_camion       = fila 15 (CLP / camión)
    # · cobro_m2_montaje   = fila 16 (CLP / m²)
    # · hora_extra_m2      = fila 17 (CLP / m² por día extra)
    def col_idx(contr, tam):
        return 2 + CONTRATISTAS.index(contr) * 3 + TAMANOS.index(tam)
    cobro_fijo_montaje, cobro_camion, cobro_m2_montaje, hora_extra_m2 = {}, {}, {}, {}
    for c in CONTRATISTAS:
        for t in TAMANOS:
            col = col_idx(c, t)
            sep    = float(pr.cell(row=14, column=col).value or 0)
            carga  = float(pr.cell(row=15, column=col).value or 0)
            m2v    = float(pr.cell(row=16, column=col).value or 0)
            he_m2  = float(pr.cell(row=17, column=col).value or 0)
            porton = float(pr.cell(row=18, column=col).value or 0)
            faldon = float(pr.cell(row=19, column=col).value or 0)
            cobro_fijo_montaje[(c, t)] = sep + porton + faldon
            cobro_camion[(c, t)]       = carga
            cobro_m2_montaje[(c, t)]   = m2v
            hora_extra_m2[(c, t)]      = he_m2

    # Costo mantención de bodega por día (contratista × tamaño) — fila 20
    costo_mantencion = {}
    for c in CONTRATISTAS:
        for t in TAMANOS:
            costo_mantencion[(c, t)] = float(pr.cell(row=20, column=col_idx(c, t)).value or 0)

    # Capacidad máxima de transporte por camión (m²) — fila 66, columna B
    max_m2_camion = float(pr.cell(row=66, column=2).value or 1500)

    # Ingresos por arriendo + descuento financiero — fila 70 (columnas A..D)
    uf_m2_mensual        = float(pr.cell(row=70, column=1).value or 0)    # UF / m² / mes
    uf_base              = float(pr.cell(row=70, column=2).value or 0)    # CLP / UF (mes 0)
    uf_growth_mensual    = float(pr.cell(row=70, column=3).value or 0)    # compuesto mensual
    tasa_descuento_anual = float(pr.cell(row=70, column=4).value or 0)    # tasa para NPV

    # Costos contratista desmontaje (filas 25-27, después del bloque de mantención)
    costo_desmontaje = {}
    for ti, t in enumerate(TAMANOS):
        for ci, c in enumerate(CONTRATISTAS):
            costo_desmontaje[(c, t)] = float(pr.cell(row=25+ti, column=2+ci).value or 0)

    # Probabilidad atraso (filas 32-34, después del bloque desmontaje 25-27)
    prob_extra = {TAMANOS[i]: float(pr.cell(row=32+i, column=2).value or 0) for i in range(3)}

    # Sueldos (Montajista=45, Supervisor=46)
    def leer_rol(row):
        return {
            "n":         int(pr.cell(row=row, column=2).value),
            "base":      float(pr.cell(row=row, column=3).value),
            "tarifa_he": float(pr.cell(row=row, column=4).value),
            "bono_sab":  float(pr.cell(row=row, column=5).value),
            "bono_dom":  float(pr.cell(row=row, column=6).value),
            "he_mean":   float(pr.cell(row=row, column=7).value),
            "he_sd":     float(pr.cell(row=row, column=8).value),
            "sab_mean":  float(pr.cell(row=row, column=9).value),
            "sab_sd":    float(pr.cell(row=row, column=10).value),
            "dom_mean":  float(pr.cell(row=row, column=11).value),
            "dom_sd":    float(pr.cell(row=row, column=12).value),
        }
    roles = {"Montajista": leer_rol(45), "Supervisor": leer_rol(46)}

    # Duración + extensión (meses) — duración 50-52, extensión 56-58
    duracion, extension = {}, {}
    for i, t in enumerate(TAMANOS):
        duracion[t]  = (float(pr.cell(row=50+i, column=2).value or 0),
                        float(pr.cell(row=50+i, column=3).value or 0))
        extension[t] = (float(pr.cell(row=56+i, column=2).value or 0),
                        float(pr.cell(row=56+i, column=3).value or 0))

    # m² por tamaño: media, sd, mínimo, máximo — filas 62-64
    m2_size = {}
    for i, t in enumerate(TAMANOS):
        mean = pr.cell(row=62+i, column=2).value
        sd   = pr.cell(row=62+i, column=3).value
        mn   = pr.cell(row=62+i, column=4).value
        mx   = pr.cell(row=62+i, column=5).value
        m2_size[t] = (
            float(mean) if mean is not None else 0.0,
            float(sd)   if sd   is not None else 0.0,
            float(mn)   if mn   is not None else 0.0,
            float(mx)   if mx   is not None else None,
        )

    return {
        # Demanda
        "lambdas": lambdas,
        "semana_a_mes": semana_a_mes,
        "proyeccion_mensual": proyeccion,
        "proyeccion_efectiva": proyeccion_efectiva,
        "smoothing_alpha": smoothing_alpha,
        # Monte Carlo
        "n_sims": n_sims, "seed": seed, "p_low": p_low, "p_high": p_high,
        # Horizonte
        "horizon_years": horizon_years,
        "warmup_years": warmup_years,
        "growth_rate": growth_rate,
        "growth_active": growth_active,
        "growth_efectivo": growth_efectivo,
        "buffer_dias": buffer_dias,
        # Operativos
        "dias_montaje": dias_montaje,
        "dias_desmontaje": dias_desmontaje,
        "cobro_fijo_montaje": cobro_fijo_montaje,
        "cobro_camion": cobro_camion,
        "cobro_m2_montaje": cobro_m2_montaje,
        "hora_extra_m2": hora_extra_m2,
        "costo_desmontaje": costo_desmontaje,
        "costo_mantencion": costo_mantencion,
        "max_m2_camion": max_m2_camion,
        # Revenue / NPV
        "uf_m2_mensual": uf_m2_mensual,
        "uf_base": uf_base,
        "uf_growth_mensual": uf_growth_mensual,
        "tasa_descuento_anual": tasa_descuento_anual,
        "prob_extra": prob_extra,
        "roles": roles,
        "duracion": duracion,
        "extension": extension,
        "m2_size": m2_size,
    }


def configurar_horizonte(horizon_years, warmup_years):
    """Setea dimensiones del horizonte. Debe llamarse después de cargar_parametros."""
    global WARMUP_YEARS, HORIZON_YEARS, TOTAL_YEARS, TOTAL_WEEKS, TOTAL_DAYS
    global OBS_START, OBS_END, OBS_DAYS, N_MESES_OBS
    WARMUP_YEARS = int(warmup_years)
    HORIZON_YEARS = int(horizon_years)
    TOTAL_YEARS = WARMUP_YEARS + HORIZON_YEARS
    TOTAL_WEEKS = 52 * TOTAL_YEARS
    TOTAL_DAYS = 7 * TOTAL_WEEKS
    OBS_START = WARMUP_YEARS * 52 * 7
    OBS_END = TOTAL_DAYS
    OBS_DAYS = OBS_END - OBS_START
    N_MESES_OBS = 12 * HORIZON_YEARS


# =============================================================
# 2) Generación de contratos y tareas
# =============================================================
def generar_contratos(rng, lambdas, growth_rate=0.0):
    """
    Para cada una de las TOTAL_WEEKS semanas del horizonte (warm-up + obs),
    sortea contratos Poisson con λ semanal × factor de crecimiento del año.
    Cada contrato lleva su día de inicio en la línea de tiempo global.
    """
    contratos = []
    for w in range(TOTAL_WEEKS):
        w_mod = w % 52
        year_offset = (w // 52) - WARMUP_YEARS
        factor = (1.0 + growth_rate) ** year_offset
        for ti, t in enumerate(TAMANOS):
            lam = lambdas[w_mod, ti] * factor
            n = rng.poisson(lam)
            for _ in range(n):
                dia_w = int(rng.integers(0, 7))
                contratos.append({"tamaño": t, "inicio_montaje": w * 7 + dia_w})
    return contratos


def sample_m2(rng, mean, sd, floor, cap=None, max_iter=50):
    """
    Selecciona la distribución según si hay cota superior:

    - cap definido (Chico, Mediano): **Normal truncada** en [floor, cap].
      Forma unimodal con moda = media. Aproximadamente simétrica salvo por
      la truncación en los extremos.
    - cap None (Grande): **LogNormal trasladada** (X = floor + LogN(μ,σ²))
      parametrizada para que E[X-floor]=mean-floor y SD[X-floor]=sd.
      Sesgada a la derecha; la moda queda cerca del piso, con cola larga
      (refleja "el típico está cerca del mínimo, pero puede haber outliers").

    En ambos casos, samples fuera de rango se rechazan y se vuelve a sortear.
    """
    if sd <= 0:
        return max(floor, float(mean))

    if cap is not None:
        # ---- Normal truncada en [floor, cap], moda en `mean` ----
        for _ in range(max_iter):
            x = float(rng.normal(mean, sd))
            if floor <= x <= cap:
                return x
        # fallback: clip
        return float(np.clip(rng.normal(mean, sd), floor, cap))
    else:
        # ---- LogNormal trasladada (sin cap superior), sesgada a la derecha ----
        m_eff = mean - floor
        if m_eff <= 0:
            return max(floor, float(mean))
        sigma2 = float(np.log(1.0 + (sd / m_eff) ** 2))
        mu = float(np.log(m_eff) - 0.5 * sigma2)
        sigma = float(np.sqrt(sigma2))
        return floor + float(np.exp(rng.normal(mu, sigma)))


def expandir_tareas(rng, contratos, P):
    """
    Convierte cada contrato en tareas (montaje + desmontaje + mantenciones).

    Devuelve `(tareas, contratos_uso)`:
      - tareas: list ordenada por inicio para `asignar`.
      - contratos_uso: list paralela a `contratos`, con info para el cálculo
        de revenue: {id, tamaño, m², fin_montaje, ini_desmontaje, ini_montaje}.
    """
    tareas = []
    contratos_uso = []
    for cid, c in enumerate(contratos):
        t = c["tamaño"]
        p_extra = P["prob_extra"][t]

        delay_pre = (1 if rng.random() < p_extra else 0)
        extra_m   = (1 if rng.random() < p_extra else 0)
        extra_d   = (1 if rng.random() < p_extra else 0)

        ini_m = c["inicio_montaje"] + delay_pre
        dur_m = P["dias_montaje"][t] + extra_m
        fin_m = ini_m + dur_m

        d_mean, d_sd = P["duracion"][t]
        e_mean, e_sd = P["extension"][t]
        meses_uso = (max(0.0, float(rng.normal(d_mean, d_sd))) +
                     max(0.0, float(rng.normal(e_mean, e_sd))))
        ini_d = fin_m + int(round(meses_uso * DAYS_PER_MONTH))
        dur_d = P["dias_desmontaje"][t] + extra_d

        m_mean, m_sd, m_min, m_max = P["m2_size"][t]
        m2 = sample_m2(rng, m_mean, m_sd, m_min, m_max)

        tareas.append({"tipo": "montaje", "tamaño": t, "inicio": ini_m,
                       "duracion": dur_m, "extra": extra_m, "m2": m2,
                       "cid": cid})
        tareas.append({"tipo": "desmontaje", "tamaño": t, "inicio": ini_d,
                       "duracion": dur_d, "extra": extra_d, "m2": m2,
                       "cid": cid})

        # Mantenciones cada 6 meses entre fin del montaje e inicio del desmontaje
        dias_entre_mant = int(round(6 * DAYS_PER_MONTH))
        mant_dia = fin_m + dias_entre_mant
        while mant_dia + 1 < ini_d:
            tareas.append({"tipo": "mantencion", "tamaño": t, "inicio": mant_dia,
                           "duracion": 1, "extra": 0, "m2": m2, "cid": cid})
            mant_dia += dias_entre_mant

        contratos_uso.append({
            "cid": cid, "tamaño": t, "m2": m2,
            "ini_montaje": ini_m, "fin_montaje": fin_m,
            "ini_desmontaje": ini_d,
        })

    # Orden cronológico con desempate por prioridad
    _prio = {"montaje": 0, "desmontaje": 1, "mantencion": 2}
    tareas.sort(key=lambda x: (x["inicio"], _prio[x["tipo"]]))
    return tareas, contratos_uso


# =============================================================
# Helpers de calendario (día → mes, días hábiles)
# =============================================================
def weekday_mask():
    """
    Máscara booleana de tamaño OBS_DAYS: True para lunes-viernes.
    Convención: día 0 de la ventana de observación = lunes.
    """
    return (np.arange(OBS_DAYS) % 7) < 5


def dias_habiles_por_mes(day_to_month):
    """Días hábiles (L-V) por mes en la ventana de obs. Shape (N_MESES_OBS,)."""
    mask = weekday_mask()
    return np.bincount(day_to_month, weights=mask.astype(float),
                       minlength=N_MESES_OBS)


# =============================================================
# Helpers para revenue / NPV
# =============================================================
def uf_value_array(P):
    """UF[m] = uf_base × (1 + g_mensual)^m para m en 0..N_MESES_OBS-1."""
    g = P["uf_growth_mensual"]
    return P["uf_base"] * (1.0 + g) ** np.arange(N_MESES_OBS)


def discount_array(P):
    """Factor de descuento mensual: 1/(1+r_mensual)^m. r_mensual = (1+r_anual)^(1/12)-1."""
    r_anual = P["tasa_descuento_anual"]
    r_mes = (1.0 + r_anual) ** (1.0 / 12.0) - 1.0
    return 1.0 / (1.0 + r_mes) ** np.arange(N_MESES_OBS)


def revenue_mensual_obs(contratos_uso, contratos_perdidos_cids, day_to_month,
                         dias_por_mes_total, P):
    """
    Revenue mensual en obs window por arriendo de bodegas.
        revenue[m] = Σ contratos_activos_en_m  (m² × uf_m2_mensual × UF[m] × frac_mes)
    donde frac_mes = días en uso ese mes / días totales del mes.

    Los contratos cuyo montaje quedó como TRATO PERDIDO no generan revenue.
    """
    revenue = np.zeros(N_MESES_OBS)
    uf = uf_value_array(P)
    uf_m2_men = P["uf_m2_mensual"]

    for c in contratos_uso:
        if c["cid"] in contratos_perdidos_cids:
            continue
        # Período de uso (entre fin montaje e inicio desmontaje), clipado a obs
        a = max(c["fin_montaje"], OBS_START)
        b = min(c["ini_desmontaje"], OBS_END)
        if a >= b:
            continue
        # Días por mes en el periodo de uso (relativos a obs)
        seg = day_to_month[a - OBS_START : b - OBS_START]
        if seg.size == 0:
            continue
        dias_uso = np.bincount(seg, minlength=N_MESES_OBS)
        # Pro-rata mes a mes
        m2 = c["m2"]
        for m in range(N_MESES_OBS):
            d = dias_uso[m]
            if d == 0:
                continue
            frac = d / dias_por_mes_total[m]
            revenue[m] += frac * m2 * uf_m2_men * uf[m]
    return revenue


# =============================================================
# 3) Simulación Monte Carlo (modo demanda)
# =============================================================
def simular_demanda(P, n_sims, seed):
    """
    Corre n_sims réplicas y acumula sólo los montajes que caen en obs window:
        - n_contratos[sim, año, tamaño]
        - m2_total[sim, año, tamaño]
        - n_semana[sim, semana_obs, tamaño]
        - n_mes[sim, mes_obs, tamaño]
    """
    rng = np.random.default_rng(seed)
    n_contratos = np.zeros((n_sims, HORIZON_YEARS, 3), dtype=np.int64)
    m2_total    = np.zeros((n_sims, HORIZON_YEARS, 3))
    n_semana    = np.zeros((n_sims, 52 * HORIZON_YEARS, 3), dtype=np.int64)
    n_mes       = np.zeros((n_sims, N_MESES_OBS, 3), dtype=np.int64)
    semana_a_mes = P["semana_a_mes"]

    for s in range(n_sims):
        contratos = generar_contratos(rng, P["lambdas"], P["growth_efectivo"])
        tareas, _contratos_uso = expandir_tareas(rng, contratos, P)
        for tarea in tareas:
            if tarea["tipo"] != "montaje":
                continue
            ini = tarea["inicio"]
            if ini < OBS_START or ini >= OBS_END:
                continue
            ti = TAMANOS.index(tarea["tamaño"])
            d_rel = ini - OBS_START
            w_rel = d_rel // 7
            year = w_rel // 52
            if year >= HORIZON_YEARS:
                continue
            w_in_y = w_rel % 52
            mes = year * 12 + (semana_a_mes[w_in_y] - 1)

            n_contratos[s, year, ti] += 1
            m2_total[s, year, ti]    += tarea["m2"]
            n_semana[s, w_rel, ti]   += 1
            n_mes[s, mes, ti]        += 1

    return {
        "n_contratos": n_contratos,
        "m2_total": m2_total,
        "n_semana": n_semana,
        "n_mes": n_mes,
    }


# =============================================================
# 4) Reporte por consola
# =============================================================
def pct(x, p): return float(np.percentile(x, p))

def diagnostico_m2(P):
    """Muestra cómo queda la distribución de m² (10k muestras de prueba por tamaño)."""
    rng = np.random.default_rng(0)
    print("  Distribución de m² (10k muestras):")
    for t in TAMANOS:
        mean, sd, mn, mx = P["m2_size"][t]
        if mean == 0:
            print(f"    {t:<8} sin datos en Excel"); continue
        xs = np.array([sample_m2(rng, mean, sd, mn, mx) for _ in range(10000)])
        tipo = "TruncNormal" if mx is not None else "LogN-shift"
        cap_txt = f"cap={int(mx)}" if mx else "sin cap"
        print(f"    {t:<8} {tipo}  floor={int(mn)} {cap_txt}  "
              f"media={xs.mean():.0f}  sd={xs.std():.0f}  "
              f"p5={np.percentile(xs,5):.0f}  p50={np.percentile(xs,50):.0f}  "
              f"p95={np.percentile(xs,95):.0f}  max={xs.max():.0f}")


def reporte_demanda(P, demanda):
    p_low, p_high = P["p_low"], P["p_high"]
    n = demanda["n_contratos"]
    m2 = demanda["m2_total"]

    print("\n" + "=" * 92)
    print("DEMANDA PROYECTADA — por año observado × tamaño (media sobre réplicas)")
    print("=" * 92)
    hdr = f"{'Año':<5}"
    for t in TAMANOS:
        hdr += f"{t+' n':>10}{t+' m²':>13}"
    hdr += f"{'Tot n':>10}{'Tot m²':>14}"
    print(hdr)
    for y in range(HORIZON_YEARS):
        row = f"{y+1:<5}"
        for ti in range(3):
            row += f"{n[:, y, ti].mean():>10.2f}{m2[:, y, ti].mean():>13,.0f}"
        row += f"{n[:, y, :].sum(axis=1).mean():>10.2f}{m2[:, y, :].sum(axis=1).mean():>14,.0f}"
        print(row)

    n_total_yr = n.sum(axis=(1, 2))
    print(f"\n  Contratos totales en {HORIZON_YEARS} años: "
          f"media {n_total_yr.mean():.1f}  mediana {np.median(n_total_yr):.0f}  "
          f"p{int(p_low)} {pct(n_total_yr, p_low):.0f}  "
          f"p{int(p_high)} {pct(n_total_yr, p_high):.0f}")

    print("\n" + "=" * 60)
    print("DETALLE MENSUAL (media de contratos por mes × tamaño)")
    print("=" * 60)
    n_mensual = demanda["n_mes"].mean(axis=0)
    print(f"{'Año-Mes':<10}{'Chico':>10}{'Mediano':>10}{'Grande':>10}{'Total':>10}")
    for m in range(N_MESES_OBS):
        y = m // 12; mes = m % 12
        r = n_mensual[m]
        print(f"  {y+1}-{MESES[mes]:<4}{r[0]:>10.2f}{r[1]:>10.2f}{r[2]:>10.2f}{r.sum():>10.2f}")


def reporte_config(P):
    print("\n" + "=" * 60)
    print("CONFIGURACIÓN DE LA SIMULACIÓN")
    print("=" * 60)
    print(f"  N° de iteraciones Monte Carlo : {P['n_sims']:,}")
    print(f"  Seed                          : {P['seed']}")
    print(f"  Percentiles                   : p{int(P['p_low'])} / p{int(P['p_high'])}")
    print(f"  Años de simulación (obs)      : {HORIZON_YEARS}  (+ {WARMUP_YEARS} de warm-up)")
    print(f"  Buffer entre proyectos        : {P['buffer_dias']} días")
    print(f"  Crecimiento anual activado    : {'Sí' if P['growth_active'] else 'No'}")
    print(f"  % crecimiento anual demanda   : {P['growth_rate']*100:.2f}%"
          + ("" if P["growth_active"] else "  (ignorado)"))


# =============================================================
# 5) Escritura a Excel — hoja Simulación
# =============================================================
HEADER_FILL = PatternFill("solid", start_color="1E40AF")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
BORDER = Border(left=Side(style="thin", color="CBD5E1"),
                right=Side(style="thin", color="CBD5E1"),
                top=Side(style="thin", color="CBD5E1"),
                bottom=Side(style="thin", color="CBD5E1"))
CENTER = Alignment(horizontal="center", vertical="center")

def _style_header(c):
    c.font = HEADER_FONT; c.fill = HEADER_FILL; c.alignment = CENTER; c.border = BORDER


def escribir_demanda_excel(path: Path, P, demanda):
    wb = load_workbook(path)
    if "Simulación" in wb.sheetnames:
        del wb["Simulación"]
    ws = wb.create_sheet("Simulación")

    p_low, p_high = P["p_low"], P["p_high"]
    ws["A1"] = "Proyección de demanda multi-año"
    ws["A1"].font = Font(bold=True, size=14)
    growth_txt = (f"crecimiento {P['growth_rate']*100:.1f}%/año"
                  if P["growth_active"] else "sin crecimiento")
    ws["A2"] = (f"N={P['n_sims']:,} sims · seed={P['seed']} · "
                f"warm-up {WARMUP_YEARS}a + observación {HORIZON_YEARS}a · {growth_txt}")
    ws["A2"].font = Font(italic=True, color="64748B", size=10)

    # ---- Bloque 1: Contratos por año × tamaño ----
    ws["A4"] = "Contratos por año × tamaño"
    ws["A4"].font = Font(bold=True, color="1E40AF", size=12)
    headers = ["Año"]
    for t in TAMANOS:
        headers += [f"{t} media", f"{t} p{int(p_low)}", f"{t} p{int(p_high)}"]
    headers += ["Total media", f"Total p{int(p_low)}", f"Total p{int(p_high)}"]
    for j, h in enumerate(headers, start=1):
        _style_header(ws.cell(row=5, column=j, value=h))

    n = demanda["n_contratos"]
    for y in range(HORIZON_YEARS):
        r = 6 + y
        ws.cell(row=r, column=1, value=y+1).font = Font(bold=True)
        col = 2
        for ti in range(3):
            ws.cell(row=r, column=col,   value=float(n[:, y, ti].mean())).number_format = "0.00"
            ws.cell(row=r, column=col+1, value=float(pct(n[:, y, ti], p_low))).number_format = "0"
            ws.cell(row=r, column=col+2, value=float(pct(n[:, y, ti], p_high))).number_format = "0"
            col += 3
        total = n[:, y, :].sum(axis=1)
        ws.cell(row=r, column=col,   value=float(total.mean())).number_format = "0.00"
        ws.cell(row=r, column=col+1, value=float(pct(total, p_low))).number_format = "0"
        ws.cell(row=r, column=col+2, value=float(pct(total, p_high))).number_format = "0"
        for cc in range(1, col+3):
            ws.cell(row=r, column=cc).border = BORDER
            if cc > 1: ws.cell(row=r, column=cc).alignment = CENTER

    # ---- Bloque 2: m² por año × tamaño ----
    r0 = 6 + HORIZON_YEARS + 2
    ws.cell(row=r0, column=1, value="m² por año × tamaño").font = Font(bold=True, color="1E40AF", size=12)
    for j, h in enumerate(headers, start=1):
        _style_header(ws.cell(row=r0+1, column=j, value=h))
    m2 = demanda["m2_total"]
    for y in range(HORIZON_YEARS):
        r = r0 + 2 + y
        ws.cell(row=r, column=1, value=y+1).font = Font(bold=True)
        col = 2
        for ti in range(3):
            ws.cell(row=r, column=col,   value=float(m2[:, y, ti].mean())).number_format = "#,##0"
            ws.cell(row=r, column=col+1, value=float(pct(m2[:, y, ti], p_low))).number_format = "#,##0"
            ws.cell(row=r, column=col+2, value=float(pct(m2[:, y, ti], p_high))).number_format = "#,##0"
            col += 3
        total = m2[:, y, :].sum(axis=1)
        ws.cell(row=r, column=col,   value=float(total.mean())).number_format = "#,##0"
        ws.cell(row=r, column=col+1, value=float(pct(total, p_low))).number_format = "#,##0"
        ws.cell(row=r, column=col+2, value=float(pct(total, p_high))).number_format = "#,##0"
        for cc in range(1, col+3):
            ws.cell(row=r, column=cc).border = BORDER
            if cc > 1: ws.cell(row=r, column=cc).alignment = CENTER

    # ---- Bloque 3: detalle mensual ----
    r0 = r0 + HORIZON_YEARS + 3
    ws.cell(row=r0, column=1, value="Contratos por mes × tamaño (media)").font = (
        Font(bold=True, color="1E40AF", size=12))
    hdr_m = ["Año", "Mes"] + [f"{t} media" for t in TAMANOS] + ["Total"]
    for j, h in enumerate(hdr_m, start=1):
        _style_header(ws.cell(row=r0+1, column=j, value=h))
    n_mes_mean = demanda["n_mes"].mean(axis=0)
    for m in range(N_MESES_OBS):
        r = r0 + 2 + m
        y = m // 12; mes = m % 12
        ws.cell(row=r, column=1, value=y+1).alignment = CENTER
        ws.cell(row=r, column=2, value=MESES[mes]).alignment = CENTER
        row = n_mes_mean[m]
        for ti in range(3):
            ws.cell(row=r, column=3+ti, value=float(row[ti])).number_format = "0.00"
        ws.cell(row=r, column=6, value=float(row.sum())).number_format = "0.00"
        for cc in range(1, 7):
            ws.cell(row=r, column=cc).border = BORDER
            if cc > 2: ws.cell(row=r, column=cc).alignment = CENTER

    for col in range(1, 15):
        ws.column_dimensions[get_column_letter(col)].width = 14
    ws.column_dimensions["A"].width = 8

    wb.save(path)


# =============================================================
# 6) Gráficos
# =============================================================
def graficar_demanda(P, demanda, output_dir: Path):
    p_low, p_high = P["p_low"], P["p_high"]
    colors = {"Chico": "#60a5fa", "Mediano": "#3b82f6", "Grande": "#1e40af"}
    years = np.arange(1, HORIZON_YEARS + 1)

    # 1) Contratos anuales con banda
    n_anual = demanda["n_contratos"].sum(axis=2)   # (n_sims, year)
    fig, ax = plt.subplots(figsize=(10, 5))
    media = n_anual.mean(axis=0)
    lo = np.percentile(n_anual, p_low, axis=0)
    hi = np.percentile(n_anual, p_high, axis=0)
    ax.fill_between(years, lo, hi, alpha=0.3, color="#3b82f6",
                    label=f"p{int(p_low)}–p{int(p_high)}")
    ax.plot(years, media, "-o", color="#1e40af", linewidth=2, label="Media")
    ax.set_xlabel("Año observado"); ax.set_ylabel("Contratos esperados")
    ax.set_title("Contratos totales por año (todos los tamaños)", fontweight="bold")
    ax.legend(); ax.grid(alpha=0.3, axis="y"); ax.set_axisbelow(True)
    fig.tight_layout()
    fig.savefig(output_dir / "sim_demanda_anual.png", dpi=130, bbox_inches="tight")
    plt.close(fig)

    # 2) Mensual apilado por tamaño
    n_mensual = demanda["n_mes"].mean(axis=0)
    fig, ax = plt.subplots(figsize=(12, 5))
    x = np.arange(N_MESES_OBS)
    bottom = np.zeros(N_MESES_OBS)
    for ti, t in enumerate(TAMANOS):
        ax.bar(x, n_mensual[:, ti], bottom=bottom, color=colors[t], label=t, alpha=0.85)
        bottom += n_mensual[:, ti]
    for y in range(1, HORIZON_YEARS):
        ax.axvline(y*12 - 0.5, color="gray", linestyle="--", alpha=0.5)
    ax.set_xticks(x)
    ax.set_xticklabels([MESES[m % 12] for m in range(N_MESES_OBS)], rotation=45, fontsize=7)
    ax.set_ylabel("Contratos esperados")
    ax.set_title(f"Demanda mensual a {HORIZON_YEARS} años", fontweight="bold")
    ax.legend(); ax.grid(alpha=0.3, axis="y"); ax.set_axisbelow(True)
    fig.tight_layout()
    fig.savefig(output_dir / "sim_demanda_mensual.png", dpi=130, bbox_inches="tight")
    plt.close(fig)

    # 3) m² anual por tamaño con error bars
    m2_anual = demanda["m2_total"]
    fig, ax = plt.subplots(figsize=(11, 5))
    width = 0.27
    for ti, t in enumerate(TAMANOS):
        means = m2_anual[:, :, ti].mean(axis=0)
        los = np.percentile(m2_anual[:, :, ti], p_low, axis=0)
        his = np.percentile(m2_anual[:, :, ti], p_high, axis=0)
        ax.bar(years + (ti - 1) * width, means, width, color=colors[t], label=t, alpha=0.85,
               yerr=[means - los, his - means],
               ecolor="#475569", capsize=3, error_kw={"linewidth": 1})
    ax.set_xticks(years); ax.set_xlabel("Año observado"); ax.set_ylabel("m² contratados")
    ax.set_title("Demanda anual en m² por tamaño", fontweight="bold")
    ax.legend(); ax.grid(alpha=0.3, axis="y"); ax.set_axisbelow(True)
    fig.tight_layout()
    fig.savefig(output_dir / "sim_demanda_m2_anual.png", dpi=130, bbox_inches="tight")
    plt.close(fig)


# =============================================================
# Main (modo script)
# =============================================================
def main():
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("proyeccion_contratos.xlsx")
    if not path.exists():
        print(f"❌ No encuentro {path}"); sys.exit(1)

    print(f"→ Cargando inputs desde {path.name}…")
    P = cargar_parametros(path)
    configurar_horizonte(P["horizon_years"], P["warmup_years"])

    growth_txt = (f"crecimiento {P['growth_rate']*100:.1f}%/año (activo)"
                  if P["growth_active"] else "sin crecimiento")
    print(f"  λ total año (base) = {P['lambdas'].sum():.1f} contratos esperados")
    print(f"  Horizonte: warm-up {WARMUP_YEARS}a + observación {HORIZON_YEARS}a · {growth_txt}")
    if all(m[0] == 0 for m in P["m2_size"].values()):
        print("⚠️  Tabla de m² vacía en Parámetros.")
    else:
        diagnostico_m2(P)
    for t in TAMANOS:
        dm, ds = P["duracion"][t]; em, es = P["extension"][t]
        print(f"    {t:<8}: duración {dm:.1f}±{ds:.1f}m · extensión {em:.1f}±{es:.1f}m  "
              f"(uso esperado ≈ {(dm+em):.1f} meses)")

    print(f"\n→ Simulando demanda — {P['n_sims']:,} réplicas Monte Carlo…")
    demanda = simular_demanda(P, P["n_sims"], P["seed"])

    reporte_demanda(P, demanda)
    reporte_config(P)

    print(f"\n→ Escribiendo hoja 'Simulación'…")
    escribir_demanda_excel(path, P, demanda)
    print(f"→ Generando gráficos…")
    graficar_demanda(P, demanda, path.parent)

    print(f"\n✓ Listo.")


if __name__ == "__main__":
    main()
