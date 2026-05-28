"""
Simulación de operaciones: 1 vs 2 equipos propios + contratistas.

Toda la lógica de demanda viene de `simular_contratos.py` (fuente única de
verdad). Este script implementa sólo:
  - Asignación greedy de tareas a equipos propios o contratistas (con buffer).
  - Cálculo de costos del equipo propio (sueldos base fijos + variable prorrateado).
  - Comparación pareada A vs B (common random numbers).

Toda la configuración se lee del Excel; no hay valores hardcodeados.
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

# Fuente única de verdad para el modelo de demanda
import simular_contratos as sc
from simular_contratos import (
    TAMANOS, MESES, CONTRATISTAS, DAYS_PER_MONTH,
    cargar_parametros, configurar_horizonte,
    generar_contratos, expandir_tareas, sample_m2,
    diagnostico_m2,
    graficar_demanda, escribir_demanda_excel, reporte_demanda,
)


# =============================================================
# 1) Asignación greedy
# =============================================================
import math

# Ventanas máximas de postponement por tipo de tarea (días).
# Montaje no se posterga (si nadie puede en el día → trato perdido).
POSTPONE_MAX = {"montaje": 0, "desmontaje": 60, "mantencion": 90}

# Buffer especial para mantenciones (1 día). Los demás usan P["buffer_dias"].
BUFFER_MANTENCION = 1


def _truck_unit_cost(P, tamaño):
    """Costo por camión (CLP/camión). Como en el Excel todas las celdas de la
    fila 15 son iguales, devolvemos el promedio para no acoplar al primer
    contratista en caso de que el usuario las cambie por tamaño."""
    return float(np.mean([P["cobro_camion"][(c, tamaño)] for c in CONTRATISTAS]))


def _n_camiones(m2, max_m2_camion):
    """Número entero de camiones (redondeo hacia arriba)."""
    return max(1, math.ceil(m2 / max_m2_camion))


def _hay_montaje_proximo(tareas, idx, ventana):
    """¿Hay algún montaje en `tareas[idx+1:]` dentro de [ini, ini+ventana]?
    Asume `tareas` ordenada por inicio. Implementa la regla:
    "la mantención puede aplazarse si hay un montaje cercano"."""
    cur_ini = tareas[idx]["inicio"]
    limit = cur_ini + ventana
    for j in range(idx + 1, len(tareas)):
        t = tareas[j]
        if t["inicio"] > limit:
            return False
        if t["tipo"] == "montaje":
            return True
    return False


def _costo_contratista_tarea(tarea, c, P):
    """Calcula el costo de tercerizar una tarea a un contratista específico."""
    t = tarea["tamaño"]
    m2 = tarea["m2"]
    if tarea["tipo"] == "montaje":
        n_cam = _n_camiones(m2, P["max_m2_camion"])
        return (P["cobro_fijo_montaje"][(c, t)]
                + P["cobro_camion"][(c, t)] * n_cam
                + P["cobro_m2_montaje"][(c, t)] * m2
                + P["hora_extra_m2"][(c, t)] * m2 * tarea["extra"])
    elif tarea["tipo"] == "desmontaje":
        return P["costo_desmontaje"][(c, t)]
    else:   # mantencion: cobro por día de trabajo (1 día)
        return P["costo_mantencion"][(c, t)]


def asignar(rng, tareas, P, n_equipos, day_to_month):
    """
    Asignación con capacidad limitada de contratistas (1 tarea simultánea c/u).
    Trackea costos por mes para uso en NPV.

    Reglas:
      · Montaje: debe hacerse en su día. Si ningún equipo propio ni contratista
        está disponible → TRATO PERDIDO.
      · Desmontaje: puede posponerse hasta 60 días buscando capacidad.
      · Mantención: puede posponerse hasta 90 días. Costo 0 si lo toma equipo
        propio; cobro por día si lo toma un contratista.
    """
    libre_propios = [0] * n_equipos
    libre_contr = {c: 0 for c in CONTRATISTAS}
    ocupaciones_obs = [[] for _ in range(n_equipos)]  # solo días tarea → variable comp
    bloqueados_obs  = [[] for _ in range(n_equipos)]  # tarea + buffer → ociosidad
    costo_contr = 0.0
    costo_camiones_propios = 0.0
    monthly_costo_contr = np.zeros(sc.N_MESES_OBS)
    monthly_costo_camion_propio = np.zeros(sc.N_MESES_OBS)
    n_propias = 0
    n_contr = 0
    n_perdidas = 0
    n_montajes_obs = 0
    m2_propias = 0.0
    m2_contr = 0.0
    # Tracking por TIPO de tarea (montaje / desmontaje / mantencion)
    TIPOS = ("montaje", "desmontaje", "mantencion")
    n_propias_tipo  = {t: 0 for t in TIPOS}
    n_contr_tipo    = {t: 0 for t in TIPOS}
    m2_propias_tipo = {t: 0.0 for t in TIPOS}
    m2_contr_tipo   = {t: 0.0 for t in TIPOS}
    costo_contr_tipo = {t: 0.0 for t in TIPOS}
    dias_propias_tipo = {t: 0 for t in TIPOS}   # días que el equipo dedicó a cada tipo
    perdidas_log = []
    perdidas_cids = set()
    eventos_log = []   # registro completo: cada tarea asignada con quién la hizo
    buffer_d = P["buffer_dias"]
    # Cede mantención a contratista sólo si el equipo no puede hacer
    # mantención + buffer ANTES del montaje. Con dur 1 + buffer 1, el equipo
    # queda libre al día +2, así que un montaje a +2 o más no genera conflicto.
    lookahead_mant = 1 + BUFFER_MANTENCION - 1   # = 1

    for idx_t, tarea in enumerate(tareas):
        ini = tarea["inicio"]
        if ini >= sc.TOTAL_DAYS:
            continue

        en_obs_original = (ini + tarea["duracion"] > sc.OBS_START) and (ini < sc.OBS_END)
        if tarea["tipo"] == "montaje" and en_obs_original:
            n_montajes_obs += 1

        # Buffer por tipo de tarea: mantención usa BUFFER_MANTENCION (1 día),
        # resto usa el del Excel.
        task_buffer = (BUFFER_MANTENCION if tarea["tipo"] == "mantencion"
                       else buffer_d)
        max_offset = POSTPONE_MAX[tarea["tipo"]]

        # Para mantención con montaje próximo: equipo cede, prefiere contratista
        prefer_contr = (tarea["tipo"] == "mantencion"
                        and _hay_montaje_proximo(tareas, idx_t, lookahead_mant))
        asignado = False

        for offset in range(max_offset + 1):
            try_ini = ini + offset
            fin = try_ini + tarea["duracion"]
            if try_ini >= sc.TOTAL_DAYS:
                break
            en_obs = (fin > sc.OBS_START) and (try_ini < sc.OBS_END)

            def asignar_propio():
                idx = next((k for k in range(n_equipos) if libre_propios[k] <= try_ini), None)
                if idx is None:
                    return False
                fin_bloqueado = fin + task_buffer
                libre_propios[idx] = fin_bloqueado
                if en_obs:
                    ocupaciones_obs[idx].append((max(try_ini, sc.OBS_START),
                                                  min(fin, sc.OBS_END)))
                    # Bloqueo = tarea + buffer; usado para ociosidad
                    if fin_bloqueado > sc.OBS_START:
                        bloqueados_obs[idx].append((max(try_ini, sc.OBS_START),
                                                     min(fin_bloqueado, sc.OBS_END)))
                    nonlocal n_propias, costo_camiones_propios, m2_propias
                    n_propias += 1
                    m2_propias += tarea["m2"]
                    n_propias_tipo[tarea["tipo"]] += 1
                    m2_propias_tipo[tarea["tipo"]] += tarea["m2"]
                    dias_propias_tipo[tarea["tipo"]] += tarea["duracion"]
                    eventos_log.append({
                        "cid": tarea["cid"],
                        "tipo": tarea["tipo"],
                        "tamaño": tarea["tamaño"],
                        "m2": tarea["m2"],
                        "inicio": try_ini, "fin": fin,
                        "asignado_a": f"Equipo propio #{idx+1}",
                    })
                    if tarea["tipo"] == "montaje":
                        n_cam = _n_camiones(tarea["m2"], P["max_m2_camion"])
                        cam_cost = n_cam * _truck_unit_cost(P, tarea["tamaño"])
                        costo_camiones_propios += cam_cost
                        m_idx = day_to_month[max(0, try_ini - sc.OBS_START)]
                        monthly_costo_camion_propio[m_idx] += cam_cost
                return True

            def asignar_contr():
                libres = [c for c in CONTRATISTAS if libre_contr[c] <= try_ini]
                if not libres:
                    return False
                c = libres[int(rng.integers(0, len(libres)))]
                libre_contr[c] = fin + task_buffer
                if en_obs:
                    nonlocal costo_contr, n_contr, m2_contr
                    cost = _costo_contratista_tarea(tarea, c, P)
                    costo_contr += cost
                    n_contr += 1
                    m2_contr += tarea["m2"]
                    n_contr_tipo[tarea["tipo"]] += 1
                    m2_contr_tipo[tarea["tipo"]] += tarea["m2"]
                    costo_contr_tipo[tarea["tipo"]] += cost
                    m_idx = day_to_month[max(0, try_ini - sc.OBS_START)]
                    monthly_costo_contr[m_idx] += cost
                    eventos_log.append({
                        "cid": tarea["cid"],
                        "tipo": tarea["tipo"],
                        "tamaño": tarea["tamaño"],
                        "m2": tarea["m2"],
                        "inicio": try_ini, "fin": fin,
                        "asignado_a": c,
                    })
                return True

            if prefer_contr:
                if asignar_contr() or asignar_propio():
                    asignado = True; break
            else:
                if asignar_propio() or asignar_contr():
                    asignado = True; break

        if not asignado and tarea["tipo"] == "montaje" and en_obs_original:
            n_perdidas += 1
            perdidas_log.append({"inicio": ini, "tamaño": tarea["tamaño"],
                                  "m2": tarea["m2"], "cid": tarea["cid"]})
            perdidas_cids.add(tarea["cid"])
            eventos_log.append({
                "cid": tarea["cid"], "tipo": tarea["tipo"],
                "tamaño": tarea["tamaño"], "m2": tarea["m2"],
                "inicio": ini, "fin": ini + tarea["duracion"],
                "asignado_a": "❌ PERDIDO",
            })

    return {
        "costo_contr": costo_contr,
        "costo_camiones_propios": costo_camiones_propios,
        "monthly_costo_contr": monthly_costo_contr,
        "monthly_costo_camion_propio": monthly_costo_camion_propio,
        "ocupaciones_obs": ocupaciones_obs,
        "bloqueados_obs":  bloqueados_obs,
        "n_propias": n_propias,
        "n_contr": n_contr,
        "m2_propias": m2_propias,
        "m2_contr": m2_contr,
        "n_perdidas": n_perdidas,
        "n_montajes_obs": n_montajes_obs,
        "perdidas_log": perdidas_log,
        "perdidas_cids": perdidas_cids,
        "eventos_log": eventos_log,
        "n_propias_tipo": n_propias_tipo,
        "n_contr_tipo": n_contr_tipo,
        "m2_propias_tipo": m2_propias_tipo,
        "m2_contr_tipo": m2_contr_tipo,
        "costo_contr_tipo": costo_contr_tipo,
        "dias_propias_tipo": dias_propias_tipo,
    }


# =============================================================
# 2) Costos del equipo propio (base fijo + variable prorrateado)
# =============================================================
def construir_day_to_month(semana_a_mes):
    arr = np.zeros(sc.OBS_DAYS, dtype=np.int64)
    for d in range(sc.OBS_DAYS):
        w_rel = d // 7
        year = w_rel // 52
        w_in_year = w_rel % 52
        arr[d] = year * 12 + (semana_a_mes[w_in_year] - 1)
    return arr


def total_dias_por_mes(semana_a_mes):
    arr = np.zeros(sc.N_MESES_OBS)
    for y in range(sc.HORIZON_YEARS):
        for w in range(52):
            m = y * 12 + (semana_a_mes[w] - 1)
            arr[m] += 7
    return arr


def dias_ocupados_por_mes(ocupaciones_equipo, day_to_month):
    """Días totales (calendario) ocupados por mes."""
    dias_por_mes = np.zeros(sc.N_MESES_OBS, dtype=np.int64)
    for ini, fin in ocupaciones_equipo:
        a = ini - sc.OBS_START
        b = fin - sc.OBS_START
        if a < 0: a = 0
        if b > sc.OBS_DAYS: b = sc.OBS_DAYS
        if a >= b: continue
        bc = np.bincount(day_to_month[a:b], minlength=sc.N_MESES_OBS)
        dias_por_mes += bc
    return dias_por_mes


def dias_ocupados_habiles_por_mes(ocupaciones_equipo, day_to_month, weekday_mask):
    """Días hábiles (L-V) ocupados por mes. Para cálculo de ociosidad."""
    dias_por_mes = np.zeros(sc.N_MESES_OBS, dtype=np.int64)
    for ini, fin in ocupaciones_equipo:
        a = ini - sc.OBS_START
        b = fin - sc.OBS_START
        if a < 0: a = 0
        if b > sc.OBS_DAYS: b = sc.OBS_DAYS
        if a >= b: continue
        seg_months  = day_to_month[a:b]
        seg_weekday = weekday_mask[a:b]
        habil_m = seg_months[seg_weekday]
        if habil_m.size > 0:
            dias_por_mes += np.bincount(habil_m, minlength=sc.N_MESES_OBS)
    return dias_por_mes


def trunc_normal(rng, mean, sd):
    if sd <= 0:
        return max(0.0, mean)
    return max(0.0, float(rng.normal(mean, sd)))


def costo_equipo_propio(rng, ocupaciones_equipo, P, day_to_month, dias_por_mes_total):
    """
    Devuelve también arrays mensuales (para NPV):
      base_mensual[m] = sum_roles(n × base)  (constante por mes)
      variable_mensual[m] = aporte variable de ese mes (estocástico)
    """
    ocup_mes = dias_ocupados_por_mes(ocupaciones_equipo, day_to_month)
    frac = np.where(dias_por_mes_total > 0, ocup_mes / dias_por_mes_total, 0.0)
    base_mes = sum(r["n"] * r["base"] for r in P["roles"].values())
    base_mensual = np.full(sc.N_MESES_OBS, float(base_mes))
    variable_mensual = np.zeros(sc.N_MESES_OBS)
    for r in P["roles"].values():
        n = r["n"]
        for m in range(sc.N_MESES_OBS):
            f = frac[m]
            if f <= 0: continue
            he  = trunc_normal(rng, r["he_mean"],  r["he_sd"])
            sab = trunc_normal(rng, r["sab_mean"], r["sab_sd"])
            dom = trunc_normal(rng, r["dom_mean"], r["dom_sd"])
            variable_mensual[m] += f * n * (he * r["tarifa_he"]
                                              + sab * r["bono_sab"]
                                              + dom * r["bono_dom"])
    base_total = float(base_mensual.sum())
    variable_total = float(variable_mensual.sum())
    return base_total, variable_total, ocup_mes, base_mensual, variable_mensual


# =============================================================
# 3) Evaluación de escenario y pareado A vs B
# =============================================================
def _empty_metrics(n_sims):
    return {k: np.zeros(n_sims) for k in [
        "costo_total", "costo_contr", "costo_camiones_propios",
        "costo_sueldos_base", "costo_sueldos_var",
        "ingresos_total", "npv",
        "n_propias", "n_contr", "pct_propias",
        "dias_ocup_min", "dias_ocup_max", "dias_ocup_prom",
        "dias_ociosos_prom", "dias_habiles_anuales", "pct_ociosidad",
        "n_perdidas", "pct_perdidas", "m2_perdidos",
        "costo_por_tarea_propia", "costo_por_tarea_contr",
        "costo_por_m2_propio", "costo_por_m2_contr",
        "m2_propias_anual", "m2_contr_anual",
        "costo_propio_atribuible", "utilizacion",
        # Desglose por tipo
        "m2_propio_montaje", "m2_propio_desmontaje",
        "m2_contr_montaje",  "m2_contr_desmontaje",
        "n_propio_montaje", "n_propio_desmontaje", "n_propio_mantencion",
        "n_contr_montaje",  "n_contr_desmontaje",  "n_contr_mantencion",
        "costo_propio_montaje", "costo_propio_desmontaje", "costo_propio_mantencion",
        "costo_contr_montaje",  "costo_contr_desmontaje",  "costo_contr_mantencion",
        "cpm2_propio_montaje", "cpm2_propio_desmontaje",
        "cpm2_contr_montaje",  "cpm2_contr_desmontaje",
        "cptar_propio_montaje", "cptar_propio_desmontaje", "cptar_propio_mantencion",
        "cptar_contr_montaje",  "cptar_contr_desmontaje",  "cptar_contr_mantencion",
    ]}


def _evaluar_escenario(rng, tareas, contratos_uso, P, n_equipos,
                        day_to_month, dias_mes_total, dias_habiles_mes,
                        weekday_mask_arr, uf_arr, disc_arr):
    """
    Devuelve (metrics, perdidas_log, monthly_series_dict).
    Métricas de ociosidad calculadas sobre DÍAS HÁBILES (L-V); fines de semana
    no cuentan ni en denominador ni en numerador.
    """
    R = asignar(rng, tareas, P, n_equipos, day_to_month)

    base_total = 0.0; var_total = 0.0
    monthly_base = np.zeros(sc.N_MESES_OBS)
    monthly_var  = np.zeros(sc.N_MESES_OBS)
    dias_ocup_habiles_eq = []
    for k in range(n_equipos):
        base_k, var_k, _ocup_mes_total_k, base_men_k, var_men_k = costo_equipo_propio(
            rng, R["ocupaciones_obs"][k], P, day_to_month, dias_mes_total)
        base_total += base_k; var_total += var_k
        monthly_base += base_men_k
        monthly_var  += var_men_k
        # Ociosidad usa el rango BLOQUEADO (tarea + buffer)
        ocup_habil_k = dias_ocupados_habiles_por_mes(
            R["bloqueados_obs"][k], day_to_month, weekday_mask_arr)
        dias_ocup_habiles_eq.append(float(ocup_habil_k.sum()))

    # Ingresos mensuales (excluye contratos cuyo montaje fue perdido)
    monthly_revenue = sc.revenue_mensual_obs(
        contratos_uso, R["perdidas_cids"], day_to_month, dias_mes_total, P)

    # Cash flow mensual y NPV
    monthly_cost = (R["monthly_costo_contr"]
                     + R["monthly_costo_camion_propio"]
                     + monthly_base + monthly_var)
    monthly_cf = monthly_revenue - monthly_cost
    npv = float(np.sum(monthly_cf * disc_arr))

    # Métricas de ociosidad sobre días HÁBILES
    dias_habiles_anuales = float(dias_habiles_mes.sum()) / sc.HORIZON_YEARS
    dias_ocup_h_anuales = [d / sc.HORIZON_YEARS for d in dias_ocup_habiles_eq]
    dias_ociosos_h_anuales = [dias_habiles_anuales - d for d in dias_ocup_h_anuales]

    m2_perdidos_total = sum(p["m2"] for p in R["perdidas_log"])
    costo_total_abs = (R["costo_contr"] + R["costo_camiones_propios"]
                       + base_total + var_total)
    ingresos_total = float(monthly_revenue.sum())

    # Utilización del equipo propio (días ocup hábiles / días hábiles año)
    util = (sum(dias_ocup_h_anuales)) / max(1e-9, dias_habiles_anuales * len([d for d in dias_ocup_h_anuales]))
    # Costo "atribuible" sueldos (sin camiones), prorrateado por utilización
    sueldos_atribuible = base_total * util + var_total
    # Camiones propios: SOLO aplican a montaje
    camiones_propios_total = R["costo_camiones_propios"]
    costo_propio_atribuible = sueldos_atribuible + camiones_propios_total

    # Asignar sueldos a cada tipo proporcionalmente a los DÍAS que el equipo
    # dedicó a ese tipo. Camiones van 100% a montaje.
    total_dias_propias = sum(R["dias_propias_tipo"].values())
    def _frac(tipo):
        if total_dias_propias <= 0:
            return 0.0
        return R["dias_propias_tipo"][tipo] / total_dias_propias

    costo_propio_montaje    = sueldos_atribuible * _frac("montaje")    + camiones_propios_total
    costo_propio_desmontaje = sueldos_atribuible * _frac("desmontaje")
    costo_propio_mantencion = sueldos_atribuible * _frac("mantencion")

    # Cost / m² POR TIPO. m² se cuenta solo en montaje y desmontaje
    # (mantención no "construye" m², por eso normalmente se reporta aparte).
    def _div(a, b): return a / b if b > 0 else 0.0
    cpm2_propio_montaje    = _div(costo_propio_montaje,    R["m2_propias_tipo"]["montaje"])
    cpm2_propio_desmontaje = _div(costo_propio_desmontaje, R["m2_propias_tipo"]["desmontaje"])
    cpm2_contr_montaje     = _div(R["costo_contr_tipo"]["montaje"],
                                    R["m2_contr_tipo"]["montaje"])
    cpm2_contr_desmontaje  = _div(R["costo_contr_tipo"]["desmontaje"],
                                    R["m2_contr_tipo"]["desmontaje"])

    # Cost / tarea POR TIPO
    cptar_propio_montaje    = _div(costo_propio_montaje,    R["n_propias_tipo"]["montaje"])
    cptar_propio_desmontaje = _div(costo_propio_desmontaje, R["n_propias_tipo"]["desmontaje"])
    cptar_propio_mantencion = _div(costo_propio_mantencion, R["n_propias_tipo"]["mantencion"])
    cptar_contr_montaje     = _div(R["costo_contr_tipo"]["montaje"],
                                     R["n_contr_tipo"]["montaje"])
    cptar_contr_desmontaje  = _div(R["costo_contr_tipo"]["desmontaje"],
                                     R["n_contr_tipo"]["desmontaje"])
    cptar_contr_mantencion  = _div(R["costo_contr_tipo"]["mantencion"],
                                     R["n_contr_tipo"]["mantencion"])

    # Compatibilidad: cost/tarea agregado (mantengo, deprecable)
    costo_por_tarea_propia = (costo_propio_atribuible / R["n_propias"]
                               if R["n_propias"] > 0 else 0.0)
    costo_por_tarea_contr  = (R["costo_contr"] / R["n_contr"]
                               if R["n_contr"] > 0 else 0.0)
    costo_por_m2_propio    = (costo_propio_atribuible / R["m2_propias"]
                               if R["m2_propias"] > 0 else 0.0)
    costo_por_m2_contr     = (R["costo_contr"] / R["m2_contr"]
                               if R["m2_contr"] > 0 else 0.0)

    metrics = {
        "costo_contr":            R["costo_contr"] / sc.HORIZON_YEARS,
        "costo_camiones_propios": R["costo_camiones_propios"] / sc.HORIZON_YEARS,
        "costo_sueldos_base":     base_total / sc.HORIZON_YEARS,
        "costo_sueldos_var":      var_total / sc.HORIZON_YEARS,
        "costo_total":            costo_total_abs / sc.HORIZON_YEARS,
        "ingresos_total":         ingresos_total / sc.HORIZON_YEARS,
        "npv":                    npv,
        "n_propias":              R["n_propias"] / sc.HORIZON_YEARS,
        "n_contr":                R["n_contr"] / sc.HORIZON_YEARS,
        "pct_propias":            R["n_propias"] / max(1, R["n_propias"] + R["n_contr"]),
        "dias_ocup_min":          min(dias_ocup_h_anuales),
        "dias_ocup_max":          max(dias_ocup_h_anuales),
        "dias_ocup_prom":         float(np.mean(dias_ocup_h_anuales)),
        "dias_ociosos_prom":      float(np.mean(dias_ociosos_h_anuales)),
        "dias_habiles_anuales":   dias_habiles_anuales,
        "pct_ociosidad":          float(np.mean(dias_ociosos_h_anuales)) / max(1.0, dias_habiles_anuales),
        "n_perdidas":             R["n_perdidas"] / sc.HORIZON_YEARS,
        "pct_perdidas":           R["n_perdidas"] / max(1, R["n_montajes_obs"]),
        "m2_perdidos":            m2_perdidos_total / sc.HORIZON_YEARS,
        # Unitarios agregados (deprecables — mantengo por compatibilidad)
        "costo_por_tarea_propia": costo_por_tarea_propia,
        "costo_por_tarea_contr":  costo_por_tarea_contr,
        "costo_por_m2_propio":    costo_por_m2_propio,
        "costo_por_m2_contr":     costo_por_m2_contr,
        "m2_propias_anual":       R["m2_propias"] / sc.HORIZON_YEARS,
        "m2_contr_anual":         R["m2_contr"]   / sc.HORIZON_YEARS,
        "costo_propio_atribuible": costo_propio_atribuible / sc.HORIZON_YEARS,
        "utilizacion":            util,

        # ── Desglose por TIPO de tarea (montaje / desmontaje / mantención) ──
        # m² acumulados anualizados (sólo m² "trabajados" para ese tipo)
        "m2_propio_montaje":    R["m2_propias_tipo"]["montaje"] / sc.HORIZON_YEARS,
        "m2_propio_desmontaje": R["m2_propias_tipo"]["desmontaje"] / sc.HORIZON_YEARS,
        "m2_contr_montaje":     R["m2_contr_tipo"]["montaje"] / sc.HORIZON_YEARS,
        "m2_contr_desmontaje":  R["m2_contr_tipo"]["desmontaje"] / sc.HORIZON_YEARS,
        # Conteos por tipo
        "n_propio_montaje":     R["n_propias_tipo"]["montaje"] / sc.HORIZON_YEARS,
        "n_propio_desmontaje":  R["n_propias_tipo"]["desmontaje"] / sc.HORIZON_YEARS,
        "n_propio_mantencion":  R["n_propias_tipo"]["mantencion"] / sc.HORIZON_YEARS,
        "n_contr_montaje":      R["n_contr_tipo"]["montaje"] / sc.HORIZON_YEARS,
        "n_contr_desmontaje":   R["n_contr_tipo"]["desmontaje"] / sc.HORIZON_YEARS,
        "n_contr_mantencion":   R["n_contr_tipo"]["mantencion"] / sc.HORIZON_YEARS,
        # Costos asignados por tipo (anualizados)
        "costo_propio_montaje":    costo_propio_montaje / sc.HORIZON_YEARS,
        "costo_propio_desmontaje": costo_propio_desmontaje / sc.HORIZON_YEARS,
        "costo_propio_mantencion": costo_propio_mantencion / sc.HORIZON_YEARS,
        "costo_contr_montaje":     R["costo_contr_tipo"]["montaje"] / sc.HORIZON_YEARS,
        "costo_contr_desmontaje":  R["costo_contr_tipo"]["desmontaje"] / sc.HORIZON_YEARS,
        "costo_contr_mantencion":  R["costo_contr_tipo"]["mantencion"] / sc.HORIZON_YEARS,
        # Cost / m² por tipo
        "cpm2_propio_montaje":    cpm2_propio_montaje,
        "cpm2_propio_desmontaje": cpm2_propio_desmontaje,
        "cpm2_contr_montaje":     cpm2_contr_montaje,
        "cpm2_contr_desmontaje":  cpm2_contr_desmontaje,
        # Cost / tarea por tipo
        "cptar_propio_montaje":    cptar_propio_montaje,
        "cptar_propio_desmontaje": cptar_propio_desmontaje,
        "cptar_propio_mantencion": cptar_propio_mantencion,
        "cptar_contr_montaje":     cptar_contr_montaje,
        "cptar_contr_desmontaje":  cptar_contr_desmontaje,
        "cptar_contr_mantencion":  cptar_contr_mantencion,
    }
    series_mensuales = {
        "revenue":          monthly_revenue,
        "sueldos_base":     monthly_base,
        "sueldos_var":      monthly_var,
        "contratistas":     R["monthly_costo_contr"],
        "camiones_propios": R["monthly_costo_camion_propio"],
        "cash_flow":        monthly_cf,
        "costo_total":      monthly_cost,
    }
    return metrics, R["perdidas_log"], series_mensuales, R["eventos_log"]


def correr_pareado(P, n_sims, seed_base):
    """
    Pareado (common random numbers): para cada réplica MC se genera UNA sola
    lista de tareas (rng_demanda); A y B la usan ambos. Sólo difiere el rng
    de asignación de contratista y sueldos.
    """
    rng_demanda = np.random.default_rng(seed_base)
    rng_A = np.random.default_rng(seed_base + 1000)
    rng_B = np.random.default_rng(seed_base + 2000)

    semana_a_mes = P["semana_a_mes"]
    dias_mes_total = total_dias_por_mes(semana_a_mes)
    day_to_month = construir_day_to_month(semana_a_mes)
    weekday_mask_arr = sc.weekday_mask()
    dias_habiles_mes = sc.dias_habiles_por_mes(day_to_month)
    uf_arr = sc.uf_value_array(P)
    disc_arr = sc.discount_array(P)

    rA = _empty_metrics(n_sims); rB = _empty_metrics(n_sims)
    # Mismas estructuras que `simular_demanda` para que graficar_demanda funcione tal cual.
    n_contratos = np.zeros((n_sims, sc.HORIZON_YEARS, 3), dtype=np.int64)
    m2_total    = np.zeros((n_sims, sc.HORIZON_YEARS, 3))
    n_semana    = np.zeros((n_sims, 52 * sc.HORIZON_YEARS, 3), dtype=np.int64)
    n_mes       = np.zeros((n_sims, sc.N_MESES_OBS, 3), dtype=np.int64)
    # Pérdidas por escenario × replicación × año × tamaño / mes
    perd_A = {"n_yr": np.zeros((n_sims, sc.HORIZON_YEARS, 3), dtype=np.int64),
              "m2_yr": np.zeros((n_sims, sc.HORIZON_YEARS, 3)),
              "n_mes": np.zeros((n_sims, sc.N_MESES_OBS), dtype=np.int64)}
    perd_B = {"n_yr": np.zeros((n_sims, sc.HORIZON_YEARS, 3), dtype=np.int64),
              "m2_yr": np.zeros((n_sims, sc.HORIZON_YEARS, 3)),
              "n_mes": np.zeros((n_sims, sc.N_MESES_OBS), dtype=np.int64)}
    semana_a_mes = P["semana_a_mes"]

    def _bucket(ini):
        d_rel = ini - sc.OBS_START
        w_rel = d_rel // 7
        year = w_rel // 52
        w_in_y = w_rel % 52
        mes = year * 12 + (semana_a_mes[w_in_y] - 1)
        return year, mes

    # Series mensuales detalladas (categorías) — promedio sobre réplicas
    _series_keys = ["revenue", "sueldos_base", "sueldos_var",
                    "contratistas", "camiones_propios", "cash_flow", "costo_total"]
    series_A = {k: np.zeros((n_sims, sc.N_MESES_OBS)) for k in _series_keys}
    series_B = {k: np.zeros((n_sims, sc.N_MESES_OBS)) for k in _series_keys}

    # Duración acumulada por (tipo, tamaño) para reportar promedios
    dur_sum   = {(tipo, t): 0.0 for tipo in ("montaje", "desmontaje")
                  for t in TAMANOS}
    dur_count = {k: 0 for k in dur_sum}

    # Log de eventos para visualización (sólo réplica 0 — representativa)
    eventos_A_rep0 = []
    eventos_B_rep0 = []

    for s in range(n_sims):
        contratos = generar_contratos(rng_demanda, P["lambdas"], P["growth_efectivo"])
        tareas, contratos_uso = expandir_tareas(rng_demanda, contratos, P)

        # Demanda observada + duración promedio por (tipo, tamaño)
        for tarea in tareas:
            if tarea["tipo"] in ("montaje", "desmontaje"):
                key = (tarea["tipo"], tarea["tamaño"])
                dur_sum[key]   += tarea["duracion"]
                dur_count[key] += 1
            if tarea["tipo"] != "montaje": continue
            ini = tarea["inicio"]
            if ini < sc.OBS_START or ini >= sc.OBS_END: continue
            ti = TAMANOS.index(tarea["tamaño"])
            year, mes = _bucket(ini)
            if year >= sc.HORIZON_YEARS: continue
            w_rel = (ini - sc.OBS_START) // 7
            n_contratos[s, year, ti] += 1
            m2_total[s, year, ti]    += tarea["m2"]
            n_semana[s, w_rel, ti]   += 1
            n_mes[s, mes, ti]        += 1

        mA, logA, srA, evA = _evaluar_escenario(
            rng_A, tareas, contratos_uso, P, 1, day_to_month, dias_mes_total,
            dias_habiles_mes, weekday_mask_arr, uf_arr, disc_arr)
        mB, logB, srB, evB = _evaluar_escenario(
            rng_B, tareas, contratos_uso, P, 2, day_to_month, dias_mes_total,
            dias_habiles_mes, weekday_mask_arr, uf_arr, disc_arr)
        if s == 0:
            eventos_A_rep0 = evA
            eventos_B_rep0 = evB
        for k, v in mA.items(): rA[k][s] = v
        for k, v in mB.items(): rB[k][s] = v
        for k in _series_keys:
            series_A[k][s] = srA[k]
            series_B[k][s] = srB[k]

        # Bucket de pérdidas
        for log, perd in [(logA, perd_A), (logB, perd_B)]:
            for p in log:
                if p["inicio"] < sc.OBS_START or p["inicio"] >= sc.OBS_END:
                    continue
                year, mes = _bucket(p["inicio"])
                if year >= sc.HORIZON_YEARS: continue
                ti = TAMANOS.index(p["tamaño"])
                perd["n_yr"][s, year, ti] += 1
                perd["m2_yr"][s, year, ti] += p["m2"]
                perd["n_mes"][s, mes] += 1

    demanda = {
        "n_contratos": n_contratos,
        "m2_total":    m2_total,
        "n_semana":    n_semana,
        "n_mes":       n_mes,
        "perdidas_A":  perd_A,
        "perdidas_B":  perd_B,
        "series_A":    series_A,
        "series_B":    series_B,
        "dur_promedio": {k: (dur_sum[k] / dur_count[k] if dur_count[k] > 0 else 0.0)
                          for k in dur_sum},
        "eventos_A_rep0": eventos_A_rep0,
        "eventos_B_rep0": eventos_B_rep0,
    }
    return rA, rB, demanda


# =============================================================
# 4) Reporte
# =============================================================
def pct(x, p): return float(np.percentile(x, p))
def fmt_clp(x): return f"${x:,.0f}"


def resumir(label, r, P):
    p_low, p_high = P["p_low"], P["p_high"]
    print(f"\n--- {label} ---")
    print(f"  Costo total año     : media {fmt_clp(r['costo_total'].mean())}  "
          f"mediana {fmt_clp(np.median(r['costo_total']))}  "
          f"p{int(p_low)} {fmt_clp(pct(r['costo_total'], p_low))}  "
          f"p{int(p_high)} {fmt_clp(pct(r['costo_total'], p_high))}")
    print(f"    Sueldos base      : {fmt_clp(r['costo_sueldos_base'].mean())}")
    print(f"    Sueldos variable  : media {fmt_clp(r['costo_sueldos_var'].mean())}")
    print(f"    Pagos contratistas: media {fmt_clp(r['costo_contr'].mean())}  "
          f"p{int(p_low)} {fmt_clp(pct(r['costo_contr'], p_low))}  "
          f"p{int(p_high)} {fmt_clp(pct(r['costo_contr'], p_high))}")
    print(f"  Tareas hechas       : propias {r['n_propias'].mean():.1f}  "
          f"contratista {r['n_contr'].mean():.1f}  "
          f"(%propias {r['pct_propias'].mean()*100:.1f}%)")
    print(f"  Días ocupados/equipo: prom {r['dias_ocup_prom'].mean():.1f}  "
          f"mín {r['dias_ocup_min'].mean():.1f}  máx {r['dias_ocup_max'].mean():.1f}")
    dias_anuales = sc.OBS_DAYS / sc.HORIZON_YEARS
    print(f"  Días ociosos/equipo : prom {r['dias_ociosos_prom'].mean():.1f}  "
          f"({r['dias_ociosos_prom'].mean()/dias_anuales*100:.1f}% del año)")


# =============================================================
# 5) Gráficos
# =============================================================
def graficar(rA, rB, P, out_dir: Path):
    p_low, p_high = P["p_low"], P["p_high"]

    fig, ax = plt.subplots(figsize=(10, 5))
    ax.hist(rA["costo_total"]/1e6, bins=40, alpha=0.55, color="#3b82f6", label="A: 1 equipo propio")
    ax.hist(rB["costo_total"]/1e6, bins=40, alpha=0.55, color="#ef4444", label="B: 2 equipos propios")
    ax.axvline(rA["costo_total"].mean()/1e6, color="#1e40af", linestyle="--", linewidth=1.5)
    ax.axvline(rB["costo_total"].mean()/1e6, color="#991b1b", linestyle="--", linewidth=1.5)
    ax.set_xlabel("Costo total anual (millones CLP)"); ax.set_ylabel("Frecuencia")
    ax.set_title("Distribución del costo total anual", fontweight="bold")
    ax.legend(); ax.grid(alpha=0.3, axis="y"); ax.set_axisbelow(True)
    fig.tight_layout()
    fig.savefig(out_dir / "sim_op_costo_total.png", dpi=130, bbox_inches="tight")
    plt.close(fig)

    fig, ax = plt.subplots(figsize=(10, 5))
    ax.hist(rA["dias_ociosos_prom"], bins=30, alpha=0.55, color="#3b82f6", label="A")
    ax.hist(rB["dias_ociosos_prom"], bins=30, alpha=0.55, color="#ef4444", label="B")
    ax.set_xlabel("Días ociosos promedio por equipo propio (año)"); ax.set_ylabel("Frecuencia")
    ax.set_title("Ociosidad anual de los equipos propios", fontweight="bold")
    ax.legend(); ax.grid(alpha=0.3, axis="y"); ax.set_axisbelow(True)
    fig.tight_layout()
    fig.savefig(out_dir / "sim_op_dias_ociosos.png", dpi=130, bbox_inches="tight")
    plt.close(fig)

    diff = rA["costo_total"] - rB["costo_total"]
    fig, ax = plt.subplots(figsize=(10, 5))
    ax.hist(diff/1e6, bins=40, color="#8b5cf6", alpha=0.8, edgecolor="white")
    ax.axvline(0, color="black", linewidth=1)
    ax.axvline(diff.mean()/1e6, color="#5b21b6", linestyle="--", linewidth=2,
               label=f"Media = {diff.mean()/1e6:.1f} M")
    ax.set_xlabel("Costo A − Costo B (millones CLP). >0 ⇒ conviene B (2 equipos)")
    ax.set_ylabel("Frecuencia")
    ax.set_title("Ahorro de tener 2 equipos propios vs 1", fontweight="bold")
    ax.legend(); ax.grid(alpha=0.3, axis="y"); ax.set_axisbelow(True)
    fig.tight_layout()
    fig.savefig(out_dir / "sim_op_diferencia.png", dpi=130, bbox_inches="tight")
    plt.close(fig)


# =============================================================
# 6) Escritura a Excel
# =============================================================
HEADER_FILL = PatternFill("solid", start_color="1E40AF")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
BORDER = Border(left=Side(style="thin", color="CBD5E1"),
                right=Side(style="thin", color="CBD5E1"),
                top=Side(style="thin", color="CBD5E1"),
                bottom=Side(style="thin", color="CBD5E1"))
CENTER = Alignment(horizontal="center", vertical="center")

def style_header(c):
    c.font = HEADER_FONT; c.fill = HEADER_FILL; c.alignment = CENTER; c.border = BORDER


def escribir_excel(path: Path, rA, rB, P):
    wb = load_workbook(path)
    if "Sim Operaciones" in wb.sheetnames:
        del wb["Sim Operaciones"]
    ws = wb.create_sheet("Sim Operaciones")

    p_low, p_high = P["p_low"], P["p_high"]
    ws["A1"] = "Comparación de escenarios operativos (anualizada)"
    ws["A1"].font = Font(bold=True, size=14)
    growth_txt = (f"crecimiento {P['growth_rate']*100:.1f}%/año"
                  if P["growth_active"] else "sin crecimiento")
    ws["A2"] = (f"N={P['n_sims']:,} sims · seed={P['seed']} · "
                f"warm-up {sc.WARMUP_YEARS}a + observación {sc.HORIZON_YEARS}a · "
                f"buffer {P['buffer_dias']}d · {growth_txt}")
    ws["A2"].font = Font(italic=True, color="64748B", size=10)

    headers = ["Métrica",
               "A (1 equipo): media", f"A: p{int(p_low)}", f"A: p{int(p_high)}",
               "B (2 equipos): media", f"B: p{int(p_low)}", f"B: p{int(p_high)}"]
    for j, h in enumerate(headers, start=1):
        style_header(ws.cell(row=4, column=j, value=h))

    filas = [
        ("Costo total anual (CLP)",        "costo_total",        "$#,##0"),
        ("  Sueldos base (CLP)",           "costo_sueldos_base", "$#,##0"),
        ("  Sueldos variable (CLP)",       "costo_sueldos_var",  "$#,##0"),
        ("  Pagos a contratistas",         "costo_contr",        "$#,##0"),
        ("Tareas hechas in-house",         "n_propias",          "0.0"),
        ("Tareas a contratista",           "n_contr",            "0.0"),
        ("% tareas in-house",              "pct_propias",        "0.0%"),
        ("Días ocupados/equipo prom",      "dias_ocup_prom",     "0.0"),
        ("Días ocupados mínimo",          "dias_ocup_min",      "0.0"),
        ("Días ocupados máximo",          "dias_ocup_max",      "0.0"),
        ("Días ociosos/equipo prom",       "dias_ociosos_prom",  "0.0"),
    ]
    for i, (label, k, nf) in enumerate(filas):
        r = 5 + i
        ws.cell(row=r, column=1, value=label).font = Font(bold=True)
        for j, R in enumerate([rA, rB]):
            base_col = 2 + j * 3
            for jj, val in enumerate([R[k].mean(), pct(R[k], p_low), pct(R[k], p_high)]):
                c = ws.cell(row=r, column=base_col + jj, value=float(val))
                c.number_format = nf; c.border = BORDER; c.alignment = CENTER
        ws.cell(row=r, column=1).border = BORDER

    r = 5 + len(filas) + 2
    diff = rA["costo_total"] - rB["costo_total"]
    ws.cell(row=r, column=1, value="Diferencia A − B (CLP)").font = Font(bold=True, color="5B21B6")
    ws.cell(row=r, column=2, value=float(diff.mean())).number_format = "$#,##0"
    ws.cell(row=r, column=3, value=float(pct(diff, p_low))).number_format = "$#,##0"
    ws.cell(row=r, column=4, value=float(pct(diff, p_high))).number_format = "$#,##0"
    ws.cell(row=r+1, column=1, value="P(B más barato que A)").font = Font(italic=True)
    ws.cell(row=r+1, column=2, value=float((diff > 0).mean())).number_format = "0.0%"

    # Bloque: configuración
    r_cfg = r + 4
    ws.cell(row=r_cfg, column=1, value="Configuración de la simulación").font = (
        Font(bold=True, color="1E40AF", size=12))
    cfg = [
        ("N° de iteraciones Monte Carlo", P["n_sims"], "#,##0"),
        ("Años de simulación (observados)", sc.HORIZON_YEARS, "0"),
        ("Años de warm-up", sc.WARMUP_YEARS, "0"),
        ("Buffer entre proyectos (días)", P["buffer_dias"], "0"),
        ("Crecimiento anual activado", "Sí" if P["growth_active"] else "No", None),
        ("% crecimiento anual de demanda", P["growth_rate"], "0.00%"),
    ]
    for i, (label, val, nf) in enumerate(cfg):
        rr = r_cfg + 1 + i
        ws.cell(row=rr, column=1, value=label).font = Font(bold=True)
        c = ws.cell(row=rr, column=2, value=val)
        if nf: c.number_format = nf
        c.border = BORDER; c.alignment = CENTER
        ws.cell(row=rr, column=1).border = BORDER

    for col in range(1, 8):
        ws.column_dimensions[get_column_letter(col)].width = 26 if col == 1 else 18

    wb.save(path)


# =============================================================
# Main
# =============================================================
def main():
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("proyeccion_contratos.xlsx")
    if not path.exists():
        print(f"❌ No encuentro {path}"); sys.exit(1)

    print(f"→ Cargando parámetros desde {path.name}…")
    P = cargar_parametros(path)
    configurar_horizonte(P["horizon_years"], P["warmup_years"])

    growth_txt = (f"crecimiento {P['growth_rate']*100:.1f}%/año (activo)"
                  if P["growth_active"] else "sin crecimiento")
    print(f"  λ total año (base) = {P['lambdas'].sum():.1f} contratos esperados")
    base_mensual = sum(r["n"] * r["base"] for r in P["roles"].values())
    print(f"  Costo base mensual / equipo propio = {fmt_clp(base_mensual)} "
          f"(anual {fmt_clp(base_mensual*12)})")
    print(f"  Horizonte: warm-up {sc.WARMUP_YEARS}a + observación {sc.HORIZON_YEARS}a · "
          f"buffer {P['buffer_dias']}d · {growth_txt}")
    if P["growth_active"]:
        f_ini = (1 + P["growth_efectivo"]) ** -sc.WARMUP_YEARS
        f_fin = (1 + P["growth_efectivo"]) ** (sc.HORIZON_YEARS - 1)
        print(f"    Factor λ aplicado: warm-up año -{sc.WARMUP_YEARS} → {f_ini:.2f}, "
              f"último año obs → {f_fin:.2f}")
    if not all(m[0] == 0 for m in P["m2_size"].values()):
        diagnostico_m2(P)
    for t in TAMANOS:
        dm, ds = P["duracion"][t]; em, es = P["extension"][t]
        print(f"    {t:<8}: duración {dm:.1f}±{ds:.1f}m · extensión {em:.1f}±{es:.1f}m  "
              f"(uso esperado ≈ {(dm+em):.1f} meses)")

    print(f"\n→ Simulando A vs B (pareado) — {P['n_sims']:,} réplicas…")
    rA, rB, demanda = correr_pareado(P, n_sims=P["n_sims"], seed_base=P["seed"])

    resumir("Escenario A: 1 equipo propio + contratistas", rA, P)
    resumir("Escenario B: 2 equipos propios + contratistas", rB, P)

    diff = rA["costo_total"] - rB["costo_total"]
    p_low, p_high = P["p_low"], P["p_high"]
    print("\n" + "=" * 60)
    print("COMPARACIÓN (A − B). Positivo ⇒ conviene B (2 equipos).")
    print("=" * 60)
    print(f"  Media:           {fmt_clp(diff.mean())}")
    print(f"  Mediana:         {fmt_clp(np.median(diff))}")
    print(f"  p{int(p_low)}:              {fmt_clp(pct(diff, p_low))}")
    print(f"  p{int(p_high)}:             {fmt_clp(pct(diff, p_high))}")
    print(f"  P(B más barato): {(diff > 0).mean()*100:.1f}%")

    # Tabla de demanda usada en la proyección
    n_mean = demanda["n_contratos"].mean(axis=0)
    m2_mean = demanda["m2_total"].mean(axis=0)
    print("\n" + "=" * 78)
    print("DEMANDA GENERADA EN LA SIMULACIÓN (promedio sobre réplicas, ventana obs)")
    print("=" * 78)
    hdr = f"{'Año':<6}" + "".join(f"{t+' n':>10}{t+' m²':>14}" for t in TAMANOS) \
          + f"{'TOTAL n':>10}{'TOTAL m²':>14}"
    print(hdr)
    for y in range(sc.HORIZON_YEARS):
        row = f"{y+1:<6}"
        for ti in range(3):
            row += f"{n_mean[y,ti]:>10.2f}{m2_mean[y,ti]:>14,.0f}"
        row += f"{n_mean[y].sum():>10.2f}{m2_mean[y].sum():>14,.0f}"
        print(row)
    n_total = n_mean.sum(axis=0); m2_total = m2_mean.sum(axis=0)
    row = f"{'Σ':<6}"
    for ti in range(3):
        row += f"{n_total[ti]:>10.2f}{m2_total[ti]:>14,.0f}"
    row += f"{n_total.sum():>10.2f}{m2_total.sum():>14,.0f}"
    print(row)
    n_total_all = demanda["n_contratos"].sum(axis=(1, 2))
    print(f"\n  Contratos totales por réplica: media {n_total_all.mean():.1f}  "
          f"mediana {np.median(n_total_all):.0f}  "
          f"p{int(p_low)} {pct(n_total_all, p_low):.0f}  "
          f"p{int(p_high)} {pct(n_total_all, p_high):.0f}")

    print("\n" + "=" * 60)
    print("CONFIGURACIÓN DE LA SIMULACIÓN")
    print("=" * 60)
    print(f"  N° de iteraciones Monte Carlo : {P['n_sims']:,}")
    print(f"  Años de simulación (obs)      : {sc.HORIZON_YEARS}  "
          f"(+ {sc.WARMUP_YEARS} de warm-up)")
    print(f"  Buffer entre proyectos        : {P['buffer_dias']} días")
    print(f"  Crecimiento anual activado    : {'Sí' if P['growth_active'] else 'No'}")
    print(f"  % crecimiento anual demanda   : {P['growth_rate']*100:.2f}%"
          + ("" if P["growth_active"] else "  (ignorado)"))

    print(f"\n→ Escribiendo hojas Excel ('Sim Operaciones' + 'Simulación')…")
    escribir_excel(path, rA, rB, P)
    escribir_demanda_excel(path, P, demanda)
    print(f"→ Generando gráficos (operaciones + demanda)…")
    graficar(rA, rB, P, path.parent)
    graficar_demanda(P, demanda, path.parent)

    print(f"\n✓ Listo.")


if __name__ == "__main__":
    main()
