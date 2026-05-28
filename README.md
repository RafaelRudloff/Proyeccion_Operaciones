# Simulación de operaciones — Go Modular

Modelo Monte Carlo para evaluar la estrategia operativa de Go Modular: montaje,
mantención y desmontaje de bodegas modulares bajo demanda incierta.

---

## 1. Contexto del negocio

Go Modular vende contratos de uso de bodegas modulares. Cada contrato sigue un
ciclo de vida claro:

1. **Aparición del contrato** — el cliente firma.
2. **Montaje** en sitio (días, depende del tamaño).
3. **Período de uso** (meses; cliente paga renta).
4. **Mantenciones periódicas** durante el uso (cada 6 meses).
5. **Desmontaje** al final del contrato.

Para ejecutar montaje, mantención y desmontaje, Go Modular tiene dos vías:

- **Equipo propio** (Montajistas + Supervisor) — sueldo fijo mensual, capacidad
  limitada a una tarea simultánea, costo 0 marginal por tarea (más camiones).
- **Contratistas externos** (Alca, AIPA, Arevalo) — cobran por servicio, cada
  uno puede tomar 1 tarea a la vez.

**La decisión estratégica** que el modelo evalúa: ¿conviene tener **1 equipo
propio** o **2 equipos propios**, complementado con contratistas?

---

## 2. Dinámica simulada

### 2.1 Demanda

- λ semanal por tamaño (Chico/Mediano/Grande) derivada de:
  - Proyección mensual del Excel (`Inputs!B6:D17`).
  - Pesos intra-mensuales del KDE circular (hoja `Pesos KDE`).
- Cada semana del horizonte: `N_T(w) ~ Poisson(λ_T(w) × factor_crecimiento)`.
- **Crecimiento anual compuesto** opcional aplicado por año relativo al primer
  año de observación. Warm-up años (pasado) usan factor < 1; años futuros usan
  factor ≥ 1.

### 2.2 Características del contrato

Cada contrato sortea estocásticamente:

- **Tamaño en m²** — distribución dependiente del tamaño:
  - **Chico / Mediano** (con cap superior): Normal truncada → moda en la media,
    forma unimodal.
  - **Grande** (sin cap): LogNormal trasladada → moda cerca del piso, cola larga
    (refleja "el típico Grande es cerca de 3000 m², pero pueden ocurrir
    proyectos de 10.000 m² rara vez").
- **Duración del contrato** en meses ~ `N(μ_dur, σ_dur)` truncada en 0.
- **Extensión** en meses ~ `N(μ_ext, σ_ext)` truncada en 0.
- **Atrasos** (0/1 día) sorteados independientes con `prob_extra[t]`:
  - antes del montaje (delay de start).
  - durante el montaje.
  - durante el desmontaje.

### 2.3 Tareas generadas

Por cada contrato se crean:

- 1 **Montaje** al día de aparición (más delay opcional).
- 1 **Desmontaje** `(duración + extensión)` meses después del fin del montaje.
- N **Mantenciones** (1 día cada una) espaciadas 6 meses entre el fin del
  montaje y el inicio del desmontaje.

### 2.4 Asignación de tareas

Las tareas se procesan en orden cronológico (desempate por prioridad:
montaje > desmontaje > mantención).

Para cada tarea:

1. **Equipo propio libre**: si alguno está disponible, lo toma. Queda ocupado
   hasta `fin + buffer_dias` (buffer general = 2 días) o `fin + 1` para
   mantención.
2. **Contratista libre**: si todos los equipos propios están ocupados, sortea
   un contratista (uniforme entre los disponibles, capacidad 1 c/u).
3. **Si nadie disponible**:
   - **Montaje** → **trato perdido** (cliente no atendido).
   - **Desmontaje** → puede postergar hasta 60 días.
   - **Mantención** → puede postergar hasta 90 días.

**Regla especial para mantención**: si hay un montaje próximo en los siguientes
`(1 + buffer)` días, la mantención prefiere ir a contratista para no bloquear
al equipo propio. Es la implementación de "puede aplazarse si hay un montaje".

### 2.5 Camiones

Cada montaje requiere `ceil(m² / max_m²_por_camión)` camiones (valor entero).
El costo por camión se cobra:

- Cuando **el contratista** hace el montaje: `n_camiones × cobro_camion[c,t]`.
- Cuando **Go Modular** hace el montaje: también se paga `n_camiones × costo`
  (mismo valor, ya que es costo logístico de transporte real).

Esto asegura que el costo de transporte no se subestime por hacer el montaje
in-house.

### 2.6 Costos del equipo propio

- **Base fijo mensual** (Montajistas × n + Supervisor × 1) — siempre se paga,
  haya o no proyectos.
- **Variable mensual prorrateado** por la fracción del mes que el equipo
  estuvo en proyecto:
  - Horas extra ~ `N(μ_HE, σ_HE)` (truncada en 0) × tarifa hora extra.
  - Bonos sábado ~ `N(μ_sab, σ_sab)` × valor del bono.
  - Bonos domingo/festivo ~ `N(μ_dom, σ_dom)` × valor del bono.

Los bonos por traslado **no** se consideran.

### 2.7 Costos del contratista

| Tarea       | Fórmula |
|-------------|---------|
| Montaje     | `cobro_fijo + n_camiones × cobro_camion + $/m² × m² + hora_extra_m2 × m² × extra` |
| Desmontaje  | Valor fijo por (contratista × tamaño)  |
| Mantención  | `costo_mantencion[c, t]` (1 día de trabajo) |

Donde `cobro_fijo = separación + portón + faldón` (sin la carga, que va por
camión).

---

## 3. Decisiones estratégicas evaluadas

El modelo permite responder preguntas como:

1. **¿Cuánto cuesta operar bajo el escenario A (1 equipo) vs B (2 equipos)?**
   - Tab "Resumen costos" muestra ambos escenarios con bandas p5–p95.
2. **¿Cuántos contratos se pierden por falta de capacidad?**
   - Tab "Tratos perdidos" desglosa por año × tamaño + serie temporal.
   - Decide si la oferta actual es suficiente o conviene más capacidad.
3. **¿Qué tan ocupados están los equipos propios?**
   - Tab "Operaciones" da % ociosidad, días activos por equipo.
4. **¿Cómo cambia la respuesta ante escenarios de crecimiento?**
   - Sliders en la UI permiten subir crecimiento anual o multiplicador de λ.

### 3.1 Variables de decisión configurables en la UI

| Parámetro                  | Default Excel | Rango UI |
|----------------------------|---------------|----------|
| Años de observación        | `Inputs!B33`  | 1–15 años |
| Años de warm-up            | `Inputs!B36`  | 0–6 años |
| Crecimiento anual demanda  | `Inputs!B34`  | 0–100% |
| Multiplicador λ base       | 1.0           | 0.5×–5× |

### 3.2 Variables de modelo fijas en Excel

Toda la calibración del modelo vive en `proyeccion_contratos.xlsx` (hoja
`Inputs` y `Parámetros`). La UI no las modifica; el Excel es la fuente única.

| Sección                         | Ubicación |
|---------------------------------|-----------|
| Proyección mensual base         | `Inputs!B6:D17` |
| MC: nº iteraciones, seed, p_low, p_high | `Inputs!B21:B24` |
| Pesos estacionalidad (KDE)      | hoja `Pesos KDE` |
| Buffer entre proyectos          | `Inputs!B37` |
| Tiempos montaje / desmontaje    | `Parámetros!A4:B10` |
| Costos contratista (montaje)    | `Parámetros!A13:J19` |
| Mantención de bodega (contratistas) | `Parámetros!A20:J20` |
| Costos contratista (desmontaje) | `Parámetros!A22:D27` |
| Probabilidad día extra          | `Parámetros!A31:B34` |
| Sueldos equipo (Montajista + Supervisor) | `Parámetros!A43:L46` |
| Duración + extensión por tamaño | `Parámetros!A48:C58` |
| m² por tamaño (μ, σ, min, max)  | `Parámetros!A60:E64` |
| Capacidad máxima por camión     | `Parámetros!A66:B66` |

---

## 4. Estructura del código

```
.
├── proyeccion_contratos.xlsx       Excel: parámetros + outputs
├── simular_contratos.py            Módulo de demanda (fuente única de verdad)
├── simular_operaciones.py          Comparación A vs B (importa demanda)
├── app.py                          UI Streamlit
└── sim_*.png                       Salidas gráficas
```

### Roles de los scripts

- **`simular_contratos.py`** — define el modelo de demanda completo:
  - Carga TODOS los parámetros del Excel (`cargar_parametros`).
  - Genera contratos (`generar_contratos`) y tareas (`expandir_tareas`) con
    todas las distribuciones estocásticas.
  - Tiene un `main()` que produce un reporte de proyección de demanda
    multi-año.
- **`simular_operaciones.py`** — importa todo de `simular_contratos`. Solo
  añade:
  - Asignación greedy de tareas (con capacidad de contratistas y postpone).
  - Cálculo de costos del equipo propio.
  - Comparación pareada A vs B (common random numbers).
- **`app.py`** — UI Streamlit. No modifica los módulos; aplica overrides en
  memoria al dict `P` antes de simular.

---

## 5. Cómo correrlo

### Requisitos
```bash
pip install numpy pandas openpyxl matplotlib streamlit plotly
```

### Modo CLI (solo demanda)
```bash
python simular_contratos.py
```
Imprime tablas de proyección de demanda, escribe la hoja `Simulación` en el
Excel y genera 3 PNGs.

### Modo CLI (comparación A vs B)
```bash
python simular_operaciones.py
```
Imprime resumen comparado, escribe las hojas `Simulación` y `Sim Operaciones`
del Excel y genera 6 PNGs.

### Modo web (recomendado)
```bash
streamlit run app.py
```
Abre `http://localhost:8501`. Ajusta los 4 sliders y presiona "Correr
simulación". Resultados se cachean por combinación de parámetros.

---

## 6. Métricas clave de salida

### Por escenario (A o B)

- **Costo total anual** desglosado: sueldos base, sueldos variable, camiones
  Go Modular, pagos a contratistas.
- **% tareas in-house** y **% tareas contratista**.
- **% tratos perdidos**: montajes que no pudieron ser asignados.
- **Días ocupados / ociosos por equipo**.

### Comparativa A − B

- Distribución del costo total.
- **P(B más barato que A)** — probabilidad de que el segundo equipo se
  pague solo, sobre todas las réplicas Monte Carlo.

### Demanda

- Tabla anual y mensual de contratos por tamaño (media + percentiles).
- Histograma de m² por tamaño con la distribución usada.
- Trayectoria temporal de demanda.

### Tratos perdidos

- Tabla por año × tamaño (conteo + m²).
- Línea temporal mensual de pérdidas.
- Banda anual p5–p95.

---

## 7. Supuestos clave del modelo

1. **Estacionalidad fija** año tras año (mismo patrón KDE), salvo escala por
   crecimiento.
2. **Equipos como bloque atómico**: 1 equipo = 1 tarea simultánea (no se
   subdividen 6 montajistas en 2 cuadrillas).
3. **Contratistas con capacidad 1** simultánea cada uno (3 contratistas = 3
   slots paralelos máximo).
4. **Sueldos variables proporcionales** a la fracción del mes con proyectos.
   Mes sin proyectos = no se pagan horas extra ni bonos.
5. **Tasa de recontratación NO se modela** por ahora.
6. **No se modelan ingresos**, solo costos. Las pérdidas se cuentan en número
   y m² (no en valor económico).
7. **Distribuciones**: TruncatedNormal para Chico/Mediano (m²),
   LogNormal-trasladada para Grande (m²). Normal truncada en 0 para horas
   extra y bonos.

---

## 8. Lectura del resultado típico

Para un escenario base (warm-up 2a, observación 5a, crecimiento ~10%):

- **A vs B**: B suele ser significativamente más caro porque agregar un 2°
  equipo cuesta ~$165M/año en sueldos base, mientras que solo ahorra ~$80M en
  contratistas. La conclusión cambia si se sube fuerte la demanda
  (multiplicador λ ≥ 2, o crecimiento ≥ 30%).
- **Tratos perdidos**: en steady-state son ~20% en A y ~5–10% en B (depende
  de carga). Cuando hay crecimiento agresivo, A pierde 40%+ de los montajes
  en años tardíos.
- **Sueldos** (base + variable) dominan el costo de Go Modular; pagos a
  contratistas dominan los costos variables.

---

## 9. Limitaciones conocidas

- **Asignación greedy** a contratista es uniforme — no optimiza por costo.
  Subestima el ahorro real si en la práctica se elige al contratista más
  barato para cada tarea.
- **Warm-up corto** (default 2 años) vs duraciones de contrato largas (~30 a
  47 meses) hace que el year 1 esté ligeramente subcargado. Subir warm-up a
  6+ años da una steady-state más limpia, a costo de mayor tiempo de cómputo.
- **No hay ingresos** ni reputación modelados: la pérdida de un trato grande
  cuenta solo como "trato perdido", no como pérdida económica equivalente.
