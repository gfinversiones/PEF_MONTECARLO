"""
PEF 011-12 · Sensibilidades + Simulación de Monte Carlo (Streamlit)

Archivos necesarios en el repositorio (misma carpeta):
    app.py            esta app
    modelo.py         motor de cálculo (réplica del Excel)
    PEF_011_12.xlsx   el Excel del modelo (los supuestos base se leen de acá)
    requirements.txt
"""
from __future__ import annotations

import hashlib
import io
from pathlib import Path

import altair as alt
import numpy as np
import pandas as pd
import streamlit as st

from modelo import ANIOS, buscar_tarifa, calcular, leer_excel

st.set_page_config(page_title="PEF 011-12 · Sensibilidades y Monte Carlo", page_icon="🛣️", layout="wide")

# Paleta (orden categórico fijo)
AZUL, NARANJA, AQUA, AMARILLO, MAGENTA, VERDE, VIOLETA, ROJO = (
    "#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac", "#008a17", "#6a4ce2", "#ec4647")
GRIS = "#666666"
AZUL_CLARO, AZUL_MEDIO = "#b6d5f8", "#6aabf1"

CARPETA = Path(__file__).parent
EXCEL_DEFECTO = "PEF_011_12.xlsx"


# ----------------------------------------------------------------------------
# Formato (estilo argentino: 1.234,56)
# ----------------------------------------------------------------------------
def _ar(x: float, dec: int = 0) -> str:
    s = f"{x:,.{dec}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def fmt_m(x) -> str:
    if x is None or not np.isfinite(x):
        return "—"
    return f"$ {_ar(x / 1e6)} M"


def fmt_pct(x, dec=2) -> str:
    if x is None or not np.isfinite(x):
        return "—"
    return f"{_ar(x * 100, dec)} %"


def fmt_pb(x, anio0) -> str:
    if x is None or not np.isfinite(x):
        return "No recupera"
    return f"Año {int(x)} ({anio0 + int(x) - 1})"


# ----------------------------------------------------------------------------
# Carga del Excel
# ----------------------------------------------------------------------------
@st.cache_data(show_spinner=False)
def parametros_desde_bytes(datos: bytes):
    return leer_excel(io.BytesIO(datos))


def bytes_excel_defecto() -> tuple[bytes, str] | None:
    ruta = CARPETA / EXCEL_DEFECTO
    if not ruta.exists():
        candidatos = sorted(CARPETA.glob("*.xlsx"))
        if not candidatos:
            return None
        ruta = candidatos[0]
    return ruta.read_bytes(), ruta.name


# Definición de los controles de la barra lateral: clave -> (atributo, tipo de escala)
#   "pct": el usuario ve % y el modelo usa fracción
CONTROLES = {
    "uteq": ("uteq", "num"), "uteq_adic": ("uteq_adic", "num"), "crecimiento": ("crecimiento", "pct"),
    "np_anio2": ("np_anio2", "pct"), "np_anio3": ("np_anio3", "pct"),
    "np_anio4": ("np_anio4", "pct"), "np_anio5": ("np_anio5", "pct"),
    "tarifa": ("tarifa", "num"),
    "sens_cym": ("sens_cym", "pct"), "sens_atencion": ("sens_atencion", "pct"),
    "sens_admin": ("sens_admin", "pct"), "sens_explotacion": ("sens_explotacion", "pct"),
    "sens_obras": ("sens_obras", "pct"), "sens_repav": ("sens_repav", "pct"),
    "iibb": ("iibb", "pct"), "ganancias": ("ganancias", "pct"), "deb_cred": ("deb_cred", "pct"),
    "sellos": ("sellos", "pct"), "municipales": ("municipales", "pct"),
    "pct_ded_intereses": ("pct_ded_intereses", "pct"),
    "pct_deuda": ("pct_deuda", "pct"), "tna": ("tna", "pct"), "n_cuotas": ("n_cuotas", "int"),
    "sistema": ("sistema", "int"), "gracia": ("gracia", "txt"),
    "tasa_descuento": ("tasa_descuento", "pct"), "escenario_plazo": ("escenario_plazo", "int"),
    "variante_amort": ("variante_amort", "int"),
}


def cargar_en_sesion(p):
    for clave, (attr, tipo) in CONTROLES.items():
        v = getattr(p, attr)
        if tipo == "pct":
            v = round(float(v) * 100, 6)
        elif tipo == "int":
            v = int(v)
        elif tipo == "txt":
            v = "si" if str(v).strip().upper() != "NO" else "NO"
        else:
            v = float(v)
        st.session_state["s_" + clave] = v


def cambios_desde_sesion() -> dict:
    out = {}
    for clave, (attr, tipo) in CONTROLES.items():
        v = st.session_state["s_" + clave]
        out[attr] = v / 100 if tipo == "pct" else v
    return out


# ----------------------------------------------------------------------------
# Inicialización
# ----------------------------------------------------------------------------
st.sidebar.title("Supuestos")
subido = st.sidebar.file_uploader("Excel del modelo (opcional)", type=["xlsx"],
                                  help="Si no subís nada se usa el Excel del repositorio.")
if subido is not None:
    datos, nombre = subido.getvalue(), subido.name
else:
    base = bytes_excel_defecto()
    if base is None:
        st.error(f"No encontré el Excel. Subilo desde la barra lateral o agregá {EXCEL_DEFECTO} al repositorio.")
        st.stop()
    datos, nombre = base

firma_excel = hashlib.md5(datos).hexdigest()
try:
    P = parametros_desde_bytes(datos)
except Exception as e:  # noqa: BLE001
    st.error(f"No pude leer el Excel ({e}). Verificá que tenga la misma estructura que PEF_011_12.xlsx.")
    st.stop()

if st.session_state.get("_firma_excel") != firma_excel:
    cargar_en_sesion(P)
    st.session_state["_firma_excel"] = firma_excel
    st.session_state.pop("mc", None)

if "_tarifa_pendiente" in st.session_state:
    st.session_state["s_tarifa"] = st.session_state.pop("_tarifa_pendiente")

st.sidebar.caption(f"Valores iniciales tomados de **{nombre}**. Cambialos para ver sensibilidades.")
if st.sidebar.button("↺ Restaurar valores del Excel", width="stretch"):
    cargar_en_sesion(P)
    st.rerun()

sb = st.sidebar
with sb.expander("🚗 Tránsito y peajes", expanded=True):
    st.number_input("Tránsito base (UTEQUIS)", min_value=0.0, step=100_000.0, format="%.0f", key="s_uteq")
    st.number_input("Crecimiento anual del tránsito (%)", step=0.25, format="%.2f", key="s_crecimiento")
    st.caption("Captación de peajes nuevos (% del tránsito)")
    c1, c2 = st.columns(2)
    c1.number_input("Año 2", step=5.0, format="%.1f", key="s_np_anio2")
    c2.number_input("Año 3", step=5.0, format="%.1f", key="s_np_anio3")
    c1.number_input("Año 4", step=5.0, format="%.1f", key="s_np_anio4")
    c2.number_input("Año 5 en adelante", step=5.0, format="%.1f", key="s_np_anio5")
    st.number_input("UTEQUIS peajes adicionales", min_value=0.0, step=100_000.0, format="%.0f", key="s_uteq_adic")
with sb.expander("💲 Tarifa", expanded=True):
    st.number_input("Tarifa ($ por UTEQUI, con IVA)", min_value=0.0, step=50.0, format="%.2f", key="s_tarifa")
with sb.expander("🧰 Costos operativos (OPEX)"):
    st.caption("Variación sobre los valores del Excel (%)")
    st.number_input("Conservación y mantenimiento", step=5.0, format="%.1f", key="s_sens_cym")
    st.number_input("Atención al usuario", step=5.0, format="%.1f", key="s_sens_atencion")
    st.number_input("Administración", step=5.0, format="%.1f", key="s_sens_admin")
    st.number_input("Explotación", step=5.0, format="%.1f", key="s_sens_explotacion")
with sb.expander("🏗️ Obras (CAPEX)"):
    st.caption("Variación sobre los valores del Excel (%)")
    st.number_input("Obras (puesta en valor + obligatorias)", step=5.0, format="%.1f", key="s_sens_obras")
    st.number_input("Repavimentación", step=5.0, format="%.1f", key="s_sens_repav")
with sb.expander("🧾 Impuestos"):
    st.number_input("Ingresos Brutos (%)", step=0.1, format="%.2f", key="s_iibb")
    st.number_input("Impuesto a las Ganancias (%)", step=1.0, format="%.2f", key="s_ganancias")
    st.number_input("Débitos y Créditos (%)", step=0.1, format="%.2f", key="s_deb_cred")
    st.number_input("Sellos (%)", step=0.1, format="%.2f", key="s_sellos")
    st.number_input("Tasas municipales (%)", step=0.1, format="%.2f", key="s_municipales")
    st.number_input("Tope deducción de intereses en Ganancias (%)", step=5.0, format="%.1f",
                    key="s_pct_ded_intereses")
with sb.expander("🏦 Crédito"):
    st.number_input("Deuda sobre CAPEX total (%)", min_value=0.0, step=1.0, format="%.1f", key="s_pct_deuda")
    st.number_input("Tasa (TNA, %)", min_value=0.0, step=0.25, format="%.2f", key="s_tna")
    st.number_input("Cantidad de cuotas anuales", min_value=1, max_value=20, step=1, key="s_n_cuotas")
    st.selectbox("Sistema de amortización", [1, 2], format_func=lambda v: {1: "Francés", 2: "Alemán"}[v],
                 key="s_sistema")
    st.selectbox("Año de gracia", ["si", "NO"], format_func=lambda v: "Sí" if v == "si" else "No",
                 key="s_gracia")
with sb.expander("📐 Evaluación"):
    st.number_input("Tasa de descuento VAN (%)", min_value=0.0, step=0.5, format="%.2f", key="s_tasa_descuento")
    st.selectbox("Plazo de concesión", [2, 1], format_func=lambda v: {2: "20 años", 1: "15 años"}[v],
                 key="s_escenario_plazo")
    st.selectbox("Amortización impositiva", [1, 2, 3],
                 format_func=lambda v: {1: "Obras 20 años / Rep. 5 años", 2: "Obras y Rep. 5 años",
                                        3: "Instantánea"}[v], key="s_variante_amort")

CAMBIOS = cambios_desde_sesion()
R = calcular(P, **CAMBIOS)
ANIO0 = P.anio_inicio
T_VIS = 20 if CAMBIOS["escenario_plazo"] == 2 else 15
ANIOS_VIS = R["anios"][:T_VIS]

# ----------------------------------------------------------------------------
# Encabezado: tarifa objetivo + KPIs + préstamo
# ----------------------------------------------------------------------------
st.title("PEF 011-12")
st.caption("Flujo de fondos del proyecto · Sensibilidades y simulación de Monte Carlo. "
           "Los cálculos replican las fórmulas del Excel (hojas FLUJO, IMPUESTOS, AMORTIZACIONES y PRÉSTAMO).")

with st.container(border=True):
    st.markdown("**🎯 Buscar tarifa para un objetivo**")
    c1, c2, c3 = st.columns([2, 2, 1.3], vertical_alignment="bottom")
    metrica = c1.selectbox("Indicador", ["van_vae", "tir", "van"],
                           format_func=lambda m: {"van_vae": "VAN/VAE (%)", "tir": "TIR (%)",
                                                  "van": "VAN ($ M)"}[m])
    defecto_obj = {"van_vae": 12.0, "tir": 20.0, "van": 0.0}[metrica]
    objetivo = c2.number_input("Valor objetivo", value=defecto_obj, step=0.5, key=f"obj_{metrica}")
    if c3.button("Calcular tarifa", type="primary", width="stretch"):
        obj = objetivo * 1e6 if metrica == "van" else objetivo / 100
        sin_tarifa = {k: v for k, v in CAMBIOS.items() if k != "tarifa"}
        t = buscar_tarifa(P, metrica, obj, **sin_tarifa)
        if t is None:
            st.warning("No encontré una tarifa entre $100 y $100.000 que alcance ese objetivo.")
        else:
            st.session_state["_tarifa_pendiente"] = round(t, 4)
            st.rerun()

col_kpi, col_pres = st.columns([3, 1.25])
with col_kpi:
    k1, k2, k3 = st.columns(3)
    k1.metric("Tarifa", f"$ {_ar(CAMBIOS['tarifa'], 2)}",
              delta=None if abs(CAMBIOS["tarifa"] - P.tarifa) < 1e-6
              else f"{_ar((CAMBIOS['tarifa'] / P.tarifa - 1) * 100, 1)} % vs Excel")
    k2.metric("TIR nominal", fmt_pct(R["tir"][0]))
    k3.metric("TIR modificada", fmt_pct(R["tirm"][0]))
    k4, k5, k6 = st.columns(3)
    k4.metric(f"VAN ({fmt_pct(CAMBIOS['tasa_descuento'], 1)})", fmt_m(R["van"][0]))
    k5.metric("VAN / VAE", fmt_pct(R["van_vae"][0]))
    k6.metric("Payback", fmt_pb(R["payback"][0], ANIO0))
with col_pres:
    pr = R["prestamo"]
    with st.container(border=True):
        sistema_txt = "Francés" if CAMBIOS["sistema"] == 1 else "Alemán"
        st.markdown("**🏦 Préstamo**")
        st.markdown(
            f"Monto: **{fmt_m(pr['monto'][0])}** ({fmt_pct(CAMBIOS['pct_deuda'], 0)} del CAPEX)  \n"
            f"Tasa (TNA): **{fmt_pct(CAMBIOS['tna'])}**  \n"
            f"Sistema: **{sistema_txt}**, {CAMBIOS['n_cuotas']} cuotas anuales  \n"
            f"Gracia: **{'Sí (1 año, interés capitalizado)' if CAMBIOS['gracia'] == 'si' else 'No'}**  \n"
            f"Primera cuota: **{fmt_m(pr['cuotas'][0, 0])}**  \n"
            f"Intereses totales: **{fmt_m(pr['intereses'][0].sum())}**")


# ----------------------------------------------------------------------------
# Helpers de gráficos
# ----------------------------------------------------------------------------
def df_largo(series: dict, anios) -> pd.DataFrame:
    filas = []
    for nombre, vals in series.items():
        for a, v in zip(anios, vals):
            filas.append({"Año": str(a), "Concepto": nombre, "Monto ($ M)": v / 1e6})
    return pd.DataFrame(filas)


def barras_apiladas(series: dict, colores: list[str], titulo: str):
    df = df_largo(series, ANIOS_VIS)
    orden = list(series.keys())
    df["orden"] = df["Concepto"].map({k: i for i, k in enumerate(orden)})
    return (
        alt.Chart(df, title=titulo)
        .mark_bar(stroke="white", strokeWidth=1, cornerRadiusTopLeft=2, cornerRadiusTopRight=2)
        .encode(
            x=alt.X("Año:N", title=None, axis=alt.Axis(labelAngle=-45)),
            y=alt.Y("sum(Monto ($ M)):Q", title="$ M", axis=alt.Axis(format=",.0f")),
            color=alt.Color("Concepto:N", scale=alt.Scale(domain=orden, range=colores),
                            legend=alt.Legend(orient="bottom", title=None)),
            order=alt.Order("orden:Q"),
            tooltip=["Año", "Concepto", alt.Tooltip("Monto ($ M):Q", format=",.0f")],
        )
        .properties(height=340)
    )


def grafico_flujo():
    df = pd.DataFrame({"Año": ANIOS_VIS.astype(str), "Flujo neto": R["flujo"][0, :T_VIS] / 1e6,
                       "Acumulado": R["acumulado"][0, :T_VIS] / 1e6})
    df["Signo"] = np.where(df["Flujo neto"] >= 0, "Positivo", "Negativo")
    base = alt.Chart(df).encode(x=alt.X("Año:N", title=None, axis=alt.Axis(labelAngle=-45)))
    barras = base.mark_bar(cornerRadiusTopLeft=2, cornerRadiusTopRight=2, size=18).encode(
        y=alt.Y("Flujo neto:Q", title="$ M", axis=alt.Axis(format=",.0f")),
        color=alt.Color("Signo:N", scale=alt.Scale(domain=["Positivo", "Negativo"], range=[AZUL, ROJO]),
                        legend=alt.Legend(orient="bottom", title="Flujo neto")),
        tooltip=["Año", alt.Tooltip("Flujo neto:Q", format=",.0f", title="Flujo neto ($ M)"),
                 alt.Tooltip("Acumulado:Q", format=",.0f", title="Acumulado ($ M)")],
    )
    linea = base.mark_line(color=GRIS, strokeWidth=2, point=alt.OverlayMarkDef(color=GRIS, size=40)).encode(
        y="Acumulado:Q",
        tooltip=["Año", alt.Tooltip("Acumulado:Q", format=",.0f", title="Acumulado ($ M)")])
    cero = alt.Chart(pd.DataFrame({"y": [0]})).mark_rule(color="#bbbbbb").encode(y="y:Q")
    return (barras + linea + cero).properties(
        height=360, title=alt.Title("Flujo neto (barras) y acumulado (línea gris), $ M"))


# ----------------------------------------------------------------------------
# Pestañas
# ----------------------------------------------------------------------------
tab_flujo, tab_tabla, tab_tornado, tab_mc = st.tabs(
    ["📈 Flujo de fondos", "📋 Tabla anual", "🌪️ Sensibilidad (tornado)", "🎲 Monte Carlo"])

with tab_flujo:
    st.altair_chart(grafico_flujo(), width="stretch")
    c1, c2 = st.columns(2)
    egresos = {
        "Obras": (R["obras_pv"] + R["obras_ob"])[0, :T_VIS],
        "Repavimentación": R["repav"][0, :T_VIS],
        "OPEX": R["opex"][0, :T_VIS],
        "Impuestos": R["impuestos"][0, :T_VIS],
        "Deuda": R["deuda"][0, :T_VIS],
        "Garantías": R["garantias"][0, :T_VIS],
    }
    ingresos = {
        "Peajes": (R["peajes"] + R["peajes_adic"])[0, :T_VIS],
        "Otros ingresos": R["otros"][0, :T_VIS],
        "Crédito": R["ingreso_credito"][0, :T_VIS],
    }
    c1.altair_chart(barras_apiladas(egresos, [AZUL, NARANJA, AQUA, AMARILLO, MAGENTA, VERDE], "Egresos ($ M)"),
                    width="stretch")
    c2.altair_chart(barras_apiladas(ingresos, [AZUL, NARANJA, AQUA], "Ingresos ($ M)"), width="stretch")


def tabla_anual() -> pd.DataFrame:
    filas = {
        "Peajes": R["peajes"] + R["peajes_adic"], "Otros ingresos": R["otros"],
        "Ingreso crédito LP": R["ingreso_credito"], "TOTAL INGRESOS": R["total_ingresos"],
        "Conservación y mantenimiento": R["cym"], "Atención al usuario": R["atencion"],
        "Administración": R["administracion"], "Explotación": R["explotacion"],
        "Amortización de la deuda": R["deuda"], "IVA a pagar": R["iva_pago"],
        "Impuesto a las Ganancias": R["ganancias"], "Ingresos Brutos": R["iibb"],
        "Tasas municipales": R["municipales"], "Sellos": R["sellos"], "Débitos y créditos": R["debcred"],
        "Garantías": R["garantias"], "Obras de puesta en valor": R["obras_pv"],
        "Obras obligatorias": R["obras_ob"], "Repavimentación": R["repav"], "TOTAL CAPEX": R["capex"],
        "FLUJO NETO": R["flujo"], "FLUJO ACUMULADO": R["acumulado"],
    }
    df = pd.DataFrame({k: v[0, :T_VIS] / 1e6 for k, v in filas.items()}, index=ANIOS_VIS).T
    df.columns = [str(c) for c in df.columns]
    df["Total"] = df.sum(axis=1)
    df.loc["FLUJO ACUMULADO", "Total"] = np.nan
    return df


def a_excel(hojas: dict[str, pd.DataFrame]) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for nombre, df in hojas.items():
            df.to_excel(w, sheet_name=nombre[:31])
    return buf.getvalue()


with tab_tabla:
    st.markdown("Montos en **millones de pesos** (con IVA, como en la hoja FLUJO).")
    tabla = tabla_anual()
    st.dataframe(tabla.style.format(lambda v: "" if pd.isna(v) else _ar(v, 0)), width="stretch", height=780)
    st.download_button("⬇️ Descargar tabla (Excel)", a_excel({"Flujo anual ($ M)": tabla}),
                       file_name="PEF_flujo_anual.xlsx")


# ---------------------------- Tornado ----------------------------
with tab_tornado:
    st.markdown("Cada barra muestra cuánto cambia el indicador al mover **una sola variable** "
                "entre su valor bajo y alto, dejando el resto como en la barra lateral.")
    ind = st.radio("Indicador", ["van", "tir", "van_vae"], horizontal=True,
                   format_func=lambda m: {"van": "VAN", "tir": "TIR", "van_vae": "VAN/VAE"}[m])
    C = CAMBIOS
    opex_keys = ["sens_cym", "sens_atencion", "sens_admin", "sens_explotacion"]
    casos = [
        ("Tarifa ±10 %", {"tarifa": C["tarifa"] * 0.9}, {"tarifa": C["tarifa"] * 1.1}),
        ("Tránsito base ±10 %", {"uteq": C["uteq"] * 0.9}, {"uteq": C["uteq"] * 1.1}),
        ("Crecimiento del tránsito ±1 p.p.", {"crecimiento": C["crecimiento"] - 0.01},
         {"crecimiento": C["crecimiento"] + 0.01}),
        ("Obras ±20 %", {"sens_obras": C["sens_obras"] - 0.2}, {"sens_obras": C["sens_obras"] + 0.2}),
        ("Repavimentación ±20 %", {"sens_repav": C["sens_repav"] - 0.2}, {"sens_repav": C["sens_repav"] + 0.2}),
        ("OPEX ±15 %", {k: C[k] - 0.15 for k in opex_keys}, {k: C[k] + 0.15 for k in opex_keys}),
        ("Ganancias ±5 p.p.", {"ganancias": C["ganancias"] - 0.05}, {"ganancias": C["ganancias"] + 0.05}),
        ("TNA del crédito ±2 p.p.", {"tna": max(C["tna"] - 0.02, 0)}, {"tna": C["tna"] + 0.02}),
        ("Tasa de descuento ±2 p.p.", {"tasa_descuento": C["tasa_descuento"] - 0.02},
         {"tasa_descuento": C["tasa_descuento"] + 0.02}),
    ]
    base_val = float(R[ind][0])
    filas = []
    for nombre_c, bajo, alto in casos:
        vb = float(calcular(P, **{**C, **bajo})[ind][0])
        va = float(calcular(P, **{**C, **alto})[ind][0])
        filas.append({"Variable": nombre_c, "Bajo": vb, "Alto": va, "Rango": abs(va - vb)})
    tdf = pd.DataFrame(filas).sort_values("Rango", ascending=False)
    escala = 1e6 if ind == "van" else 0.01
    unidad = "$ M" if ind == "van" else "%"
    largo = []
    for _, f in tdf.iterrows():
        for lado, v in (("Valor bajo de la variable", f["Bajo"]), ("Valor alto de la variable", f["Alto"])):
            largo.append({"Variable": f["Variable"], "Lado": lado, "desde": base_val / escala,
                          "hasta": v / escala, "Resultado": v / escala})
    ldf = pd.DataFrame(largo)
    orden_var = list(tdf["Variable"])
    ch = (
        alt.Chart(ldf)
        .mark_bar(height=16, cornerRadius=2)
        .encode(
            y=alt.Y("Variable:N", sort=orden_var, title=None, axis=alt.Axis(labelLimit=300)),
            x=alt.X("desde:Q", title=f"{ {'van': 'VAN', 'tir': 'TIR', 'van_vae': 'VAN/VAE'}[ind]} ({unidad})",
                    axis=alt.Axis(format=",.0f" if ind == "van" else ",.1f"), scale=alt.Scale(zero=False)),
            x2="hasta:Q",
            color=alt.Color("Lado:N", scale=alt.Scale(domain=["Valor bajo de la variable",
                                                              "Valor alto de la variable"],
                                                      range=[NARANJA, AZUL]),
                            legend=alt.Legend(orient="bottom", title=None)),
            tooltip=["Variable", "Lado", alt.Tooltip("Resultado:Q", format=",.2f", title=unidad)],
        )
    )
    regla = alt.Chart(pd.DataFrame({"x": [base_val / escala]})).mark_rule(color=GRIS, strokeDash=[4, 3]).encode(
        x="x:Q")
    st.altair_chart((ch + regla).properties(height=40 * len(casos) + 60,
                                            title=f"Caso base: {fmt_m(base_val) if ind == 'van' else fmt_pct(base_val)}"),
                    width="stretch")
    vista = tdf.copy()
    if ind == "van":
        vista["Bajo"], vista["Alto"], vista["Rango"] = [vista[c].map(fmt_m) for c in ("Bajo", "Alto", "Rango")]
    else:
        vista["Bajo"], vista["Alto"] = vista["Bajo"].map(fmt_pct), vista["Alto"].map(fmt_pct)
        vista["Rango"] = vista["Rango"].map(lambda v: f"{_ar(v * 100, 2)} p.p.")
    st.dataframe(vista, hide_index=True, width="stretch")


# ---------------------------- Monte Carlo ----------------------------
VARIABLES_MC = [
    # clave, nombre, unidad, activa, distribución, mín, más probable, máx
    ("transito", "Tránsito base (UTEQUIS)", "% sobre base", True, "Triangular", -15.0, 0.0, 10.0),
    ("crecimiento", "Crecimiento anual del tránsito", "± p.p.", True, "Triangular", -2.0, 0.0, 1.5),
    ("captacion", "Captación peajes nuevos (años 2-5)", "% sobre base", False, "PERT", -15.0, 0.0, 5.0),
    ("tarifa", "Tarifa real (atraso tarifario)", "% sobre base", False, "Triangular", -20.0, -5.0, 0.0),
    ("obras", "Sobrecosto de obras", "% adicional", True, "Triangular", -5.0, 0.0, 25.0),
    ("repav", "Sobrecosto de repavimentación", "% adicional", True, "Triangular", -5.0, 0.0, 20.0),
    ("opex", "Variación del OPEX (todos los rubros)", "% adicional", True, "Triangular", -5.0, 0.0, 15.0),
    ("tna", "Tasa del crédito (TNA)", "± p.p.", False, "Uniforme", -1.0, 0.0, 3.0),
]
DISTRIBUCIONES = ["Triangular", "PERT", "Normal", "Uniforme"]


def tabla_mc_defecto() -> pd.DataFrame:
    return pd.DataFrame(
        [{"clave": c, "Variable": n, "Unidad": u, "Activa": a, "Distribución": d,
          "Mínimo": lo, "Más probable": mo, "Máximo": hi} for c, n, u, a, d, lo, mo, hi in VARIABLES_MC])


def muestrear(rng, dist, lo, mo, hi, n):
    lo, mo, hi = float(lo), float(mo), float(hi)
    if hi < lo:
        lo, hi = hi, lo
    mo = min(max(mo, lo), hi)
    if hi - lo < 1e-12:
        return np.full(n, mo)
    if dist == "Triangular":
        return rng.triangular(lo, mo, hi, n)
    if dist == "PERT":
        a = 1 + 4 * (mo - lo) / (hi - lo)
        b = 1 + 4 * (hi - mo) / (hi - lo)
        return lo + rng.beta(a, b, n) * (hi - lo)
    if dist == "Normal":  # Mín y Máx se interpretan como P5 y P95
        return rng.normal(mo, (hi - lo) / (2 * 1.6449), n)
    return rng.uniform(lo, hi, n)


def correr_mc(tabla: pd.DataFrame, n: int, semilla: int, vol_pp: float) -> dict:
    rng = np.random.default_rng(semilla)
    C = CAMBIOS
    kw = dict(C)
    muestras = {}
    for _, f in tabla.iterrows():
        if not bool(f["Activa"]):
            continue
        x = muestrear(rng, f["Distribución"], f["Mínimo"], f["Más probable"], f["Máximo"], n)
        muestras[f"{f['Variable']} ({f['Unidad']})"] = x
        c = f["clave"]
        if c == "transito":
            kw["factor_transito"] = 1 + x / 100
        elif c == "crecimiento":
            kw["crecimiento"] = C["crecimiento"] + x / 100
        elif c == "captacion":
            for k in ("np_anio2", "np_anio3", "np_anio4", "np_anio5"):
                kw[k] = C[k] * (1 + x / 100)
        elif c == "tarifa":
            kw["tarifa"] = C["tarifa"] * (1 + x / 100)
        elif c == "obras":
            kw["sens_obras"] = C["sens_obras"] + x / 100
        elif c == "repav":
            kw["sens_repav"] = C["sens_repav"] + x / 100
        elif c == "opex":
            for k in ("sens_cym", "sens_atencion", "sens_admin", "sens_explotacion"):
                kw[k] = C[k] + x / 100
        elif c == "tna":
            kw["tna"] = np.maximum(C["tna"] + x / 100, 0)
    if vol_pp > 0:
        kw["shock_crecimiento"] = rng.normal(0, vol_pp / 100, (n, ANIOS))
    r = calcular(P, n=n, **kw)
    salidas = pd.DataFrame({
        "TIR": r["tir"], "TIR modificada": r["tirm"], "VAN ($ M)": r["van"] / 1e6,
        "VAN/VAE": r["van_vae"], "Payback (año)": r["payback"]})
    entradas = pd.DataFrame(muestras)
    return dict(salidas=salidas, entradas=entradas, acumulado=r["acumulado"][:, :T_VIS] / 1e6,
                n=n, semilla=semilla, vol=vol_pp, tabla=tabla.copy())


def firma_base() -> str:
    return hashlib.md5(repr(sorted(CAMBIOS.items())).encode()).hexdigest()


def percentiles(s: pd.Series, ps=(5, 10, 25, 50, 75, 90, 95)):
    v = s.dropna().to_numpy()
    return {f"P{p}": (np.percentile(v, p) if len(v) else np.nan) for p in ps}


def histograma(df: pd.DataFrame, col: str, titulo: str, fmt: str, base_val: float, escala: float, eje: str):
    v = df[col].dropna() / escala
    if v.empty:
        return None
    p5, p50, p95 = np.percentile(v, [5, 50, 95])
    hist = (
        alt.Chart(pd.DataFrame({"v": v}))
        .mark_bar(color=AZUL, cornerRadiusTopLeft=2, cornerRadiusTopRight=2, stroke="white", strokeWidth=1)
        .encode(x=alt.X("v:Q", bin=alt.Bin(maxbins=45), title=eje, axis=alt.Axis(format=fmt)),
                y=alt.Y("count():Q", title="Escenarios"),
                tooltip=[alt.Tooltip("v:Q", bin=alt.Bin(maxbins=45), title=eje, format=fmt),
                         alt.Tooltip("count():Q", title="Escenarios")])
    )
    marcas = pd.DataFrame({"x": [p5, p50, p95, base_val / escala],
                           "Referencia": ["P5", "P50 (mediana)", "P95", "Caso base"]})
    reglas = (
        alt.Chart(marcas).mark_rule(strokeWidth=2)
        .encode(x="x:Q",
                color=alt.Color("Referencia:N",
                                scale=alt.Scale(domain=["P5", "P50 (mediana)", "P95", "Caso base"],
                                                range=[NARANJA, VIOLETA, NARANJA, GRIS]),
                                legend=alt.Legend(orient="bottom", title=None)),
                strokeDash=alt.StrokeDash("Referencia:N",
                                          scale=alt.Scale(domain=["P5", "P50 (mediana)", "P95", "Caso base"],
                                                          range=[[6, 3], [1, 0], [6, 3], [2, 2]]),
                                          legend=None),
                tooltip=["Referencia", alt.Tooltip("x:Q", format=fmt, title=eje)])
    )
    return (hist + reglas).properties(height=300, title=titulo)


with tab_mc:
    st.markdown(
        "La simulación sortea miles de escenarios combinando las variables inciertas de la tabla. "
        "Los valores son **desvíos sobre el caso actual de la barra lateral**, que queda como centro. "
        "En la distribución *Normal*, Mínimo y Máximo se toman como los percentiles 5 y 95.")
    if "tabla_mc" not in st.session_state:
        st.session_state["tabla_mc"] = tabla_mc_defecto()
    tabla_ed = st.data_editor(
        st.session_state["tabla_mc"], hide_index=True, width="stretch", key="editor_mc",
        disabled=["clave", "Variable", "Unidad"],
        column_order=["Activa", "Variable", "Unidad", "Distribución", "Mínimo", "Más probable", "Máximo"],
        column_config={
            "Activa": st.column_config.CheckboxColumn(width="small"),
            "Distribución": st.column_config.SelectboxColumn(options=DISTRIBUCIONES, required=True),
            "Mínimo": st.column_config.NumberColumn(format="%.1f"),
            "Más probable": st.column_config.NumberColumn(format="%.1f"),
            "Máximo": st.column_config.NumberColumn(format="%.1f"),
        })
    c1, c2, c3, c4 = st.columns([1.4, 1, 1.4, 1.2], vertical_alignment="bottom")
    n_sims = c1.select_slider("Cantidad de simulaciones", options=[1000, 2000, 5000, 10000, 20000, 50000],
                              value=5000)
    semilla = c2.number_input("Semilla", min_value=0, value=42, step=1,
                              help="Con la misma semilla se repiten exactamente los resultados.")
    vol = c3.number_input("Volatilidad año a año del crecimiento (desvío, p.p.)", min_value=0.0, value=1.0,
                          step=0.25, help="Agrega un shock aleatorio independiente al crecimiento de cada año. "
                                          "Poné 0 para usar un único crecimiento por escenario.")
    correr = c4.button("▶ Correr simulación", type="primary", width="stretch")
    c_reset, _ = st.columns([1, 4])
    if c_reset.button("Restablecer tabla"):
        st.session_state["tabla_mc"] = tabla_mc_defecto()
        st.session_state.pop("editor_mc", None)
        st.rerun()

    if correr:
        with st.spinner("Simulando…"):
            res = correr_mc(tabla_ed, int(n_sims), int(semilla), float(vol))
            res["firma"] = firma_base()
            res["base"] = {k: float(R[k][0]) for k in ("tir", "tirm", "van", "van_vae", "payback")}
            st.session_state["mc"] = res
            st.session_state.pop("mc_excel", None)

    mc = st.session_state.get("mc")
    if mc is None:
        st.info("Configurá las variables y presioná **Correr simulación**.")
    else:
        if mc["firma"] != firma_base():
            st.warning("Cambiaste supuestos en la barra lateral después de simular. "
                       "Volvé a correr la simulación para actualizar los resultados.")
        S = mc["salidas"]
        b = mc["base"]
        tasa = CAMBIOS["tasa_descuento"]
        p_van_neg = (S["VAN ($ M)"] < 0).mean()
        tir_valida = S["TIR"].dropna()
        p_tir_baja = (tir_valida < tasa).mean() if len(tir_valida) else np.nan
        pt = percentiles(S["TIR"])
        pv = percentiles(S["VAN ($ M)"])
        st.markdown(f"**{_ar(mc['n'])} escenarios simulados** · semilla {mc['semilla']}")
        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("TIR mediana (P50)", fmt_pct(pt["P50"]), help="Rango P5 – P95 debajo")
        m1.caption(f"P5 {fmt_pct(pt['P5'])} · P95 {fmt_pct(pt['P95'])}")
        m2.metric("VAN mediano (P50)", fmt_m(pv["P50"] * 1e6))
        m2.caption(f"P5 {fmt_m(pv['P5'] * 1e6)} · P95 {fmt_m(pv['P95'] * 1e6)}")
        m3.metric("Probabilidad VAN < 0", fmt_pct(p_van_neg, 1))
        m4.metric(f"Prob. TIR < {fmt_pct(tasa, 1)}", fmt_pct(p_tir_baja, 1))
        pb_med = np.nanmedian(S["Payback (año)"]) if S["Payback (año)"].notna().any() else np.nan
        m5.metric("Payback mediano", f"Año {int(pb_med)}" if np.isfinite(pb_med) else "No recupera")
        m5.caption((f"({ANIO0 + int(pb_med) - 1}) · " if np.isfinite(pb_med) else "") + f"No recupera en {fmt_pct(S['Payback (año)'].isna().mean(), 1)} de los escenarios")

        g1, g2 = st.columns(2)
        h1 = histograma(S, "TIR", "Distribución de la TIR", ".1f", b["tir"], 0.01, "TIR (%)")
        h2 = histograma(S, "VAN ($ M)", "Distribución del VAN ($ M)", ",.0f", b["van"] / 1e6, 1, "VAN ($ M)")
        if h1 is not None:
            g1.altair_chart(h1, width="stretch")
        if h2 is not None:
            g2.altair_chart(h2, width="stretch")

        g3, g4 = st.columns(2)
        # Curva S del VAN
        vs = np.sort(S["VAN ($ M)"].dropna().to_numpy())
        idx = np.linspace(0, len(vs) - 1, min(len(vs), 400)).astype(int)
        cdf = pd.DataFrame({"VAN ($ M)": vs[idx], "Probabilidad": (idx + 1) / len(vs)})
        curva = (
            alt.Chart(cdf, title="Probabilidad acumulada del VAN (curva S)")
            .mark_line(color=AZUL, strokeWidth=2)
            .encode(x=alt.X("VAN ($ M):Q", axis=alt.Axis(format=",.0f")),
                    y=alt.Y("Probabilidad:Q", axis=alt.Axis(format=".0%"), title="Prob. de que el VAN sea ≤ x"),
                    tooltip=[alt.Tooltip("VAN ($ M):Q", format=",.0f"),
                             alt.Tooltip("Probabilidad:Q", format=".1%")])
        )
        cero_v = alt.Chart(pd.DataFrame({"x": [0]})).mark_rule(color=ROJO, strokeDash=[4, 3]).encode(x="x:Q")
        g3.altair_chart((curva + cero_v).properties(height=300), width="stretch")

        # Abanico del flujo acumulado
        acu = mc["acumulado"][:, :T_VIS]
        q = np.percentile(acu, [5, 25, 50, 75, 95], axis=0)
        anios_txt = [str(a) for a in ANIOS_VIS[:acu.shape[1]]]
        fan = pd.DataFrame({"Año": anios_txt, "P5": q[0], "P25": q[1], "P50": q[2], "P75": q[3], "P95": q[4],
                            "Caso base": R["acumulado"][0, :acu.shape[1]] / 1e6})
        bf = alt.Chart(fan).encode(x=alt.X("Año:N", title=None, axis=alt.Axis(labelAngle=-45)))
        tt = ["Año"] + [alt.Tooltip(c + ":Q", format=",.0f") for c in ("P5", "P25", "P50", "P75", "P95", "Caso base")]
        banda90 = bf.mark_area(color=AZUL_CLARO, opacity=0.8).encode(
            y=alt.Y("P5:Q", title="$ M", axis=alt.Axis(format=",.0f")), y2="P95:Q", tooltip=tt)
        banda50 = bf.mark_area(color=AZUL_MEDIO, opacity=0.8).encode(y="P25:Q", y2="P75:Q", tooltip=tt)
        med = bf.mark_line(color=AZUL, strokeWidth=2).encode(y="P50:Q", tooltip=tt)
        basel = bf.mark_line(color=GRIS, strokeWidth=2, strokeDash=[4, 3]).encode(y="Caso base:Q", tooltip=tt)
        g4.altair_chart((banda90 + banda50 + med + basel).properties(
            height=300, title="Flujo acumulado ($ M): rango de escenarios"), width="stretch")
        g4.caption("Línea azul: mediana · banda oscura: P25–P75 · banda clara: P5–P95 · línea gris punteada: caso base")

        # Importancia de cada variable
        E = mc["entradas"]
        if not E.empty:
            vv = S["VAN ($ M)"]
            imp = pd.DataFrame({
                "Variable": E.columns,
                "Correlación con el VAN": [E[c].rank().corr(vv.rank()) for c in E.columns]})
            imp = imp.dropna().sort_values("Correlación con el VAN", key=np.abs, ascending=False)
            imp["Efecto"] = np.where(imp["Correlación con el VAN"] >= 0, "Sube el VAN", "Baja el VAN")
            ich = (
                alt.Chart(imp, title="¿Qué variable explica más la incertidumbre del VAN? (correlación de rangos)")
                .mark_bar(cornerRadius=2)
                .encode(y=alt.Y("Variable:N", sort=list(imp["Variable"]), title=None,
                                axis=alt.Axis(labelLimit=360)),
                        x=alt.X("Correlación con el VAN:Q", scale=alt.Scale(domain=[-1, 1]),
                                axis=alt.Axis(format=".1f")),
                        color=alt.Color("Efecto:N", scale=alt.Scale(domain=["Sube el VAN", "Baja el VAN"],
                                                                     range=[AZUL, ROJO]),
                                        legend=alt.Legend(orient="bottom", title=None)),
                        tooltip=["Variable", alt.Tooltip("Correlación con el VAN:Q", format=".2f")])
                .properties(height=alt.Step(38))
            )
            st.altair_chart(ich, width="stretch")

        # Tabla de percentiles
        resumen = pd.DataFrame({
            "TIR": {k: fmt_pct(v) for k, v in percentiles(S["TIR"]).items()},
            "TIR modificada": {k: fmt_pct(v) for k, v in percentiles(S["TIR modificada"]).items()},
            "VAN": {k: fmt_m(v * 1e6) for k, v in percentiles(S["VAN ($ M)"]).items()},
            "VAN/VAE": {k: fmt_pct(v) for k, v in percentiles(S["VAN/VAE"]).items()},
        })
        resumen.loc["Media"] = [fmt_pct(S["TIR"].mean()), fmt_pct(S["TIR modificada"].mean()),
                                fmt_m(S["VAN ($ M)"].mean() * 1e6), fmt_pct(S["VAN/VAE"].mean())]
        resumen.loc["Caso base"] = [fmt_pct(b["tir"]), fmt_pct(b["tirm"]), fmt_m(b["van"]), fmt_pct(b["van_vae"])]
        st.markdown("**Percentiles de los resultados**")
        st.dataframe(resumen, width="stretch")
        if S["TIR"].isna().any():
            st.caption(f"En {fmt_pct(S['TIR'].isna().mean(), 1)} de los escenarios la TIR no está definida "
                       "(el flujo no cambia de signo) y se excluye de sus estadísticas.")

        if "mc_excel" not in st.session_state:
            res_num = pd.DataFrame({c: percentiles(S[c]) for c in S.columns}).T
            res_num["Media"] = S.mean()
            res_num["Caso base"] = [b["tir"], b["tirm"], b["van"] / 1e6, b["van_vae"], b["payback"]]
            sims = pd.concat([mc["entradas"], S], axis=1)
            sims.index = pd.RangeIndex(1, len(sims) + 1, name="Escenario")
            sup = mc["tabla"].drop(columns=["clave"]).set_index("Variable")
            extra = pd.DataFrame({"Valor": [mc["n"], mc["semilla"], mc["vol"]]},
                                 index=["Simulaciones", "Semilla", "Volatilidad crecimiento (p.p.)"])
            st.session_state["mc_excel"] = a_excel({"Resumen": res_num, "Supuestos MC": sup,
                                                    "Parámetros": extra, "Simulaciones": sims})
        st.download_button("⬇️ Descargar simulaciones (Excel)", st.session_state["mc_excel"],
                           file_name="PEF_montecarlo.xlsx")

st.divider()
st.caption("Modelo replicado del Excel PEF_011_12 · Montos en pesos nominales con IVA · "
           "Monte Carlo con variables independientes.")
