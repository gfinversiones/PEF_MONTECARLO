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
DISTRIBUCIONES = ["Triangular", "PERT", "Normal", "Uniforme"]
# Variables cuyo valor se carga directo (no como desvío)
ABSOLUTAS = {"crecimiento": "crecimiento", "tna": "tna"}


def variables_mc_defecto() -> list[tuple]:
    g = CAMBIOS["crecimiento"] * 100
    t = CAMBIOS["tna"] * 100
    return [
        # clave, nombre, unidad, activa, distribución, mín, más probable, máx
        ("transito", "Tránsito base (UTEQUIS)", "% de desvío s/ base", True, "Triangular", -10.0, 0.0, 10.0),
        ("crecimiento", "Crecimiento anual del tránsito", "% anual (valor directo)", True, "Triangular",
         round(g - 1, 2), round(g, 2), round(g + 1, 2)),
        ("captacion", "Captación peajes nuevos (años 2-5)", "% de desvío s/ base", False, "PERT", -10.0, 0.0, 10.0),
        ("tarifa", "Tarifa real (atraso tarifario)", "% de desvío s/ base", False, "Triangular", -20.0, -5.0, 0.0),
        ("obras", "Sobrecosto de obras", "% de desvío s/ base", True, "Triangular", -15.0, 0.0, 15.0),
        ("repav", "Sobrecosto de repavimentación", "% de desvío s/ base", True, "Triangular", -10.0, 0.0, 10.0),
        ("opex", "Variación del OPEX (todos los rubros)", "% de desvío s/ base", True, "Triangular", -10.0, 0.0, 10.0),
        ("tna", "Tasa del crédito (TNA)", "% TNA (valor directo)", False, "Uniforme",
         round(max(t - 1, 0), 2), round(t, 2), round(t + 1, 2)),
    ]


def tabla_mc_defecto() -> pd.DataFrame:
    return pd.DataFrame(
        [{"clave": c, "Variable": n, "Unidad": u, "Activa": a, "Distribución": d,
          "Mínimo": lo, "Más probable": mo, "Máximo": hi}
         for c, n, u, a, d, lo, mo, hi in variables_mc_defecto()])


def valor_base_tabla(clave: str) -> float:
    """Valor del caso base (barra lateral) en las unidades de la tabla."""
    if clave == "crecimiento":
        return CAMBIOS["crecimiento"] * 100
    if clave == "tna":
        return CAMBIOS["tna"] * 100
    return 0.0


def media_distribucion(dist, lo, mo, hi) -> float:
    lo, mo, hi = float(lo), float(mo), float(hi)
    if dist == "Triangular":
        return (lo + mo + hi) / 3
    if dist == "PERT":
        return (lo + 4 * mo + hi) / 6
    if dist == "Normal":
        return mo
    return (lo + hi) / 2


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


def sortear(tabla: pd.DataFrame, n: int, semilla: int, vol_pp: float):
    """Sortea los escenarios. Devuelve (argumentos para calcular, factor de tarifa, muestras)."""
    rng = np.random.default_rng(semilla)
    C = CAMBIOS
    kw = {k: v for k, v in C.items() if k != "tarifa"}
    factor_tarifa = np.ones(n)
    muestras = {}
    for _, f in tabla.iterrows():
        if not bool(f["Activa"]):
            continue
        x = muestrear(rng, f["Distribución"], f["Mínimo"], f["Más probable"], f["Máximo"], n)
        muestras[f["Variable"]] = x
        c = f["clave"]
        if c == "transito":
            kw["factor_transito"] = 1 + x / 100
        elif c == "crecimiento":
            kw["crecimiento"] = x / 100
        elif c == "captacion":
            for k in ("np_anio2", "np_anio3", "np_anio4", "np_anio5"):
                kw[k] = C[k] * (1 + x / 100)
        elif c == "tarifa":
            factor_tarifa = 1 + x / 100
        elif c == "obras":
            kw["sens_obras"] = C["sens_obras"] + x / 100
        elif c == "repav":
            kw["sens_repav"] = C["sens_repav"] + x / 100
        elif c == "opex":
            for k in ("sens_cym", "sens_atencion", "sens_admin", "sens_explotacion"):
                kw[k] = C[k] + x / 100
        elif c == "tna":
            kw["tna"] = np.maximum(x / 100, 0)
    if vol_pp > 0:
        kw["shock_crecimiento"] = rng.normal(0, vol_pp / 100, (n, ANIOS))
    return kw, factor_tarifa, pd.DataFrame(muestras)


def evaluar(kw: dict, factor_tarifa: np.ndarray, tarifa: float):
    n = len(factor_tarifa)
    return calcular(P, n=n, tarifa=tarifa * factor_tarifa, **kw)


def submuestra(kw: dict, factor_tarifa: np.ndarray, m: int):
    """Primeros m escenarios (para acelerar la búsqueda de tarifa)."""
    n = len(factor_tarifa)
    if m >= n:
        return kw, factor_tarifa
    out = {}
    for k, v in kw.items():
        a = np.asarray(v)
        out[k] = a[:m] if (a.ndim >= 1 and a.shape[0] == n) else v
    return out, factor_tarifa[:m]


def salidas_df(r) -> pd.DataFrame:
    return pd.DataFrame({
        "VAN/VAE": r["van_vae"], "VAN ($ M)": r["van"] / 1e6, "TIR": r["tir"],
        "TIR modificada": r["tirm"], "Payback (año)": r["payback"]})


def firma_base() -> str:
    return hashlib.md5(repr(sorted(CAMBIOS.items())).encode()).hexdigest()


# Resultado -> (columna, escala para mostrar, unidad, decimales, más alto es mejor, clave en R)
RESULTADOS = {
    "VAN/VAE": ("VAN/VAE", 100, "%", 2, True, "van_vae"),
    "VAN": ("VAN ($ M)", 1, "$ M", 0, True, "van"),
    "TIR": ("TIR", 100, "%", 2, True, "tir"),
    "TIR modificada": ("TIR modificada", 100, "%", 2, True, "tirm"),
    "Payback": ("Payback (año)", 1, "año", 0, False, "payback"),
}


def valores_para_probabilidad(S: pd.DataFrame, nombre: str) -> np.ndarray:
    """Serie en unidades de pantalla; los escenarios sin valor cuentan como el peor caso."""
    col, esc, _, _, mejor_alto, _ = RESULTADOS[nombre]
    v = S[col].to_numpy(dtype=float) * esc
    return np.where(np.isfinite(v), v, -np.inf if mejor_alto else np.inf)


def fmt_val(v, nombre, dec=None) -> str:
    _, _, unidad, d, _, _ = RESULTADOS[nombre]
    d = d if dec is None else dec
    if v is None or not np.isfinite(v):
        return "—"
    if unidad == "$ M":
        return f"$ {_ar(v, d)} M"
    if unidad == "%":
        return f"{_ar(v, d)} %"
    return _ar(v, d)


def estadisticas(S: pd.DataFrame, nombre: str, base_val: float) -> pd.DataFrame:
    col, esc, _, _, _, _ = RESULTADOS[nombre]
    s = (S[col] * esc).replace([np.inf, -np.inf], np.nan)
    v = s.dropna()
    if v.empty:
        return pd.DataFrame()
    cuentas, bordes = np.histogram(v, bins=30)
    i = int(cuentas.argmax())
    moda = (bordes[i] + bordes[i + 1]) / 2
    media = v.mean()
    filas = [
        ("Cuenta", _ar(len(s))), ("Errores (sin valor)", _ar(s.isna().sum())),
        ("Mínimo", fmt_val(v.min(), nombre)), ("Máximo", fmt_val(v.max(), nombre)),
        ("Rango", fmt_val(v.max() - v.min(), nombre)), ("Media", fmt_val(media, nombre)),
        ("Caso base (determinístico)", fmt_val(base_val, nombre)),
        ("Mediana", fmt_val(v.median(), nombre)), ("Moda (intervalo más frecuente)", fmt_val(moda, nombre)),
        ("Desviación estándar", fmt_val(v.std(), nombre)), ("Varianza", _ar(v.var(), 2)),
        ("Asimetría", _ar(v.skew(), 2)), ("Curtosis (exceso)", _ar(v.kurt(), 2)),
        ("Coef. de variación", _ar(v.std() / abs(media), 2) if media else "—"),
        ("Cuartil 1 (P25)", fmt_val(v.quantile(.25), nombre)),
        ("Cuartil 3 (P75)", fmt_val(v.quantile(.75), nombre)),
    ]
    return pd.DataFrame(filas, columns=["Estadística", nombre]).set_index("Estadística")


def tabla_frecuencias(S: pd.DataFrame, nombre: str, n_int: int) -> pd.DataFrame:
    col, esc, _, _, _, _ = RESULTADOS[nombre]
    v = (S[col] * esc).replace([np.inf, -np.inf], np.nan).dropna().to_numpy()
    cuentas, bordes = np.histogram(v, bins=n_int)
    total = len(S)
    return pd.DataFrame({
        "Desde": [fmt_val(b, nombre, 2) for b in bordes[:-1]],
        "Hasta": [fmt_val(b, nombre, 2) for b in bordes[1:]],
        "Frecuencia": cuentas,
        "Frecuencia (%)": [f"{_ar(c / total * 100, 2)} %" for c in cuentas],
        "Acumulado (%)": [f"{_ar(c / total * 100, 2)} %" for c in np.cumsum(cuentas)],
    })


def graficos_analisis(S, nombre, base_val, umbral, valor_conf):
    col, esc, unidad, dec, _, _ = RESULTADOS[nombre]
    v = (S[col] * esc).replace([np.inf, -np.inf], np.nan).dropna()
    fmt = ",.0f" if unidad in ("$ M", "año") else ",.1f"
    eje = f"{nombre} ({unidad})"
    lo, hi = float(v.min()), float(v.max())
    dom = [min(lo, umbral, base_val), max(hi, umbral, base_val)]
    marcas = pd.DataFrame({
        "x": [umbral, valor_conf, base_val],
        "Referencia": ["Valor evaluado", "Valor con la confianza elegida", "Caso base"]})
    esc_ref = alt.Scale(domain=list(marcas["Referencia"]), range=[ROJO, VIOLETA, GRIS])
    reglas = alt.Chart(marcas).mark_rule(strokeWidth=2, strokeDash=[5, 3]).encode(
        x="x:Q", color=alt.Color("Referencia:N", scale=esc_ref, legend=alt.Legend(orient="bottom", title=None)),
        tooltip=["Referencia", alt.Tooltip("x:Q", format=fmt, title=eje)])
    hist = (
        alt.Chart(pd.DataFrame({"v": v}))
        .mark_bar(color=AZUL, stroke="white", strokeWidth=1)
        .encode(x=alt.X("v:Q", bin=alt.Bin(maxbins=40, extent=dom), title=None,
                        scale=alt.Scale(domain=dom), axis=alt.Axis(format=fmt)),
                y=alt.Y("count():Q", title="Escenarios"),
                tooltip=[alt.Tooltip("v:Q", bin=alt.Bin(maxbins=40, extent=dom), title=eje, format=fmt),
                         alt.Tooltip("count():Q", title="Escenarios")])
        .properties(height=230, title=f"Frecuencia de {nombre}")
    )
    vs = np.sort(v.to_numpy())
    idx = np.linspace(0, len(vs) - 1, min(len(vs), 400)).astype(int)
    cdf = pd.DataFrame({"x": vs[idx], "p": (idx + 1) / len(S)})
    acum = (
        alt.Chart(cdf).mark_line(color=NARANJA, strokeWidth=2)
        .encode(x=alt.X("x:Q", title=eje, scale=alt.Scale(domain=dom), axis=alt.Axis(format=fmt)),
                y=alt.Y("p:Q", title="Acumulado", axis=alt.Axis(format=".0%"), scale=alt.Scale(domain=[0, 1])),
                tooltip=[alt.Tooltip("x:Q", format=fmt, title=eje),
                         alt.Tooltip("p:Q", format=".1%", title="Prob. de ser ≤")])
        .properties(height=170, title="Probabilidad acumulada")
    )
    return alt.vconcat(hist + reglas, acum + reglas).resolve_scale(color="shared")


with tab_mc:
    st.markdown(
        "La simulación sortea miles de escenarios combinando las variables inciertas de la tabla y "
        "calcula el modelo completo en cada uno. El **crecimiento** y la **TNA** se cargan como valor directo "
        "(por ejemplo 1, 2 y 3 = 1 %, 2 % y 3 %); el resto, como **desvío porcentual sobre el caso base** "
        "(0 = igual que en la barra lateral). En la distribución *Normal*, Mínimo y Máximo son los percentiles 5 y 95.")
    if "tabla_mc_v2" not in st.session_state:
        st.session_state["tabla_mc_v2"] = tabla_mc_defecto()
    tabla_ed = st.data_editor(
        st.session_state["tabla_mc_v2"], hide_index=True, width="stretch", key="editor_mc_v2",
        disabled=["clave", "Variable", "Unidad"],
        column_order=["Activa", "Variable", "Unidad", "Distribución", "Mínimo", "Más probable", "Máximo"],
        column_config={
            "Activa": st.column_config.CheckboxColumn(width="small"),
            "Distribución": st.column_config.SelectboxColumn(options=DISTRIBUCIONES, required=True),
            "Mínimo": st.column_config.NumberColumn(format="%.2f"),
            "Más probable": st.column_config.NumberColumn(format="%.2f"),
            "Máximo": st.column_config.NumberColumn(format="%.2f"),
        })

    # ¿Está centrada en el caso base?
    descentradas = []
    for _, f in tabla_ed[tabla_ed["Activa"]].iterrows():
        base_t = valor_base_tabla(f["clave"])
        media_t = media_distribucion(f["Distribución"], f["Mínimo"], f["Más probable"], f["Máximo"])
        if abs(media_t - base_t) > 0.005:
            descentradas.append((f["Variable"], base_t, media_t, f["Unidad"]))
    if descentradas:
        lineas = "\n".join(
            f"- {v}: caso base **{_ar(b, 2)}**, promedio de la distribución **{_ar(m, 2)}** ({u})"
            for v, b, m, u in descentradas)
        st.info("**La simulación no está centrada en el caso base**, así que el promedio del VAN simulado "
                f"no va a coincidir con el VAN del caso base:\n{lineas}\n\n"
                "Si querés que la media coincida, usá *Centrar en el caso base*: corre cada distribución "
                "(sin cambiar su forma ni su ancho) para que su promedio sea el valor del caso base.")
    else:
        st.success("Todas las variables activas tienen promedio igual al caso base: la media simulada "
                   "va a quedar muy cerca de los resultados del caso base.")

    c1, c2, c3, c4 = st.columns([1.4, 1, 1.4, 1.2], vertical_alignment="bottom")
    n_sims = c1.select_slider("Cantidad de simulaciones", options=[1000, 2000, 5000, 10000, 20000, 50000],
                              value=5000)
    semilla = c2.number_input("Semilla", min_value=0, value=42, step=1,
                              help="Número de arranque del sorteo. Con el mismo número los resultados se "
                                   "repiten exactamente. No es un dato del proyecto: dejalo en 42.")
    vol = c3.number_input("Volatilidad año a año del crecimiento (desvío, p.p.)", min_value=0.0, value=0.0,
                          step=0.25, help="0 = cada escenario crece todos los años lo que sorteó la tabla. "
                                          "Con un valor mayor, cada año se mueve al azar alrededor de ese "
                                          "crecimiento (años buenos y malos).")
    correr = c4.button("▶ Correr simulación", type="primary", width="stretch")
    b1, b2, _ = st.columns([1.3, 1.2, 3])
    if b1.button("🎯 Centrar en el caso base", disabled=not descentradas):
        t = tabla_ed.copy()
        for i, f in t.iterrows():
            if not f["Activa"]:
                continue
            d = valor_base_tabla(f["clave"]) - media_distribucion(
                f["Distribución"], f["Mínimo"], f["Más probable"], f["Máximo"])
            for c in ("Mínimo", "Más probable", "Máximo"):
                t.at[i, c] = round(float(f[c]) + d, 4)
        st.session_state["tabla_mc_v2"] = t
        st.session_state.pop("editor_mc_v2", None)
        st.rerun()
    if b2.button("Restablecer tabla"):
        st.session_state["tabla_mc_v2"] = tabla_mc_defecto()
        st.session_state.pop("editor_mc_v2", None)
        st.rerun()

    if correr:
        with st.spinner("Simulando…"):
            kw, ftar, entradas = sortear(tabla_ed, int(n_sims), int(semilla), float(vol))
            r_mc = evaluar(kw, ftar, CAMBIOS["tarifa"])
            st.session_state["mc"] = dict(
                kw=kw, ftar=ftar, entradas=entradas, salidas=salidas_df(r_mc),
                acumulado=r_mc["acumulado"][:, :T_VIS] / 1e6, n=int(n_sims), semilla=int(semilla), vol=float(vol),
                tabla=tabla_ed.copy(), firma=firma_base(), tarifa=CAMBIOS["tarifa"],
                base={k: float(R[k][0]) for k in ("tir", "tirm", "van", "van_vae", "payback")})
            st.session_state.pop("mc_excel", None)
            st.session_state.pop("tarifa_conf", None)
            st.session_state.pop("umbral", None)

    mc = st.session_state.get("mc")
    if mc is None:
        st.info("Configurá las variables y presioná **Correr simulación**.")
        st.stop()
    if mc["firma"] != firma_base():
        st.warning("Cambiaste supuestos en la barra lateral después de simular. "
                   "Volvé a correr la simulación para actualizar los resultados.")

    S = mc["salidas"]
    b = mc["base"]
    base_disp = {"VAN/VAE": b["van_vae"] * 100, "VAN": b["van"] / 1e6, "TIR": b["tir"] * 100,
                 "TIR modificada": b["tirm"] * 100, "Payback": b["payback"]}

    # ---------- Resumen ----------
    st.subheader(f"Resultados · {_ar(mc['n'])} escenarios")
    vv = valores_para_probabilidad(S, "VAN/VAE")
    p_vae = (vv >= base_disp["VAN/VAE"] - 1e-9).mean()
    m1, m2, m3, m4 = st.columns(4)
    m1.metric(f"Prob. de que el VAN/VAE sea ≥ {fmt_val(base_disp['VAN/VAE'], 'VAN/VAE')}", fmt_pct(p_vae, 1),
              help="Probabilidad de alcanzar o superar el VAN/VAE del caso base.")
    m2.metric("Prob. de VAN negativo", fmt_pct((S["VAN ($ M)"] < 0).mean(), 1))
    m3.metric("VAN medio", fmt_val(S["VAN ($ M)"].mean(), "VAN"),
              delta=f"{_ar((S['VAN ($ M)'].mean() / base_disp['VAN'] - 1) * 100, 1)} % vs caso base"
              if base_disp["VAN"] else None, delta_color="off")
    m4.metric("VAN/VAE medio", fmt_val(S["VAN/VAE"].mean() * 100, "VAN/VAE"))

    # ---------- Análisis de un resultado (como Simular) ----------
    st.markdown("### 🔎 Análisis de un resultado")
    a1, a2, a3 = st.columns([1.2, 1.2, 1.2])
    def _umbral_defecto(nom):
        v = base_disp[nom]
        return float(round(v, 2)) if np.isfinite(v) else 0.0

    def _al_cambiar_resultado():
        st.session_state["umbral"] = _umbral_defecto(st.session_state["res_sel"])

    if "res_sel" not in st.session_state:
        st.session_state["res_sel"] = "VAN/VAE"
    if "umbral" not in st.session_state:
        st.session_state["umbral"] = _umbral_defecto(st.session_state["res_sel"])
    nombre = a1.selectbox("Resultado", list(RESULTADOS.keys()), key="res_sel", on_change=_al_cambiar_resultado)
    _, _, unidad, dec, mejor_alto, _ = RESULTADOS[nombre]
    art = "la" if nombre.startswith("TIR") else "el"
    paso = {"%": 0.5, "$ M": 1000.0, "año": 1.0}[unidad]
    umbral = a2.number_input(f"Valor a evaluar ({unidad})", step=paso, key="umbral",
                             help="Al elegir un resultado se completa con el valor del caso base.")
    confianza = a3.slider("Nivel de confianza", 50, 99, 75, format="%d %%")

    vals = valores_para_probabilidad(S, nombre)
    if mejor_alto:
        p_ok = (vals >= umbral - 1e-9).mean()
        valor_conf = np.percentile(vals, 100 - confianza)
        txt_ok = f"sea **mayor o igual** a {fmt_val(umbral, nombre)}"
        txt_conf = (f"Con un **{confianza} % de confianza**, {art} {nombre} va a ser **de al menos "
                    f"{fmt_val(valor_conf, nombre)}** (en el {confianza} % de los escenarios es igual o mayor).")
    else:
        p_ok = (vals <= umbral + 1e-9).mean()
        valor_conf = np.percentile(vals, confianza)
        txt_ok = f"ocurra **a más tardar en el año {fmt_val(umbral, nombre)}**"
        txt_conf = (f"Con un **{confianza} % de confianza**, el payback ocurre **a más tardar en el año "
                    f"{fmt_val(valor_conf, nombre)}**" if np.isfinite(valor_conf)
                    else f"Con un {confianza} % de confianza **no se puede asegurar que el proyecto recupere "
                         "la inversión** dentro del plazo.")

    with st.container(border=True):
        r1, r2 = st.columns(2)
        r1.markdown(f"**Probabilidad de ocurrencia**  \nProbabilidad de que {art} {nombre} {txt_ok}:")
        r1.markdown(f"<span style='font-size:2rem;font-weight:600'>{fmt_pct(p_ok, 1)}</span>  \n"
                    f"y de que no lo alcance: **{fmt_pct(1 - p_ok, 1)}**", unsafe_allow_html=True)
        r2.markdown(f"**Nivel de confianza**  \n{txt_conf}")
        r2.caption("Es el mismo cálculo que el *Var (Value at Risk)* de Simular: el valor que se supera "
                   f"con {confianza} % de probabilidad.")

    g1, g2 = st.columns([2.2, 1])
    vc = valor_conf if np.isfinite(valor_conf) else umbral
    bd = base_disp[nombre] if np.isfinite(base_disp[nombre]) else umbral
    g1.altair_chart(graficos_analisis(S, nombre, bd, umbral, vc), width="stretch")
    est = estadisticas(S, nombre, base_disp[nombre])
    g2.dataframe(est, width="stretch", height=600)
    errores = S[RESULTADOS[nombre][0]].isna().sum()
    if errores:
        st.caption(f"{_ar(errores)} escenarios no tienen {nombre} (por ejemplo, la TIR no existe si el flujo "
                   "nunca cambia de signo o el proyecto no recupera). En las probabilidades cuentan como "
                   "resultado desfavorable; en las estadísticas se excluyen.")
    with st.expander("Tabla de frecuencias por intervalo"):
        n_int = st.number_input("Cantidad de intervalos", 5, 60, 20, step=1)
        st.dataframe(tabla_frecuencias(S, nombre, int(n_int)), hide_index=True, width="stretch")

    # ---------- Tarifa necesaria con incertidumbre ----------
    st.markdown("### 💲 Tarifa necesaria con incertidumbre")
    st.markdown("Busca la tarifa para que el indicador alcance el objetivo **con el nivel de confianza elegido**, "
                "usando los mismos escenarios sorteados. Se compara con la tarifa que alcanza el objetivo "
                "en el caso base (sin incertidumbre).")
    t1, t2, t3, t4 = st.columns([1.2, 1, 1.2, 1.2], vertical_alignment="bottom")
    OBJ_DEF = {"VAN/VAE": 12.0, "TIR": 20.0, "VAN": 0.0}
    if "obj_tar" not in st.session_state:
        st.session_state["obj_tar"] = OBJ_DEF["VAN/VAE"]
    ind_t = t1.selectbox("Indicador objetivo", ["VAN/VAE", "TIR", "VAN"], key="ind_tar",
                         on_change=lambda: st.session_state.update(obj_tar=OBJ_DEF[st.session_state["ind_tar"]]))
    obj_t = t2.number_input(f"Objetivo ({RESULTADOS[ind_t][2]})", step=0.5 if ind_t != "VAN" else 1000.0,
                            key="obj_tar")
    conf_t = t3.slider("Confianza requerida", 50, 99, 75, format="%d %%", key="conf_tar")
    if t4.button("Calcular tarifa", type="primary", width="stretch", key="btn_tar_conf"):
        with st.spinner("Buscando tarifa…"):
            col_t, esc_t, *_ = RESULTADOS[ind_t]
            kw_s, ft_s = submuestra(mc["kw"], mc["ftar"], 10000)

            def f_conf(tar):
                r = evaluar(kw_s, ft_s, tar)
                v = salidas_df(r)[col_t].to_numpy(dtype=float) * esc_t
                v = np.where(np.isfinite(v), v, -1e12)
                return np.percentile(v, 100 - conf_t) - obj_t

            lo, hi = 100.0, 100_000.0
            if f_conf(lo) > 0 or f_conf(hi) < 0:
                st.session_state["tarifa_conf"] = None
            else:
                for _ in range(60):
                    mid = (lo + hi) / 2
                    if f_conf(mid) < 0:
                        lo = mid
                    else:
                        hi = mid
                obj_modelo = obj_t * 1e6 if ind_t == "VAN" else obj_t / 100
                t_det = buscar_tarifa(P, RESULTADOS[ind_t][5], obj_modelo,
                                      **{k: v for k, v in CAMBIOS.items() if k != "tarifa"})
                r_fin = salidas_df(evaluar(mc["kw"], mc["ftar"], hi))
                st.session_state["tarifa_conf"] = dict(
                    tarifa=hi, det=t_det, ind=ind_t, obj=obj_t, conf=conf_t,
                    van_medio=r_fin["VAN ($ M)"].mean(), vae_medio=r_fin["VAN/VAE"].mean() * 100,
                    p=(valores_para_probabilidad(r_fin, ind_t) >= obj_t - 1e-9).mean())
    tc = st.session_state.get("tarifa_conf")
    if tc is None and "tarifa_conf" in st.session_state:
        st.warning("No hay tarifa entre $100 y $100.000 que alcance ese objetivo con esa confianza.")
    elif tc:
        k1, k2, k3, k4 = st.columns(4)
        k1.metric(f"Tarifa para {tc['ind']} ≥ {fmt_val(tc['obj'], tc['ind'])} con {tc['conf']} % de confianza",
                  f"$ {_ar(tc['tarifa'], 2)}")
        if tc["det"]:
            k2.metric("Tarifa en el caso base (sin incertidumbre)", f"$ {_ar(tc['det'], 2)}",
                      delta=f"{_ar((tc['tarifa'] / tc['det'] - 1) * 100, 1)} % más con incertidumbre",
                      delta_color="off")
        k3.metric("VAN medio con esa tarifa", fmt_val(tc["van_medio"], "VAN"))
        k4.metric("VAN/VAE medio con esa tarifa", fmt_val(tc["vae_medio"], "VAN/VAE"))
        if st.button("Usar esta tarifa en la barra lateral"):
            st.session_state["_tarifa_pendiente"] = round(tc["tarifa"], 4)
            st.rerun()

    # ---------- Otros gráficos ----------
    st.markdown("### 📊 Más resultados")
    g3, g4 = st.columns(2)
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
    g3.altair_chart((banda90 + banda50 + med + basel).properties(
        height=300, title="Flujo acumulado ($ M): rango de escenarios"), width="stretch")
    g3.caption("Línea azul: mediana · banda oscura: P25–P75 · banda clara: P5–P95 · línea gris punteada: caso base")

    E = mc["entradas"]
    if not E.empty:
        vvan = S["VAN ($ M)"]
        imp = pd.DataFrame({"Variable": E.columns,
                            "Correlación con el VAN": [E[c].rank().corr(vvan.rank()) for c in E.columns]})
        imp = imp.dropna().sort_values("Correlación con el VAN", key=np.abs, ascending=False)
        imp["Efecto"] = np.where(imp["Correlación con el VAN"] >= 0, "Sube el VAN", "Baja el VAN")
        ich = (
            alt.Chart(imp, title="Variables que más explican la incertidumbre del VAN")
            .mark_bar(cornerRadius=2)
            .encode(y=alt.Y("Variable:N", sort=list(imp["Variable"]), title=None, axis=alt.Axis(labelLimit=260)),
                    x=alt.X("Correlación con el VAN:Q", scale=alt.Scale(domain=[-1, 1]), axis=alt.Axis(format=".1f")),
                    color=alt.Color("Efecto:N", scale=alt.Scale(domain=["Sube el VAN", "Baja el VAN"],
                                                                 range=[AZUL, ROJO]),
                                    legend=alt.Legend(orient="bottom", title=None)),
                    tooltip=["Variable", alt.Tooltip("Correlación con el VAN:Q", format=".2f")])
            .properties(height=alt.Step(34))
        )
        g4.altair_chart(ich, width="stretch")
        g4.caption("Correlación de rangos entre cada variable sorteada y el VAN (1 = la explica totalmente).")

    def pct_tabla(col, esc_):
        v = S[col].replace([np.inf, -np.inf], np.nan).dropna() * esc_
        return {f"P{p}": np.percentile(v, p) for p in (5, 10, 25, 50, 75, 90, 95)} if len(v) else {}

    resumen = pd.DataFrame({
        "TIR": {k: fmt_pct(v / 100) for k, v in pct_tabla("TIR", 100).items()},
        "TIR modificada": {k: fmt_pct(v / 100) for k, v in pct_tabla("TIR modificada", 100).items()},
        "VAN": {k: fmt_val(v, "VAN") for k, v in pct_tabla("VAN ($ M)", 1).items()},
        "VAN/VAE": {k: fmt_pct(v / 100) for k, v in pct_tabla("VAN/VAE", 100).items()},
    })
    resumen.loc["Media"] = [fmt_pct(S["TIR"].mean()), fmt_pct(S["TIR modificada"].mean()),
                            fmt_val(S["VAN ($ M)"].mean(), "VAN"), fmt_pct(S["VAN/VAE"].mean())]
    resumen.loc["Caso base"] = [fmt_pct(b["tir"]), fmt_pct(b["tirm"]), fmt_m(b["van"]), fmt_pct(b["van_vae"])]
    st.markdown("**Percentiles de los resultados**")
    st.dataframe(resumen, width="stretch")

    if "mc_excel" not in st.session_state:
        res_num = S.describe(percentiles=[.05, .1, .25, .5, .75, .9, .95]).T
        sims = pd.concat([mc["entradas"], S], axis=1)
        sims.index = pd.RangeIndex(1, len(sims) + 1, name="Escenario")
        sup = mc["tabla"].drop(columns=["clave"]).set_index("Variable")
        extra = pd.DataFrame({"Valor": [mc["n"], mc["semilla"], mc["vol"], mc["tarifa"]]},
                             index=["Simulaciones", "Semilla", "Volatilidad crecimiento (p.p.)", "Tarifa"])
        st.session_state["mc_excel"] = a_excel({"Resumen": res_num, "Supuestos MC": sup,
                                                "Parámetros": extra, "Simulaciones": sims})
    st.download_button("⬇️ Descargar simulaciones (Excel)", st.session_state["mc_excel"],
                       file_name="PEF_montecarlo.xlsx")

st.divider()
st.caption("Modelo replicado del Excel PEF_011_12 · Montos en pesos nominales con IVA · "
           "Monte Carlo con variables independientes.")
